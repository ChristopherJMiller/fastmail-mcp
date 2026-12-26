import { createObject, davRequest, getBasicAuthHeaders, type DAVResponse } from 'tsdav';
import { compileGlob } from './file-content.js';
import { noRedirectFetch } from './safe-fetch.js';
import { HiddenPathError, HiddenPaths } from './webdav-paths.js';

/**
 * Minimal WebDAV file-storage client for saving attachments to cloud storage
 * (Fastmail Files, Nextcloud, or any WebDAV server).
 *
 * Deliberately NOT built on tsdav's DAVClient account machinery — plain file
 * collections need no account discovery. Uses the low-level helpers with an
 * explicit Basic Authorization header.
 *
 * SECURITY MODEL: the base URL and credentials come exclusively from server
 * configuration (env). Tools may only ever supply a RELATIVE remote path,
 * which is validated segment-by-segment and encoded AFTER validation — a
 * prompt-injected caller cannot redirect uploads to another host or smuggle
 * traversal sequences through percent-encoding.
 *
 * Every operation resolves its path through resolvePath(), the single place
 * where FASTMAIL_WEBDAV_HIDDEN_PATHS is enforced. Any operation added later
 * (including MOVE/COPY, whose destinations need the same check) must too.
 */

export interface WebDAVConfig {
  baseUrl: string; // validated HTTPS collection URL, normalized to trailing slash
  username: string;
  password: string;
  /** Paths no operation may touch (see webdav-paths.ts). */
  hiddenPaths?: HiddenPaths;
}

/**
 * Validate a caller-supplied relative remote path into clean segments.
 * Rejects: control chars/NUL, backslashes, absolute paths, URL smuggling,
 * empty segments (foo//bar, trailing /), '.', '..', oversized segments/paths.
 * Returns the raw (unencoded) segment list; callers must encode each segment.
 */
export function sanitizeRemotePath(remotePath: string): string[] {
  if (typeof remotePath !== 'string' || remotePath.length === 0) {
    throw new Error('remotePath is required');
  }
  if (remotePath.length > 1024) {
    throw new Error('remotePath is too long (max 1024 characters)');
  }
  // eslint-disable-next-line no-control-regex
  if (/[\u0000-\u001f\u007f]/.test(remotePath)) {
    throw new Error('remotePath contains control characters');
  }
  if (remotePath.includes('\\')) {
    throw new Error('remotePath must use forward slashes');
  }
  if (remotePath.startsWith('/')) {
    throw new Error('remotePath must be relative (no leading slash)');
  }
  if (remotePath.includes('://')) {
    throw new Error('remotePath must be a path, not a URL');
  }
  const segments = remotePath.split('/');
  if (segments.length > 32) {
    throw new Error('remotePath has too many segments (max 32)');
  }
  for (const segment of segments) {
    if (segment === '') {
      throw new Error('remotePath contains an empty segment (double or trailing slash)');
    }
    if (segment === '.' || segment === '..') {
      throw new Error('remotePath must not contain . or .. segments');
    }
    if (Buffer.byteLength(segment, 'utf8') > 255) {
      throw new Error('remotePath segment exceeds 255 bytes');
    }
  }
  return segments;
}

/** WebDAV-backed tools, as reported by check_function_availability. */
export const FILE_FUNCTIONS: readonly string[] = ['save_attachment_to_webdav', 'list_files', 'stat_file', 'read_file', 'find_files'];

/**
 * Build the `files` section for check_function_availability. Pure so it can be
 * unit-tested without importing the server entry point (which starts the
 * server on import). `errorNote` carries a configuration error (e.g. a
 * malformed FASTMAIL_WEBDAV_URL) — configured-but-broken reports unavailable
 * with the reason rather than throwing the whole availability call.
 */
export function filesAvailabilitySection(configured: boolean, errorNote?: string): {
  available: boolean;
  functions: string[];
  note: string;
  enablementGuide: { steps: string[]; documentation: string } | null;
} {
  const available = configured && !errorNote;
  return {
    available,
    functions: [...FILE_FUNCTIONS],
    note: available
      ? 'WebDAV file storage is configured (FASTMAIL_WEBDAV_URL)'
      : errorNote
        ? `WebDAV storage configuration is invalid: ${errorNote}`
        : 'WebDAV file storage not configured - set FASTMAIL_WEBDAV_URL, FASTMAIL_WEBDAV_USERNAME, and FASTMAIL_WEBDAV_PASSWORD',
    enablementGuide: available ? null : {
      steps: [
        '1. For Fastmail Files: set FASTMAIL_WEBDAV_URL=https://myfiles.fastmail.com/',
        '2. Create an app password with the Files scope (Settings → Privacy & Security → App passwords)',
        '3. Set FASTMAIL_WEBDAV_USERNAME (your account email) and FASTMAIL_WEBDAV_PASSWORD (the app password)',
        '4. Any other WebDAV server works too — point FASTMAIL_WEBDAV_URL at its HTTPS collection URL',
      ],
      documentation: 'https://www.fastmail.com/help/files/davnav.html',
    },
  };
}

export class WebDAVFilesClient {
  private config: WebDAVConfig;
  private headers: Record<string, string>;
  private hidden: HiddenPaths;
  // Instance-held so tests can inject mocks, mirroring the caldav-client
  // test idiom of swapping the underlying transport.
  private dav = { createObject, davRequest };

  constructor(config: WebDAVConfig) {
    this.config = {
      ...config,
      baseUrl: config.baseUrl.endsWith('/') ? config.baseUrl : `${config.baseUrl}/`,
    };
    this.headers = getBasicAuthHeaders({ username: config.username, password: config.password });
    this.hidden = config.hiddenPaths ?? new HiddenPaths();
  }

  /**
   * The one path resolver: validate a caller-supplied relative path into
   * segments and refuse hidden paths. Every WebDAV operation goes through it,
   * and builds its URL only from what it returns. `allowBase` lets read
   * operations name the base itself with the empty path.
   *
   * The hidden check runs on the raw input as well as on the validated
   * segments, so a hidden path spelled in a way the validator rejects (say
   * "./Hidden") still gets the uniform not-available answer.
   */
  resolvePath(path: string, options: { allowBase?: boolean } = {}): string[] {
    if (options.allowBase && path === '') return [];
    if (typeof path === 'string' && this.hidden.isHidden(path)) throw new HiddenPathError();
    const segments = sanitizeRemotePath(path);
    if (this.hidden.isHidden(segments)) throw new HiddenPathError();
    return segments;
  }

  /** Whether a path (e.g. one read back from a listing) is hidden. */
  isHidden(segments: readonly string[]): boolean {
    return this.hidden.isHidden(segments);
  }

  /** Build the target URL from validated segments — the only URL constructor. */
  private urlFor(segments: string[]): string {
    return this.config.baseUrl + segments.map(encodeURIComponent).join('/');
  }

  get host(): string {
    return new URL(this.config.baseUrl).hostname;
  }

  /**
   * MKCOL each ancestor collection of the target. 201 = created,
   * 405 = already exists (fine); anything else is fatal.
   */
  private async ensureParents(segments: string[]): Promise<void> {
    for (let depth = 1; depth < segments.length; depth++) {
      const url = this.urlFor(segments.slice(0, depth)) + '/';
      const [response] = await this.dav.davRequest({
        url,
        init: { method: 'MKCOL', headers: this.headers, body: undefined as any },
        convertIncoming: false,
        fetch: noRedirectFetch,
      });
      const status = (response as any).status ?? (response as any).statusCode;
      if (status !== 201 && status !== 405) {
        throw new Error(`Could not create remote directory (${segments.slice(0, depth).join('/')}): HTTP ${status}`);
      }
    }
  }

  /**
   * Upload a buffer to the validated relative path.
   * Default refuses to replace an existing remote file (If-None-Match: *,
   * mirroring the local download path's O_EXCL semantics); overwrite=true
   * replaces unconditionally.
   */
  async uploadBuffer(
    buffer: Buffer,
    remotePath: string,
    options: { contentType?: string; overwrite?: boolean; createParents?: boolean } = {},
  ): Promise<{ savedPath: string; host: string; bytes: number; contentType: string }> {
    const segments = this.resolvePath(remotePath);
    const contentType = options.contentType || 'application/octet-stream';

    // Explicit existence pre-check when not overwriting. The PUT below also
    // carries If-None-Match: * for RFC-compliant servers, but live testing
    // showed Fastmail Files ignores that precondition and overwrites anyway —
    // so the guard cannot rely on the header alone.
    if (!options.overwrite) {
      const [probe] = await this.dav.davRequest({
        url: this.urlFor(segments),
        init: { method: 'PROPFIND', headers: { ...this.headers, Depth: '0' }, body: undefined as any },
        convertIncoming: false,
        fetch: noRedirectFetch,
      });
      const probeStatus = (probe as any).status ?? (probe as any).statusCode;
      if (probeStatus >= 200 && probeStatus < 300) {
        throw new Error(`Remote file already exists: ${segments.join('/')}. Pass overwrite: true to replace it.`);
      }
      if (probeStatus !== 404) {
        throw new Error(`Could not check remote file existence for ${segments.join('/')}: HTTP ${probeStatus}`);
      }
    }

    if (options.createParents !== false) {
      await this.ensureParents(segments);
    }

    const response = await this.dav.createObject({
      url: this.urlFor(segments),
      data: new Uint8Array(buffer) as any,
      headers: {
        ...this.headers,
        'Content-Type': contentType,
        ...(options.overwrite ? {} : { 'If-None-Match': '*' }),
      },
      fetch: noRedirectFetch,
    });

    if (response.status === 412) {
      throw new Error(`Remote file already exists: ${segments.join('/')}. Pass overwrite: true to replace it.`);
    }
    if (!response.ok) {
      throw new Error(`WebDAV upload failed: HTTP ${response.status} ${response.statusText}`);
    }

    return {
      savedPath: segments.join('/'),
      host: this.host,
      bytes: buffer.length,
      contentType,
    };
  }

  // ---------- read-only operations (list_files, stat_file, read_file, find_files) ----------

  /** URL of a collection: the base for [], otherwise the path with a trailing slash. */
  private collectionUrlFor(segments: string[]): string {
    return segments.length === 0 ? this.config.baseUrl : `${this.urlFor(segments)}/`;
  }

  /**
   * Base-relative, decoded segments of an href from a PROPFIND response, or
   * null when the href is not below the configured base (never trusted).
   */
  private relativeSegments(href: string): string[] | null {
    let url: URL;
    try {
      url = new URL(href, this.config.baseUrl);
    } catch {
      return null;
    }
    const base = new URL(this.config.baseUrl);
    if (url.origin !== base.origin) return null;
    const baseSegments = splitDecoded(base.pathname);
    const segments = splitDecoded(url.pathname);
    if (!baseSegments || !segments || segments.length < baseSegments.length) return null;
    for (let i = 0; i < baseSegments.length; i++) {
      if (segments[i].toLowerCase() !== baseSegments[i].toLowerCase()) return null;
    }
    return segments.slice(baseSegments.length);
  }

  private entryFrom(response: DAVResponse): FileEntry | null {
    if (!response.href || (response.status && (response.status < 200 || response.status >= 300))) return null;
    const segments = this.relativeSegments(response.href);
    if (!segments) return null;
    const props = (response.props ?? {}) as Record<string, any>;
    const isDirectory = isCollection(props.resourcetype);
    const modified = textProp(props.getlastmodified);
    const parsedModified = modified ? Date.parse(modified) : NaN;
    const size = Number.parseInt(textProp(props.getcontentlength) ?? '', 10);
    return {
      name: segments.length ? segments[segments.length - 1] : '',
      path: segments.join('/'),
      type: isDirectory ? 'directory' : 'file',
      // A directory's size and etag can change with what is inside it, hidden
      // entries included, so neither is reported for directories.
      size: !isDirectory && Number.isFinite(size) && size >= 0 ? size : null,
      modified: Number.isFinite(parsedModified) ? new Date(parsedModified).toISOString() : null,
      etag: isDirectory ? null : textProp(props.getetag),
      contentType: isDirectory ? null : textProp(props.getcontenttype),
    };
  }

  /**
   * PROPFIND with bounded response size and a timeout. Redirects are never
   * followed with credentials; the one tolerated is a collection's
   * "add a trailing slash" redirect, retried once against our own URL.
   */
  private async propfind(url: string, depth: '0' | '1', signal: AbortSignal, retried = false): Promise<DAVResponse[]> {
    let status = 0;
    let location: string | null = null;
    const fetchImpl: typeof fetch = async (input, init) => {
      const response = await boundedFetch(input, { ...init, redirect: 'manual', signal }, PROPFIND_MAX_BYTES, false);
      status = response.status;
      location = response.headers.get('location');
      return response;
    };
    let responses: DAVResponse[];
    try {
      responses = await this.dav.davRequest({
        url,
        init: { method: 'PROPFIND', headers: { ...this.headers, Depth: depth }, body: PROPFIND_BODY },
        fetch: fetchImpl,
      });
    } catch (error) {
      throw asWebDAVError(error);
    }
    if (status >= 300 && status < 400) {
      const target = location ? new URL(location, url).href : null;
      if (!retried && !url.endsWith('/') && target === `${url}/`) {
        return this.propfind(`${url}/`, depth, signal, true);
      }
      throw new WebDAVError('http', `WebDAV server answered with an unexpected redirect (HTTP ${status})`, status);
    }
    if (status === 404) throw new WebDAVError('not_found', 'Not found');
    if (status === 401 || status === 403) throw new WebDAVError('http', `WebDAV access denied (HTTP ${status})`, status);
    if (status !== 207) throw new WebDAVError('http', `WebDAV PROPFIND failed: HTTP ${status}`, status);
    return responses;
  }

  /** One Depth: 1 listing: the collection itself and its visible children. */
  private async listSegments(segments: string[], signal: AbortSignal): Promise<{ self: FileEntry | null; children: FileEntry[] }> {
    // Callers pass resolved paths or visible children, so this never fires;
    // it is the last line should a future caller forget.
    if (this.hidden.isHidden(segments)) throw new HiddenPathError();
    const responses = await this.propfind(this.collectionUrlFor(segments), '1', signal);
    const wanted = segments.map((s) => s.toLowerCase());
    let self: FileEntry | null = null;
    const children: FileEntry[] = [];
    const seen = new Set<string>();
    for (const response of responses) {
      const entry = this.entryFrom(response);
      if (!entry) continue;
      const entrySegments = entry.path === '' ? [] : entry.path.split('/');
      const folded = entrySegments.map((s) => s.toLowerCase());
      const isPrefix = wanted.every((s, i) => folded[i] === s);
      if (!isPrefix) continue;
      if (folded.length === wanted.length) {
        self = entry;
        continue;
      }
      if (folded.length !== wanted.length + 1) continue; // not a direct child
      if (this.hidden.isHidden(entrySegments)) continue;
      if (seen.has(entry.path)) continue;
      seen.add(entry.path);
      children.push(entry);
    }
    return { self, children };
  }

  /** list_files: the visible entries of a directory, bounded, with a truncation flag. */
  async listDirectory(path: string, limit = LIST_MAX_ENTRIES): Promise<{ path: string; entries: FileEntry[]; truncated: boolean; total: number }> {
    const segments = this.resolvePath(path, { allowBase: true });
    let listing: { self: FileEntry | null; children: FileEntry[] };
    try {
      listing = await this.listSegments(segments, AbortSignal.timeout(REQUEST_TIMEOUT_MS));
    } catch (error) {
      if (error instanceof WebDAVError && error.kind === 'not_found' && segments.length > 0) {
        // Maybe it is a file; say so rather than "not found".
        const entry = await this.stat(path).catch(() => null);
        if (entry && entry.type === 'file') throw new WebDAVError('not_directory', 'Not a directory');
      }
      throw error;
    }
    if (listing.self && listing.self.type === 'file') throw new WebDAVError('not_directory', 'Not a directory');
    const sorted = sortEntries(listing.children);
    return {
      path: segments.join('/'),
      entries: sorted.slice(0, limit),
      truncated: sorted.length > limit,
      total: sorted.length,
    };
  }

  /** stat_file: one entry's metadata. The empty path is the base. */
  async stat(path: string): Promise<FileEntry> {
    const segments = this.resolvePath(path, { allowBase: true });
    const url = segments.length === 0 ? this.config.baseUrl : this.urlFor(segments);
    const responses = await this.propfind(url, '0', AbortSignal.timeout(REQUEST_TIMEOUT_MS));
    const wanted = segments.map((s) => s.toLowerCase()).join('/');
    const entries = responses.map((r) => this.entryFrom(r)).filter((e): e is FileEntry => e !== null);
    const entry = entries.find((e) => e.path.toLowerCase() === wanted) ?? (entries.length === 1 ? entries[0] : undefined);
    if (!entry) throw new WebDAVError('not_found', 'Not found');
    // The server's own spelling of the name, but never a path other than the one asked for.
    return { ...entry, path: entry.path.toLowerCase() === wanted ? entry.path : segments.join('/') };
  }

  /** GET a file's bytes, reading at most maxBytes (truncated says whether there was more). */
  async readFile(path: string, maxBytes: number): Promise<{ bytes: Uint8Array; truncated: boolean; contentType: string | null }> {
    const segments = this.resolvePath(path);
    let response: Response;
    try {
      response = await noRedirectFetch(this.urlFor(segments), {
        method: 'GET',
        headers: this.headers,
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
    } catch (error) {
      throw asWebDAVError(error);
    }
    if (response.status === 404) {
      await response.body?.cancel().catch(() => {});
      throw new WebDAVError('not_found', 'Not found');
    }
    if (response.status !== 200) {
      await response.body?.cancel().catch(() => {});
      throw new WebDAVError('http', `WebDAV GET failed: HTTP ${response.status}`, response.status);
    }
    try {
      const { bytes, truncated } = await readBounded(response, maxBytes);
      return { bytes, truncated, contentType: response.headers.get('content-type') };
    } catch (error) {
      throw asWebDAVError(error);
    }
  }

  /**
   * find_files: a breadth-first walk of Depth: 1 listings below `path`,
   * matching each entry's name (or, when the glob contains "/", its path
   * relative to `path`). Hidden entries are never listed or descended into.
   * Bounded by depth, entry count, match count and wall time; any bound that
   * cut the walk short is reported.
   */
  async find(glob: string, path: string, limits: FindLimits = FIND_LIMITS): Promise<FindResult> {
    const matcher = compileGlob(glob);
    const matchOnPath = glob.includes('/');
    const start = this.resolvePath(path, { allowBase: true });
    const deadline = AbortSignal.timeout(limits.timeoutMs);
    const truncatedBy = new Set<'depth' | 'entries' | 'matches' | 'time'>();
    const matches: FileEntry[] = [];
    let scannedEntries = 0;
    let scannedDirectories = 0;
    let unreadableDirectories = 0;
    let stop = false;

    let level: Array<{ segments: string[]; depth: number }> = [{ segments: start, depth: 0 }];
    while (level.length > 0 && !stop) {
      const nextLevel: Array<{ segments: string[]; depth: number }> = [];
      for (let i = 0; i < level.length && !stop; i += limits.concurrency) {
        if (deadline.aborted) {
          truncatedBy.add('time');
          stop = true;
          break;
        }
        const chunk = level.slice(i, i + limits.concurrency);
        const results = await Promise.allSettled(chunk.map((dir) =>
          this.listSegments(dir.segments, AbortSignal.any([deadline, AbortSignal.timeout(REQUEST_TIMEOUT_MS)]))));
        for (let k = 0; k < chunk.length && !stop; k++) {
          const dir = chunk[k];
          const result = results[k];
          if (result.status === 'rejected') {
            if (dir.depth === 0) {
              if (deadline.aborted) throw new WebDAVError('timeout', 'WebDAV request timed out');
              throw result.reason;
            }
            if (deadline.aborted) {
              truncatedBy.add('time');
              stop = true;
              break;
            }
            unreadableDirectories++;
            continue;
          }
          if (dir.depth === 0 && result.value.self?.type === 'file') throw new WebDAVError('not_directory', 'Not a directory');
          scannedDirectories++;
          for (const child of sortEntries(result.value.children)) {
            if (scannedEntries >= limits.maxEntries) {
              truncatedBy.add('entries');
              stop = true;
              break;
            }
            scannedEntries++;
            const childSegments = child.path.split('/');
            const relative = childSegments.slice(start.length).join('/');
            if (matcher(matchOnPath ? relative : child.name)) {
              if (matches.length >= limits.maxMatches) {
                truncatedBy.add('matches');
                stop = true;
                break;
              }
              matches.push(child);
            }
            if (child.type === 'directory') {
              if (dir.depth + 1 < limits.maxDepth) nextLevel.push({ segments: childSegments, depth: dir.depth + 1 });
              else truncatedBy.add('depth');
            }
          }
        }
      }
      level = nextLevel;
    }

    matches.sort((a, b) => a.path.localeCompare(b.path));
    return {
      glob,
      path: start.join('/'),
      matches,
      truncated: truncatedBy.size > 0,
      truncatedBy: [...truncatedBy],
      scannedEntries,
      scannedDirectories,
      unreadableDirectories,
      limits: { maxDepth: limits.maxDepth, maxEntries: limits.maxEntries, maxMatches: limits.maxMatches, timeoutMs: limits.timeoutMs },
    };
  }
}

export interface FileEntry {
  name: string;
  /** Base-relative path, usable as the `path` argument of the file tools. */
  path: string;
  type: 'file' | 'directory';
  size: number | null;
  modified: string | null;
  etag: string | null;
  contentType: string | null;
}

export interface FindLimits {
  maxDepth: number;
  maxEntries: number;
  maxMatches: number;
  timeoutMs: number;
  concurrency: number;
}

export interface FindResult {
  glob: string;
  path: string;
  matches: FileEntry[];
  truncated: boolean;
  truncatedBy: Array<'depth' | 'entries' | 'matches' | 'time'>;
  scannedEntries: number;
  scannedDirectories: number;
  unreadableDirectories: number;
  limits: Omit<FindLimits, 'concurrency'>;
}

export const LIST_MAX_ENTRIES = 1000;
export const FIND_LIMITS: FindLimits = { maxDepth: 8, maxEntries: 5000, maxMatches: 1000, timeoutMs: 20_000, concurrency: 4 };
const REQUEST_TIMEOUT_MS = 30_000;
const PROPFIND_MAX_BYTES = 32 * 1024 * 1024;
const PROPFIND_BODY = '<?xml version="1.0" encoding="utf-8"?>'
  + '<d:propfind xmlns:d="DAV:"><d:prop>'
  + '<d:resourcetype/><d:getcontentlength/><d:getlastmodified/><d:getetag/><d:getcontenttype/>'
  + '</d:prop></d:propfind>';

export type WebDAVErrorKind = 'not_found' | 'not_directory' | 'is_directory' | 'too_large' | 'timeout' | 'http';

/** A WebDAV failure whose message carries no URL or credential. */
export class WebDAVError extends Error {
  constructor(readonly kind: WebDAVErrorKind, message: string, readonly status?: number) {
    super(message);
    this.name = 'WebDAVError';
  }
}

function asWebDAVError(error: unknown): Error {
  if (error instanceof WebDAVError || error instanceof HiddenPathError) return error;
  const name = (error as any)?.name;
  if (name === 'TimeoutError' || name === 'AbortError') return new WebDAVError('timeout', 'WebDAV request timed out');
  return new WebDAVError('http', 'WebDAV request failed');
}

function splitDecoded(pathname: string): string[] | null {
  try {
    return pathname.split('/').filter((s) => s !== '').map((s) => decodeURIComponent(s));
  } catch {
    return null;
  }
}

function textProp(value: unknown): string | null {
  if (typeof value === 'string') return value.trim() === '' ? null : value.trim();
  if (typeof value === 'number') return String(value);
  if (value && typeof value === 'object' && typeof (value as any)._text === 'string') return (value as any)._text.trim() || null;
  return null;
}

function isCollection(resourcetype: unknown): boolean {
  return !!resourcetype && typeof resourcetype === 'object' && Object.prototype.hasOwnProperty.call(resourcetype, 'collection');
}

function sortEntries(entries: FileEntry[]): FileEntry[] {
  return [...entries].sort((a, b) => {
    if (a.type !== b.type) return a.type === 'directory' ? -1 : 1;
    return a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }) || a.name.localeCompare(b.name);
  });
}

/** Read a response body, stopping after maxBytes. */
export async function readBounded(response: Response, maxBytes: number): Promise<{ bytes: Uint8Array<ArrayBuffer>; truncated: boolean }> {
  if (!response.body) return { bytes: new Uint8Array(new ArrayBuffer(0)), truncated: false };
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  let truncated = false;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (total + value.byteLength > maxBytes) {
        chunks.push(value.subarray(0, maxBytes - total));
        total = maxBytes;
        truncated = true;
        break;
      }
      chunks.push(value);
      total += value.byteLength;
    }
  } finally {
    if (truncated) await reader.cancel().catch(() => {});
    else reader.releaseLock();
  }
  const bytes = new Uint8Array(new ArrayBuffer(total));
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return { bytes, truncated };
}

const NULL_BODY_STATUSES = new Set([101, 103, 204, 205, 304]);

/**
 * noRedirectFetch with the body read up front under a size bound, handed back
 * as a fresh Response (so tsdav's unbounded `.text()` reads only what we
 * allowed). Over the bound is an error unless `allowTruncation`.
 */
async function boundedFetch(input: Parameters<typeof fetch>[0], init: RequestInit, maxBytes: number, allowTruncation: boolean): Promise<Response> {
  const response = await noRedirectFetch(input, init);
  const { bytes, truncated } = await readBounded(response, maxBytes);
  if (truncated && !allowTruncation) throw new WebDAVError('too_large', 'WebDAV response is too large');
  return new Response(NULL_BODY_STATUSES.has(response.status) ? null : bytes, {
    status: response.status,
    statusText: response.statusText,
    headers: response.headers,
  });
}
