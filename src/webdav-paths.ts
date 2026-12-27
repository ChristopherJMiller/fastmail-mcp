// Hidden WebDAV paths (FASTMAIL_WEBDAV_HIDDEN_PATHS).
//
// A hidden path, and everything below it, is invisible to every WebDAV
// operation this server performs: listings omit it, walks never descend into
// it, and direct access fails with HIDDEN_PATH_MESSAGE before any request is
// sent, so no tool reveals content, size or existence below it.
//
// Matching is deliberately generous. A name is compared after percent-decoding
// (repeatedly), Unicode NFC, case folding, and trimming of surrounding
// whitespace and trailing dots, because the remote store may treat such
// variants as the same name (Fastmail Files is case-insensitive in practice).
// Every transformation is applied to both sides, so it can only make more
// names match, never fewer: over-hiding is the safe direction.
//
// Lookalikes are NOT folded together. A name spelled with a Cyrillic "О" or a
// full-width letter is a different name to the server, and is not hidden.
//
// This is a consistency boundary for the operator's own configuration, not a
// sandbox: the WebDAV credential can still reach the hidden path.

export const HIDDEN_PATH_MESSAGE = 'This path is not available through this connector.';

export class HiddenPathError extends Error {
  constructor() {
    super(HIDDEN_PATH_MESSAGE);
    this.name = 'HiddenPathError';
  }
}

// Decode every well-formed run of %XX escapes, leaving malformed ones as they
// are, and repeat until nothing changes (bounded) so double encoding is seen
// through as well.
function percentDecodeFully(input: string): string {
  let current = input;
  for (let round = 0; round < 8; round++) {
    const next = current.replace(/(?:%[0-9A-Fa-f]{2})+/g, (run) => {
      try {
        return decodeURIComponent(run);
      } catch {
        return run;
      }
    });
    if (next === current) break;
    current = next;
  }
  return current;
}

/** Fold one path segment for comparison. */
export function foldSegment(segment: string): string {
  return segment
    .normalize('NFC')
    .toUpperCase()
    .toLowerCase()
    .normalize('NFC')
    .replace(/^\s+/u, '')
    .replace(/[\s.]+$/u, '');
}

function foldAll(segments: readonly string[]): string[] {
  const out: string[] = [];
  for (const segment of segments) {
    if (segment === '' || segment === '.') continue;
    // '..' must keep its identity (not be trimmed to ''), so it is compared
    // literally in the unresolved readings below.
    if (segment === '..') {
      out.push('..');
      continue;
    }
    const folded = foldSegment(segment);
    if (folded !== '') out.push(folded);
  }
  return out;
}

function resolveDots(segments: readonly string[]): string[] {
  const out: string[] = [];
  for (const segment of segments) {
    if (segment === '..') out.pop();
    else out.push(segment);
  }
  return out;
}

/**
 * Every reading of a path that a server might act on, folded:
 *  - the literal segments (what this client actually sends, each segment
 *    percent-encoded, so the server sees exactly these names);
 *  - the fully percent-decoded string, re-split on '/' and '\';
 *  - that decoded reading with '.' and '..' resolved.
 * A path is hidden when any reading is.
 */
export function pathReadings(path: string | readonly string[]): string[][] {
  const literal = typeof path === 'string' ? path.split('/') : [...path];
  const joined = typeof path === 'string' ? path : path.join('/');
  const decoded = percentDecodeFully(joined).normalize('NFC').split(/[\\/]+/);
  const readings = [foldAll(literal), foldAll(decoded), resolveDots(foldAll(decoded))];
  return readings;
}

function startsWith(path: readonly string[], prefix: readonly string[]): boolean {
  if (prefix.length === 0 || prefix.length > path.length) return false;
  for (let i = 0; i < prefix.length; i++) {
    if (path[i] !== prefix[i]) return false;
  }
  return true;
}

export class HiddenPaths {
  private readonly entries: string[][];

  /** @param entries base-relative paths, e.g. ["ObsidianVault", "Archive/Private"] */
  constructor(entries: readonly string[] = []) {
    const forms: string[][] = [];
    for (const entry of entries) {
      for (const reading of pathReadings(entry)) {
        if (reading.length === 0 || reading.includes('..')) continue;
        if (!forms.some((f) => f.length === reading.length && startsWith(f, reading))) forms.push(reading);
      }
    }
    this.entries = forms;
  }

  get size(): number {
    return this.entries.length;
  }

  /** True when the path is a hidden path or lies below one. */
  isHidden(path: string | readonly string[]): boolean {
    if (this.entries.length === 0) return false;
    return pathReadings(path).some((reading) => this.entries.some((entry) => startsWith(reading, entry)));
  }

  /**
   * True when the path is hidden, or a hidden path lies below it, so that
   * moving the path (or moving a folder to it) would carry content out of a
   * hidden path or into one. Same readings and folding as isHidden; a reading
   * that resolves to the base contains every hidden path.
   */
  overlapsHidden(path: string | readonly string[]): boolean {
    if (this.entries.length === 0) return false;
    return pathReadings(path).some((reading) => this.entries.some((entry) =>
      reading.length === 0 || startsWith(reading, entry) || startsWith(entry, reading)));
  }
}

/**
 * Parse FASTMAIL_WEBDAV_HIDDEN_PATHS: comma-separated paths relative to the
 * WebDAV base. Leading and trailing slashes are ignored. An entry that would
 * hide the base itself, or that uses '.' / '..', is a configuration error.
 */
export function parseHiddenPaths(raw: string | undefined): HiddenPaths {
  if (typeof raw !== 'string' || raw.trim() === '') return new HiddenPaths();
  const entries: string[] = [];
  for (const part of raw.split(',')) {
    const entry = part.trim().replace(/^\/+/, '').replace(/\/+$/, '');
    if (part.trim() === '') continue;
    if (entry === '') {
      throw new Error('FASTMAIL_WEBDAV_HIDDEN_PATHS must not hide the WebDAV base itself.');
    }
    const segments = entry.split('/');
    if (segments.some((s) => s === '' || s === '.' || s === '..')) {
      throw new Error('FASTMAIL_WEBDAV_HIDDEN_PATHS entries must be plain relative paths (no empty, "." or ".." segments).');
    }
    // eslint-disable-next-line no-control-regex
    if (/[\u0000-\u001f\u007f\\]/.test(entry)) {
      throw new Error('FASTMAIL_WEBDAV_HIDDEN_PATHS entries must not contain control characters or backslashes.');
    }
    entries.push(entry);
  }
  const hidden = new HiddenPaths(entries);
  if (entries.length > 0 && hidden.size === 0) {
    throw new Error('FASTMAIL_WEBDAV_HIDDEN_PATHS entries must name a path below the WebDAV base.');
  }
  return hidden;
}
