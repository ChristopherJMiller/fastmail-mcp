// Pure helpers for the read-only file tools: deciding how to show a file,
// decoding text in its declared or detected charset, and name globs.

export type FileKind = 'text' | 'image' | 'binary' | 'unknown';

// Image formats MCP clients render as image content.
const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
};
const IMAGE_MIME = new Set(Object.values(IMAGE_TYPES));

const TEXT_EXTENSIONS = new Set([
  'txt', 'text', 'md', 'markdown', 'mdx', 'rst', 'adoc', 'org', 'tex', 'bib',
  'csv', 'tsv', 'json', 'jsonl', 'ndjson', 'yaml', 'yml', 'toml', 'ini', 'cfg', 'conf',
  'xml', 'html', 'htm', 'xhtml', 'css', 'svg', 'ics', 'vcf', 'srt', 'vtt', 'log', 'diff', 'patch',
  'js', 'mjs', 'cjs', 'ts', 'tsx', 'jsx', 'py', 'rb', 'go', 'rs', 'java', 'kt', 'swift',
  'c', 'h', 'cc', 'cpp', 'hpp', 'cs', 'php', 'pl', 'lua', 'r', 'sql', 'sh', 'bash', 'zsh', 'fish', 'ps1',
  'nix', 'tf', 'hcl', 'dockerfile', 'makefile', 'gitignore', 'base', 'canvas',
]);

const BINARY_EXTENSIONS = new Set([
  'pdf', 'zip', 'gz', 'tgz', 'bz2', 'xz', '7z', 'rar', 'tar', 'iso', 'dmg', 'exe', 'dll', 'so', 'bin',
  'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'odt', 'ods', 'odp', 'pages', 'numbers', 'key', 'epub',
  'mp3', 'm4a', 'aac', 'flac', 'wav', 'ogg', 'opus', 'mp4', 'm4v', 'mov', 'mkv', 'avi', 'webm',
  'heic', 'heif', 'tif', 'tiff', 'bmp', 'ico', 'psd', 'raw', 'cr2', 'nef', 'dng', 'avif',
  'ttf', 'otf', 'woff', 'woff2', 'sqlite', 'db', 'jar', 'class', 'wasm',
]);

function extensionOf(name: string): string {
  const lower = name.toLowerCase();
  const dot = lower.lastIndexOf('.');
  if (dot <= 0) return lower; // dotfiles and extension-less names like "Makefile"
  return lower.slice(dot + 1);
}

/** The media type without parameters, lower-cased; null when absent or opaque. */
export function baseMediaType(contentType: string | null | undefined): string | null {
  if (!contentType) return null;
  const base = contentType.split(';')[0].trim().toLowerCase();
  return base === '' ? null : base;
}

function isTextualMediaType(type: string): boolean {
  return type.startsWith('text/')
    || type.endsWith('+json')
    || type.endsWith('+xml')
    || [
      'application/json', 'application/xml', 'application/javascript', 'application/ecmascript',
      'application/x-javascript', 'application/yaml', 'application/x-yaml', 'application/toml',
      'application/x-sh', 'application/x-shellscript', 'application/sql', 'application/csv',
      'application/x-ndjson', 'application/ld+json', 'application/x-tex', 'application/x-subrip',
    ].includes(type);
}

/**
 * How read_file should show a file: as text, as image content, as metadata
 * only (binary), or "unknown", which means sniff the first bytes.
 */
export function classifyFile(contentType: string | null | undefined, name: string): FileKind {
  const type = baseMediaType(contentType);
  const ext = extensionOf(name);
  if (type && IMAGE_MIME.has(type)) return 'image';
  if (!type || type === 'application/octet-stream' || type === 'binary/octet-stream') {
    if (IMAGE_TYPES[ext]) return 'image';
    if (TEXT_EXTENSIONS.has(ext)) return 'text';
    if (BINARY_EXTENSIONS.has(ext)) return 'binary';
    return 'unknown';
  }
  if (isTextualMediaType(type)) return 'text';
  // A server that labels Markdown or similar as some other type still holds text.
  if (TEXT_EXTENSIONS.has(ext) && !type.startsWith('image/') && !type.startsWith('audio/') && !type.startsWith('video/')) return 'text';
  return 'binary';
}

/** The MIME type to send image content as, or null if not a renderable image. */
export function imageMimeType(contentType: string | null | undefined, name: string): string | null {
  const type = baseMediaType(contentType);
  if (type && IMAGE_MIME.has(type)) return type === 'image/jpg' ? 'image/jpeg' : type;
  return IMAGE_TYPES[extensionOf(name)] ?? null;
}

/** Whether read_file should extract a PDF's text: by media type or by the .pdf extension. */
export function isPdf(contentType: string | null | undefined, name: string): boolean {
  const type = baseMediaType(contentType);
  return type === 'application/pdf' || type === 'application/x-pdf' || extensionOf(name) === 'pdf';
}

const TEXT_TYPES: Record<string, string> = {
  md: 'text/markdown', markdown: 'text/markdown', html: 'text/html', htm: 'text/html', css: 'text/css',
  csv: 'text/csv', tsv: 'text/tab-separated-values', ics: 'text/calendar', vcf: 'text/vcard',
  json: 'application/json', xml: 'application/xml', yaml: 'application/yaml', yml: 'application/yaml',
  svg: 'image/svg+xml', js: 'text/javascript', mjs: 'text/javascript',
};

/**
 * The media type write_file stores when the caller gives none: from the
 * extension, with charset=utf-8 for text written from `content`.
 */
export function guessContentType(name: string, fromText: boolean): string {
  const ext = extensionOf(name);
  if (IMAGE_TYPES[ext]) return IMAGE_TYPES[ext];
  if (ext === 'pdf') return 'application/pdf';
  const textType = TEXT_TYPES[ext] ?? (fromText || TEXT_EXTENSIONS.has(ext) ? 'text/plain' : null);
  if (!textType) return 'application/octet-stream';
  return fromText ? `${textType}; charset=utf-8` : textType;
}

function charsetOf(contentType: string | null | undefined): string | null {
  if (!contentType) return null;
  const match = /;\s*charset\s*=\s*"?([^";\s]+)"?/i.exec(contentType);
  return match ? match[1].trim().toLowerCase() : null;
}

/**
 * Decode text bytes. A byte-order mark wins, then the declared charset, then
 * UTF-8 if the bytes are valid UTF-8, then windows-1252 (which never fails).
 * `truncated` means the bytes are a prefix of the file, so an incomplete
 * character at the end is held back instead of decoded as garbage.
 */
export function decodeText(
  bytes: Uint8Array,
  contentType: string | null | undefined,
  truncated = false,
): { text: string; encoding: string; note?: string } {
  const decode = (label: string, data: Uint8Array, fatal: boolean) =>
    new TextDecoder(label, { fatal, ignoreBOM: false }).decode(data, { stream: truncated });

  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return { text: decode('utf-8', bytes, false), encoding: 'utf-8' };
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return { text: decode('utf-16le', bytes, false), encoding: 'utf-16le' };
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return { text: decode('utf-16be', bytes, false), encoding: 'utf-16be' };
  }

  const declared = charsetOf(contentType);
  let note: string | undefined;
  if (declared) {
    try {
      const decoder = new TextDecoder(declared);
      return { text: decoder.decode(bytes, { stream: truncated }), encoding: decoder.encoding };
    } catch {
      note = `declared charset "${declared}" is not supported; decoded by detection instead`;
    }
  }
  try {
    return { text: decode('utf-8', bytes, true), encoding: 'utf-8', ...(note && { note }) };
  } catch {
    return {
      text: decode('windows-1252', bytes, false),
      encoding: 'windows-1252',
      note: note ?? 'not valid UTF-8; decoded as windows-1252',
    };
  }
}

/**
 * Sniff whether bytes of unknown type are text: no NUL bytes in the first
 * 8 KiB, and valid UTF-8 there (allowing a character cut at the end).
 */
export function looksLikeText(bytes: Uint8Array): boolean {
  const head = bytes.subarray(0, 8192);
  if (head.includes(0)) return false;
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(head, { stream: head.length < bytes.length });
    return true;
  } catch {
    return false;
  }
}

const GLOB_MAX_LENGTH = 200;
const GLOB_MAX_EXPANSIONS = 64;

type GlobToken =
  | { kind: 'char'; ch: string }
  | { kind: 'one' }
  | { kind: 'star' }
  | { kind: 'globstar' }
  | { kind: 'dirs' }
  | { kind: 'class'; negate: boolean; ranges: Array<[string, string]> };

// Expand top-level {a,b} groups (not nested) into plain patterns.
function expandBraces(glob: string): string[] {
  let results = [''];
  let i = 0;
  while (i < glob.length) {
    const c = glob[i];
    const close = c === '{' ? glob.indexOf('}', i + 1) : -1;
    if (c === '{' && close > i) {
      const options = glob.slice(i + 1, close).split(',');
      const next: string[] = [];
      for (const prefix of results) for (const option of options) next.push(prefix + option);
      if (next.length > GLOB_MAX_EXPANSIONS) throw new Error(`glob has too many {a,b} alternatives (max ${GLOB_MAX_EXPANSIONS})`);
      results = next;
      i = close + 1;
    } else {
      results = results.map((prefix) => prefix + c);
      i++;
    }
  }
  return results;
}

function tokenize(pattern: string): GlobToken[] {
  const tokens: GlobToken[] = [];
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i];
    if (c === '*') {
      if (pattern[i + 1] === '*') {
        i++;
        if (pattern[i + 1] === '/') {
          i++;
          tokens.push({ kind: 'dirs' });
        } else {
          tokens.push({ kind: 'globstar' });
        }
      } else {
        tokens.push({ kind: 'star' });
      }
    } else if (c === '?') {
      tokens.push({ kind: 'one' });
    } else if (c === '[' && pattern.indexOf(']', i + 2) > 0) {
      const close = pattern.indexOf(']', i + 2);
      let body = pattern.slice(i + 1, close);
      let negate = false;
      if (body.startsWith('!') || body.startsWith('^')) {
        negate = true;
        body = body.slice(1);
      }
      const chars = Array.from(body.toLowerCase());
      const ranges: Array<[string, string]> = [];
      for (let k = 0; k < chars.length; k++) {
        if (chars[k + 1] === '-' && k + 2 < chars.length) {
          ranges.push([chars[k], chars[k + 2]]);
          k += 2;
        } else {
          ranges.push([chars[k], chars[k]]);
        }
      }
      tokens.push({ kind: 'class', negate, ranges });
      i = close;
    } else {
      tokens.push({ kind: 'char', ch: c.toLowerCase() });
    }
  }
  return tokens;
}

function matchTokens(tokens: GlobToken[], s: string[]): boolean {
  const n = s.length;
  let dp = Array.from({ length: n + 1 }, () => false);
  dp[0] = true;
  for (const token of tokens) {
    const next = Array.from({ length: n + 1 }, () => false);
    switch (token.kind) {
      case 'star':
        for (let j = 0; j <= n; j++) next[j] = dp[j] || (j > 0 && next[j - 1] && s[j - 1] !== '/');
        break;
      case 'globstar':
        for (let j = 0; j <= n; j++) next[j] = dp[j] || (j > 0 && next[j - 1]);
        break;
      case 'dirs': {
        // Zero or more whole "segment/" runs.
        let open = false;
        for (let j = 0; j <= n; j++) {
          if (j > 0 && s[j - 1] === '/') {
            next[j] = dp[j] || open;
            open = false;
          } else {
            next[j] = dp[j];
          }
          if (next[j]) open = true;
        }
        break;
      }
      default:
        for (let j = 0; j < n; j++) {
          if (!dp[j]) continue;
          const ch = s[j];
          let ok: boolean;
          if (token.kind === 'char') ok = ch === token.ch;
          else if (token.kind === 'one') ok = ch !== '/';
          else {
            const inClass = token.ranges.some(([lo, hi]) => ch >= lo && ch <= hi);
            ok = ch !== '/' && inClass !== token.negate;
          }
          if (ok) next[j + 1] = true;
        }
    }
    dp = next;
  }
  return dp[n];
}

/**
 * Compile a glob into a case-insensitive matcher. Supported: `*` (within one
 * path segment), `**` (across segments; followed by a slash it means zero
 * or more directories),
 * `?`, `[abc]` / `[a-z]` / `[!abc]`, and `{a,b}` alternatives (not nested).
 * Everything else is literal. Matching is a dynamic program, linear in the
 * pattern times the name, so no pattern can make it backtrack exponentially.
 */
export function compileGlob(glob: string): (candidate: string) => boolean {
  if (typeof glob !== 'string' || glob.length === 0) throw new Error('glob is required');
  if (glob.length > GLOB_MAX_LENGTH) throw new Error(`glob is too long (max ${GLOB_MAX_LENGTH} characters)`);
  const patterns = expandBraces(glob.normalize('NFC')).map(tokenize);
  return (candidate: string) => {
    const chars = Array.from(candidate.normalize('NFC').toLowerCase());
    return patterns.some((tokens) => matchTokens(tokens, chars));
  };
}
