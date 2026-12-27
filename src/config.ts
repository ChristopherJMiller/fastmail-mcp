// Startup configuration shared by the stdio and HTTP entry points. Kept pure
// (env in, values or ConfigError out) so every rule is unit-testable without
// starting a server.

/**
 * A configuration problem that stops startup. Its message is printed as-is, so
 * it must only ever name settings and expected shapes, never a setting's value
 * when that value could be a credential.
 */
export class ConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ConfigError';
  }
}

export interface ListenAddress {
  /** Undefined means every interface (Node's default for `listen(port)`). */
  host?: string;
  port: number;
}

/**
 * Parse FASTMAIL_HTTP_ADDR: `:8080`, `8080`, `127.0.0.1:8080` or `[::1]:8080`.
 * Port 0 asks the OS for a free port (used by tests).
 */
export function parseHttpAddr(raw: string): ListenAddress {
  const value = raw.trim();
  let host: string | undefined;
  let portText: string;
  const bracketed = /^\[([^\]]+)\]:(\d+)$/.exec(value);
  if (bracketed) {
    host = bracketed[1];
    portText = bracketed[2];
  } else if (/^\d+$/.test(value)) {
    portText = value;
  } else {
    const idx = value.lastIndexOf(':');
    if (idx < 0 || value.indexOf(':') !== idx) {
      throw new ConfigError('FASTMAIL_HTTP_ADDR must look like ":8080", "8080", "127.0.0.1:8080" or "[::1]:8080".');
    }
    host = value.slice(0, idx) || undefined;
    portText = value.slice(idx + 1);
  }
  if (!/^\d+$/.test(portText)) {
    throw new ConfigError('FASTMAIL_HTTP_ADDR must end in a numeric port.');
  }
  const port = Number(portText);
  if (!Number.isInteger(port) || port < 0 || port > 65535) {
    throw new ConfigError('FASTMAIL_HTTP_ADDR port must be between 0 and 65535.');
  }
  return { host, port };
}

export interface HttpAuthConfig {
  issuer: string;
  expectedClientId: string;
  allowedEmailsFile: string;
}

function envValue(env: NodeJS.ProcessEnv, key: string): string | undefined {
  const raw = env[key];
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim();
  return trimmed === '' ? undefined : trimmed;
}

/**
 * HTTP mode verifies every bearer token itself, so it refuses to start unless
 * all three settings are present. There is deliberately no way to turn the
 * check off. OIDC_ISSUER is checked first: the image smoke test asserts on
 * exactly "OIDC_ISSUER is required".
 */
export function readHttpAuthConfig(env: NodeJS.ProcessEnv = process.env): HttpAuthConfig {
  const issuer = envValue(env, 'OIDC_ISSUER');
  if (!issuer) {
    throw new ConfigError('OIDC_ISSUER is required in HTTP mode (FASTMAIL_HTTP_ADDR is set).');
  }
  const expectedClientId = envValue(env, 'EXPECTED_CLIENT_ID');
  if (!expectedClientId) {
    throw new ConfigError('EXPECTED_CLIENT_ID is required in HTTP mode (FASTMAIL_HTTP_ADDR is set).');
  }
  const allowedEmailsFile = envValue(env, 'ALLOWED_EMAILS_FILE');
  if (!allowedEmailsFile) {
    throw new ConfigError('ALLOWED_EMAILS_FILE is required in HTTP mode (FASTMAIL_HTTP_ADDR is set).');
  }
  let parsed: URL;
  try {
    parsed = new URL(issuer);
  } catch {
    throw new ConfigError('OIDC_ISSUER must be an absolute URL.');
  }
  if (parsed.protocol !== 'https:' && !isLoopbackHost(parsed.hostname)) {
    // Keys fetched over cleartext could be swapped in transit, which would let
    // anyone mint tokens this server accepts. Loopback is allowed for tests.
    throw new ConfigError('OIDC_ISSUER must use HTTPS (plain HTTP is accepted only for loopback hosts).');
  }
  if (parsed.username || parsed.password || parsed.search || parsed.hash) {
    throw new ConfigError('OIDC_ISSUER must not carry credentials, a query or a fragment.');
  }
  return { issuer, expectedClientId, allowedEmailsFile };
}

export function isLoopbackHost(hostname: string): boolean {
  return hostname === 'localhost' || hostname === '127.0.0.1' || hostname === '[::1]' || hostname === '::1';
}

const MIB = 1024 * 1024;

/** Bounds on PDF text extraction in read_file. */
export interface PdfLimits {
  /** FASTMAIL_PDF_MAX_BYTES: larger PDFs are not downloaded. */
  maxBytes: number;
  /** FASTMAIL_PDF_MAX_PAGES: pages after this are not read. */
  maxPages: number;
  /** FASTMAIL_PDF_MAX_CHARS: the returned text is cut here. */
  maxChars: number;
  /** FASTMAIL_PDF_TIMEOUT_MS: wall-clock limit; the worker is then terminated. */
  timeoutMs: number;
}

/** Settings of the files and files-write tool groups. */
export interface FilesConfig {
  /** FASTMAIL_MAX_UPLOAD_BYTES: the largest file write_file accepts (decoded size). */
  maxUploadBytes: number;
  /**
   * FASTMAIL_WEBDAV_TRASH_DIR, relative to the WebDAV base, where delete_file
   * moves things. Validated against the hidden paths by the WebDAV client.
   */
  trashDir: string;
  pdf: PdfLimits;
}

export const FILES_CONFIG_DEFAULTS: FilesConfig = {
  maxUploadBytes: 8 * MIB,
  trashDir: 'Trash/fastmail-mcp',
  pdf: { maxBytes: 25 * MIB, maxPages: 200, maxChars: 200_000, timeoutMs: 20_000 },
};

function boundedInt(env: NodeJS.ProcessEnv, key: string, fallback: number, max: number): number {
  const raw = envValue(env, key);
  if (raw === undefined) return fallback;
  const value = /^\d+$/.test(raw) ? Number(raw) : NaN;
  if (!Number.isSafeInteger(value) || value < 1 || value > max) {
    throw new ConfigError(`${key} must be a whole number from 1 to ${max}.`);
  }
  return value;
}

/** Read the file tools' limits and trash folder; an unusable value is a ConfigError. */
export function readFilesConfig(env: NodeJS.ProcessEnv = process.env): FilesConfig {
  const d = FILES_CONFIG_DEFAULTS;
  const trashDir = (envValue(env, 'FASTMAIL_WEBDAV_TRASH_DIR') ?? d.trashDir).replace(/^\/+/, '').replace(/\/+$/, '');
  return {
    maxUploadBytes: boundedInt(env, 'FASTMAIL_MAX_UPLOAD_BYTES', d.maxUploadBytes, 64 * MIB),
    trashDir,
    pdf: {
      maxBytes: boundedInt(env, 'FASTMAIL_PDF_MAX_BYTES', d.pdf.maxBytes, 256 * MIB),
      maxPages: boundedInt(env, 'FASTMAIL_PDF_MAX_PAGES', d.pdf.maxPages, 10_000),
      maxChars: boundedInt(env, 'FASTMAIL_PDF_MAX_CHARS', d.pdf.maxChars, 10_000_000),
      timeoutMs: boundedInt(env, 'FASTMAIL_PDF_TIMEOUT_MS', d.pdf.timeoutMs, 600_000),
    },
  };
}

/**
 * readFilesConfig, or the defaults when a setting is unusable: for tool
 * descriptions, so tools/list keeps working (a bad value is reported at
 * startup and when a tool is used).
 */
export function filesConfigOrDefaults(env: NodeJS.ProcessEnv = process.env): FilesConfig {
  try {
    return readFilesConfig(env);
  } catch {
    return FILES_CONFIG_DEFAULTS;
  }
}

/** The HTTP request body cap without the write tools: tool calls are small. */
export const BASE_REQUEST_BODY_BYTES = MIB;
/** Room for the JSON-RPC envelope and the other arguments around an upload. */
const REQUEST_OVERHEAD_BYTES = 64 * 1024;

/**
 * The HTTP request body cap. With the write tools enabled it must hold a
 * base64 upload (content_base64) of FASTMAIL_MAX_UPLOAD_BYTES plus the
 * request around it; otherwise it stays at the base cap.
 */
export function requestBodyLimit(maxUploadBytes: number, writeEnabled: boolean): number {
  if (!writeEnabled) return BASE_REQUEST_BODY_BYTES;
  return Math.max(BASE_REQUEST_BODY_BYTES, 4 * Math.ceil(maxUploadBytes / 3) + REQUEST_OVERHEAD_BYTES);
}
