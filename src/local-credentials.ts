import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { ConfigError } from './config.js';

// Command-line credential sources for a local (stdio) server:
//   --token-file <path>  read FASTMAIL_API_TOKEN from a file
//   --firefox-token      borrow the signed-in Fastmail session from Firefox

export interface BrowserSession {
  token: string;
  cookies: string;
}

/**
 * Rebuild the session token from Firefox's localStorage blob. The value is a
 * compressed structured clone: the hash parts are plain ASCII but the account
 * id is a binary back-reference, so that comes from the other keys
 * ("owm:<account>:broadcast").
 */
export function parseFirefoxToken(blob: Buffer, keys: string): string | null {
  const account = /owm:([a-f0-9]+):broadcast/.exec(keys)?.[1];
  const marker = blob.indexOf('fma1-');
  if (!account || marker < 0) return null;
  // latin1 keeps one character per byte, so binary bytes cannot shift the match.
  const tail = blob.subarray(marker + 5).toString('latin1');
  const hash = /-[a-f0-9]{32}-\d+-[a-f0-9]{32}/.exec(tail)?.[0];
  return hash ? `fma1-${account}${hash}` : null;
}

function query(database: string, sql: string): string {
  return execFileSync('sqlite3', ['-readonly', database, sql], { encoding: 'utf8', timeout: 5000, stdio: ['ignore', 'pipe', 'ignore'] }).trim();
}

export function extractFirefoxSession(firefoxDir: string = join(homedir(), '.mozilla', 'firefox')): BrowserSession | null {
  let profile: string | undefined;
  try {
    profile = readdirSync(firefoxDir)
      .filter((entry) => /\.default(-|$)/.test(entry))
      .map((entry) => join(firefoxDir, entry))
      .find((dir) => existsSync(localStoragePath(dir)));
  } catch {
    return null;
  }
  if (!profile) return null;

  // Firefox locks the live databases, so query copies in a private directory.
  const work = mkdtempSync(join(tmpdir(), 'fastmail-mcp-'));
  try {
    const storage = join(work, 'ls.sqlite');
    copyFileSync(localStoragePath(profile), storage);
    const hex = query(storage, "SELECT hex(value) FROM data WHERE key='sessions';");
    const token = parseFirefoxToken(Buffer.from(hex, 'hex'), query(storage, 'SELECT key FROM data;'));
    if (!token) return null;

    let cookies = '';
    try {
      const jar = join(work, 'cookies.sqlite');
      copyFileSync(join(profile, 'cookies.sqlite'), jar);
      // Recent cookies may still be in the write-ahead log.
      const wal = join(profile, 'cookies.sqlite-wal');
      if (existsSync(wal)) copyFileSync(wal, `${jar}-wal`);
      const rows = execFileSync('sqlite3', [jar, "SELECT name || '=' || value FROM moz_cookies WHERE (host = 'fastmail.com' OR host LIKE '%.fastmail.com') AND name LIKE '\\_\\_Host-%' ESCAPE '\\';"], { encoding: 'utf8', timeout: 5000, stdio: ['ignore', 'pipe', 'ignore'] });
      // Only printable ASCII is legal in the header.
      cookies = rows.split('\n').filter((row) => /^[\x21-\x7e]+$/.test(row)).join('; ');
    } catch {
      // The token alone still serves everything but Sieve writes and tests.
    }
    return { token, cookies };
  } catch {
    return null;
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
}

function localStoragePath(profile: string): string {
  return join(profile, 'storage', 'default', 'https+++app.fastmail.com', 'ls', 'data.sqlite');
}

/** Apply the credential flags to `env`. Messages never include a credential. */
export function loadLocalCredentials(
  args: string[],
  env: NodeJS.ProcessEnv = process.env,
  extract: () => BrowserSession | null = extractFirefoxSession,
): void {
  const fileFlag = args.indexOf('--token-file');
  if (fileFlag !== -1) {
    const path = args[fileFlag + 1];
    if (!path || path.startsWith('--')) throw new ConfigError('--token-file needs a path.');
    let token: string;
    try {
      token = readFileSync(path, 'utf8').trim();
    } catch {
      throw new ConfigError('--token-file could not be read.');
    }
    if (!token) throw new ConfigError('--token-file is empty.');
    env.FASTMAIL_API_TOKEN = token;
  }

  if (!args.includes('--firefox-token')) return;
  if (env.FASTMAIL_HTTP_ADDR?.trim()) {
    throw new ConfigError('--firefox-token is for local (stdio) use only and cannot be combined with FASTMAIL_HTTP_ADDR.');
  }
  const session = extract();
  if (session) {
    env.FASTMAIL_API_TOKEN = session.token;
    if (session.cookies) env.FASTMAIL_COOKIES = session.cookies;
    else delete env.FASTMAIL_COOKIES;
    console.error('Using the Fastmail session from Firefox');
  } else {
    console.error('No Fastmail session found in Firefox; using FASTMAIL_API_TOKEN if it is set');
  }
}
