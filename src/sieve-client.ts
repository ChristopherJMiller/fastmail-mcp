import { constants } from 'node:fs';
import { chmod, lstat, mkdir, open } from 'node:fs/promises';
import { homedir } from 'node:os';
import { isAbsolute, join } from 'node:path';
import type { FastmailAuth } from './auth.js';
import { JmapClient, type JmapRequest, type JmapResponse, type JmapSession } from './jmap-client.js';
import { jmapFetch } from './jmap-transport.js';

// Sieve mail filters over Fastmail's vendor JMAP methods. An API token's session
// does not offer them, so even reads need --firefox-token. SieveBlocks/set and
// SieveTest/test only answer a browser session (cookies plus the trusted-client
// header) as well.

export interface SieveBlocks {
  id: string;
  sieveRequire: string;
  sieveForBlocked: string;
  sieveForRules: string;
  sieveAtStart: string;
  sieveAtMiddle: string;
  sieveAtEnd: string;
}

type SieveField = keyof Omit<SieveBlocks, 'id'>;

/** Local file for each block, in the order Fastmail runs them. */
export const SIEVE_FILES: ReadonlyArray<readonly [file: string, field: SieveField]> = [
  ['require.sieve', 'sieveRequire'],
  ['blocked.sieve', 'sieveForBlocked'],
  ['custom-start.sieve', 'sieveAtStart'],
  ['rules.sieve', 'sieveForRules'],
  ['custom-middle.sieve', 'sieveAtMiddle'],
  ['custom-end.sieve', 'sieveAtEnd'],
];

/** The only blocks Fastmail lets a client write, by push_sieve_filters name. */
export const WRITABLE_SIEVE_BLOCKS: Readonly<Record<string, SieveField>> = {
  'custom-start': 'sieveAtStart',
  'custom-middle': 'sieveAtMiddle',
  'custom-end': 'sieveAtEnd',
};

const WRITABLE_FIELDS: ReadonlySet<string> = new Set(Object.values(WRITABLE_SIEVE_BLOCKS));
const MAX_SIEVE_FILE_BYTES = 1024 * 1024;
const BROWSER_SESSION_REQUIRED = 'needs a Fastmail browser session: start the server with --firefox-token.';

/** Where pull/push keep the scripts. Private to the user, unlike a fixed /tmp path. */
export function sieveDir(env: NodeJS.ProcessEnv = process.env): string {
  const configured = env.FASTMAIL_SIEVE_DIR?.trim();
  if (configured) {
    if (!isAbsolute(configured)) throw new Error('FASTMAIL_SIEVE_DIR must be an absolute path');
    return configured;
  }
  const xdg = env.XDG_CACHE_HOME?.trim();
  return join(xdg && isAbsolute(xdg) ? xdg : join(homedir(), '.cache'), 'fastmail-mcp', 'sieve');
}

async function ensurePrivateDir(dir: string): Promise<void> {
  await mkdir(dir, { recursive: true, mode: 0o700 });
  const info = await lstat(dir);
  if (!info.isDirectory()) throw new Error('The Sieve directory is not a directory');
  await chmod(dir, 0o700);
}

async function writePrivateFile(path: string, content: string): Promise<void> {
  // O_NOFOLLOW: never write through a symlink planted at the target.
  const handle = await open(path, constants.O_WRONLY | constants.O_CREAT | constants.O_TRUNC | constants.O_NOFOLLOW, 0o600);
  try {
    await handle.writeFile(content, 'utf8');
  } finally {
    await handle.close();
  }
}

async function readSieveFile(path: string): Promise<string> {
  const handle = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW);
  try {
    const info = await handle.stat();
    if (!info.isFile()) throw new Error('not a regular file');
    if (info.size > MAX_SIEVE_FILE_BYTES) throw new Error('larger than 1 MiB');
    return await handle.readFile('utf8');
  } finally {
    await handle.close();
  }
}

export class SieveClient extends JmapClient {
  private readonly sieveAuth: FastmailAuth;

  constructor(auth: FastmailAuth) {
    super(auth);
    this.sieveAuth = auth;
  }

  /** Vendor methods need the full capability list; ordinary JMAP calls do not. */
  private allUsing(session: JmapSession): string[] {
    const names = Object.keys(session.capabilities ?? {});
    return names.length > 0 ? names : ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'];
  }

  private async postWithBrowserSession(url: string, headers: Record<string, string>, request: JmapRequest, label: string): Promise<JmapResponse> {
    const response = await jmapFetch(url, { method: 'POST', headers, body: JSON.stringify(request) });
    if (!response.ok) {
      throw new Error(`${label} failed: ${response.status}${response.statusText ? ' ' + response.statusText : ''}`);
    }
    const data = await response.json() as JmapResponse;
    if (!data || !Array.isArray(data.methodResponses)) {
      throw new Error(`${label} returned an invalid response`);
    }
    return data;
  }

  async getSieveBlocks(): Promise<SieveBlocks> {
    const session = await this.getSession();
    const response = await this.makeRequest({
      using: this.allUsing(session),
      methodCalls: [['SieveBlocks/get', { accountId: session.accountId, ids: ['singleton'] }, 'sieveGet']],
    });
    const blocks = this.getListResult(response, 0)[0];
    if (!blocks) throw new Error('No SieveBlocks found in account');
    return blocks as SieveBlocks;
  }

  async updateSieveBlocks(updates: Partial<Record<SieveField, string>>): Promise<void> {
    const fields = Object.keys(updates);
    if (fields.length === 0) throw new Error('No Sieve blocks to update');
    for (const field of fields) {
      if (!WRITABLE_FIELDS.has(field)) throw new Error(`Sieve block ${field} is read-only`);
    }
    const cookieHeaders = this.sieveAuth.getCookieHeaders();
    if (!cookieHeaders) throw new Error(`Updating Sieve filters ${BROWSER_SESSION_REQUIRED}`);

    const session = await this.getSession();
    const response = await this.postWithBrowserSession(
      session.apiUrl,
      { ...this.sieveAuth.getAuthHeaders(), ...cookieHeaders },
      {
        using: this.allUsing(session),
        methodCalls: [['SieveBlocks/set', { accountId: session.accountId, update: { singleton: updates } }, 'sieveSet']],
      },
      'Sieve update',
    );
    const result = this.getMethodResult(response, 0);
    const failure = result?.notUpdated?.singleton;
    if (failure) {
      throw new Error(`Failed to update sieve blocks: ${failure.type}${failure.description ? ' - ' + failure.description : ''}`);
    }
    // Never report success for a write the server did not acknowledge.
    if (!result?.updated || !Object.prototype.hasOwnProperty.call(result.updated, 'singleton')) {
      throw new Error('Fastmail did not confirm the Sieve update');
    }
  }

  async testSieveScript(sieveScript: string, rawEmail: string): Promise<string> {
    const cookieHeaders = this.sieveAuth.getCookieHeaders();
    if (!cookieHeaders) throw new Error(`Testing Sieve scripts ${BROWSER_SESSION_REQUIRED}`);
    const response = await this.postWithBrowserSession(
      `${this.sieveAuth.getBaseUrl()}/anon/sievetest`,
      cookieHeaders,
      {
        using: ['urn:ietf:params:jmap:core', 'https://www.fastmail.com/dev/sievetest'],
        methodCalls: [['SieveTest/test', { sieveScript, email: rawEmail }, 'sieveTest']],
      },
      'Sieve test',
    );
    return this.getMethodResult(response, 0)?.sieveResponse || '';
  }

  async pullSieveToFiles(dir: string): Promise<string[]> {
    const blocks = await this.getSieveBlocks();
    await ensurePrivateDir(dir);
    const paths: string[] = [];
    for (const [file, field] of SIEVE_FILES) {
      const path = join(dir, file);
      await writePrivateFile(path, blocks[field] || '');
      paths.push(path);
    }
    return paths;
  }

  async pushSieveFromFiles(dir: string, blockNames: string[]): Promise<void> {
    const updates: Partial<Record<SieveField, string>> = {};
    for (const name of blockNames) {
      if (!Object.prototype.hasOwnProperty.call(WRITABLE_SIEVE_BLOCKS, name)) {
        throw new Error(`Unknown or read-only block: ${name}. Writable blocks: ${Object.keys(WRITABLE_SIEVE_BLOCKS).join(', ')}`);
      }
      try {
        updates[WRITABLE_SIEVE_BLOCKS[name]] = await readSieveFile(join(dir, `${name}.sieve`));
      } catch (error) {
        const reason = error instanceof Error ? error.message : String(error);
        throw new Error(`Could not read ${name}.sieve (run pull_sieve_filters first): ${reason}`, { cause: error });
      }
    }
    await this.updateSieveBlocks(updates);
  }
}

/** The pulled files joined in execution order, for testing before a push. */
export async function assembleLocalSieve(dir: string): Promise<string> {
  const parts: string[] = [];
  for (const [file] of SIEVE_FILES) {
    try {
      parts.push(await readSieveFile(join(dir, file)));
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      throw new Error(`Could not read ${file} (run pull_sieve_filters first): ${reason}`, { cause: error });
    }
  }
  return parts.filter((part) => part.trim()).join('\n\n');
}

export interface SieveRuleSummary {
  name: string | null;
  searchQuery: string | null;
  actions: string[];
}

/** Summarise the script Fastmail generates from the rules in its settings UI. */
export function parseSieveRuleSummary(sieveForRules: string): SieveRuleSummary[] {
  const rules: SieveRuleSummary[] = [];
  for (const block of sieveForRules.split(/(?=^# (?:Rule |Search: ))/m)) {
    const text = block.trim();
    if (!/^# (?:Rule |Search: )/.test(text)) continue;
    const actions: string[] = [];
    if (text.includes('set "read" "Y"')) actions.push('mark read');
    if (text.includes('set "deletetotrash" "Y"')) actions.push('delete to trash');
    if (text.includes('set "skipinbox" "Y"')) actions.push('skip inbox');
    if (text.includes('set "stop" "Y"')) actions.push('stop processing');
    if (text.includes('addflag "$notify"')) actions.push('notify');
    if (text.includes('redirect :copy')) {
      const target = /redirect :copy "([^"]+)"/.exec(text)?.[1];
      actions.push(target ? `forward copy to ${target}` : 'forward copy');
    }
    for (const match of text.matchAll(/set "L\d+_([^"]+)" "Y"/g)) {
      actions.push(`label: ${match[1].replace(/_/g, '/')}`);
    }
    rules.push({
      name: /^# Rule (.+)$/m.exec(text)?.[1] ?? null,
      searchQuery: /^# Search: "(.+)"$/m.exec(text)?.[1] ?? null,
      actions,
    });
  }
  return rules;
}
