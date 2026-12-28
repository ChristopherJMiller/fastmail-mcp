#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/server/stdio';
import { Server, ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { FastmailAuth, FastmailConfig } from './auth.js';
import { JmapClient, PostSendCleanupError } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { SieveClient } from './sieve-client.js';
import { listSieveResourceTemplates, listSieveResources, readSieveResource } from './sieve-reference.js';
import { loadLocalCredentials } from './local-credentials.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { HiddenPathError, parseHiddenPaths } from './webdav-paths.js';
import { validateHttpsUrl } from './url-validation.js';
import { redactBearerTokens, registerSecret } from './coerce.js';
import { formatPostSendCleanupWarning } from './error-format.js';
import { findEnvValue, type ToolContext } from './tools/context.js';
import {
  buildToolDefinitions,
  dispatchToolCall,
  enabledToolGroups,
  jmapRequired,
  toolGroupsExplicit,
  type ToolGroup,
} from './tools/index.js';
import { ConfigError, parseHttpAddr, readFilesConfig, readHttpAuthConfig, requestBodyLimit } from './config.js';
import { FileEmailAllowList, OidcTokenVerifier, authenticateRequest, discoverJwksUri } from './http-auth.js';
import { createHttpApp, startHttpServer } from './http-server.js';
import { pathToFileURL } from 'node:url';
import { realpathSync } from 'node:fs';

export const SERVER_VERSION = '1.17.3';

let jmapClient: JmapClient | null = null;
let contactsCalendarClient: ContactsCalendarClient | null = null;
let sieveClient: SieveClient | null = null;
let caldavClient: CalDAVCalendarClient | null = null;
let webdavClient: WebDAVFilesClient | null = null;

function getAuthConfig(): FastmailConfig {
  const tokenInfo = findEnvValue([
    'FASTMAIL_API_TOKEN',
    'USER_CONFIG_FASTMAIL_API_TOKEN',
    'USER_CONFIG_fastmail_api_token',
    'fastmail_api_token',
  ]);
  const apiToken = tokenInfo.value;
  if (!apiToken) {
    throw new ProtocolError(
      ProtocolErrorCode.InvalidRequest,
      'FASTMAIL_API_TOKEN environment variable is required'
    );
  }
  // Register for value-based redaction so an exact token occurrence in any
  // error string is scrubbed even if it doesn't match the token-shape pattern.
  registerSecret(apiToken);

  // Set by --firefox-token. Each cookie value is a credential of its own.
  const cookies = process.env.FASTMAIL_COOKIES?.trim() || undefined;
  registerSecret(cookies);
  for (const cookie of cookies?.split('; ') ?? []) registerSecret(cookie.slice(cookie.indexOf('=') + 1));

  const baseInfo = findEnvValue([
    'FASTMAIL_BASE_URL',
    'USER_CONFIG_FASTMAIL_BASE_URL',
    'USER_CONFIG_fastmail_base_url',
    'fastmail_base_url',
  ]);

  // Opt-in for self-hosted JMAP servers. Required to use any base URL outside
  // the api.fastmail.com / www.fastmailusercontent.com allowlist (which already
  // covers Fastmail's regional hosts, e.g. phl.api.fastmail.com).
  const unsafeInfo = findEnvValue([
    'FASTMAIL_ALLOW_UNSAFE_BASE_URL',
  ]);
  const allowUnsafeBaseUrl = unsafeInfo.value === 'true' || unsafeInfo.value === '1';

  return { apiToken, baseUrl: baseInfo.value, allowUnsafeBaseUrl, cookies };
}

function initializeClient(): JmapClient {
  if (jmapClient) {
    return jmapClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  jmapClient = new JmapClient(auth);
  return jmapClient;
}

function initializeContactsCalendarClient(): ContactsCalendarClient {
  if (contactsCalendarClient) {
    return contactsCalendarClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  contactsCalendarClient = new ContactsCalendarClient(auth);
  return contactsCalendarClient;
}

function initializeSieveClient(): SieveClient {
  sieveClient ??= new SieveClient(new FastmailAuth(getAuthConfig()));
  return sieveClient;
}

function initializeCalDAVClient(): CalDAVCalendarClient | null {
  if (caldavClient) return caldavClient;

  const username = findEnvValue([
    'FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_fastmail_caldav_username',
    'fastmail_caldav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_fastmail_caldav_password',
    'fastmail_caldav_password',
  ]).value;

  if (!username || !password) return null;

  // Register the CalDAV password (and username) for value-based redaction —
  // Basic-auth credentials aren't covered by the token-shape patterns.
  registerSecret(password);
  registerSecret(username);

  caldavClient = new CalDAVCalendarClient({ username, password });
  return caldavClient;
}

function initializeWebDAVClient(): WebDAVFilesClient | null {
  if (webdavClient) return webdavClient;

  const baseUrl = findEnvValue([
    'FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_fastmail_webdav_url',
    'fastmail_webdav_url',
  ]).value;
  const username = findEnvValue([
    'FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_fastmail_webdav_username',
    'fastmail_webdav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_fastmail_webdav_password',
    'fastmail_webdav_password',
  ]).value;

  if (!baseUrl || !username || !password) return null;

  // Register before anything can fail, so no error built from here on can
  // echo a credential: the password, the username, and the Basic blob made
  // from them (in case a header value is ever echoed without its scheme).
  registerSecret(password);
  registerSecret(username);
  registerSecret(Buffer.from(`${username}:${password}`).toString('base64'));

  // The base URL is server config, never a tool argument — tools may only
  // supply relative paths beneath it. HTTPS-only, no embedded credentials.
  validateHttpsUrl(baseUrl, 'FASTMAIL_WEBDAV_URL');

  // Paths no WebDAV operation may touch, enforced in the client's resolver.
  const hiddenPaths = parseHiddenPaths(findEnvValue([
    'FASTMAIL_WEBDAV_HIDDEN_PATHS',
    'USER_CONFIG_FASTMAIL_WEBDAV_HIDDEN_PATHS',
    'USER_CONFIG_fastmail_webdav_hidden_paths',
    'fastmail_webdav_hidden_paths',
  ]).value);

  webdavClient = new WebDAVFilesClient({ baseUrl, username, password, hiddenPaths });
  return webdavClient;
}

const toolContext: ToolContext = {
  serverVersion: SERVER_VERSION,
  getJmapClient: initializeClient,
  getContactsClient: initializeContactsCalendarClient,
  getSieveClient: initializeSieveClient,
  getCalDAVClient: initializeCalDAVClient,
  getWebDAVClient: initializeWebDAVClient,
};

/**
 * Build a server instance with the tool handlers registered. stdio serves one
 * instance for the life of the process; HTTP mode builds one per request
 * (stateless). The Fastmail clients above are shared by every instance.
 */
export function createServer(): Server {
  // The Sieve references are offered only alongside the Sieve tools. A bad
  // FASTMAIL_TOOLS value is reported by runServer, not while importing.
  const sieve = /(?:^|,)\s*sieve\s*(?:,|$)/i.test(process.env.FASTMAIL_TOOLS ?? '');
  const instance = new Server(
    {
      name: 'fastmail-mcp',
      version: SERVER_VERSION,
    },
    {
      capabilities: {
        tools: {},
        ...(sieve && { resources: {} }),
      },
    }
  );
  registerToolHandlers(instance);
  if (sieve) {
    instance.setRequestHandler('resources/list', async () => ({ resources: listSieveResources() }));
    instance.setRequestHandler('resources/templates/list', async () => ({ resourceTemplates: listSieveResourceTemplates() }));
    instance.setRequestHandler('resources/read', async (request) => readSieveResource(request.params.uri));
  }
  return instance;
}

function registerToolHandlers(instance: Server): void {
  instance.setRequestHandler('tools/list', async () => ({
    tools: buildToolDefinitions(),
  }));

  instance.setRequestHandler('tools/call', async (request) => {
    const { name, arguments: args } = request.params;

    try {
      const groups = enabledToolGroups();
      const toolDef = buildToolDefinitions(groups).find((tool) => tool.name === name);
      if (!toolDef) {
        throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
      }
      if (args !== undefined && args !== null && (typeof args !== 'object' || Array.isArray(args))) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Arguments for tool '${name}' must be an object.`);
      }
      const allowedParams = new Set(Object.keys(toolDef.inputSchema?.properties ?? {}));
      for (const key of Object.keys((args ?? {}) as Record<string, unknown>)) {
        if (!allowedParams.has(key)) {
          throw new ProtocolError(
            ProtocolErrorCode.InvalidParams,
            `Unknown parameter '${key}' for tool '${name}'. Allowed parameters: ${[...allowedParams].join(', ') || '(none)'}.`,
          );
        }
      }

      // The JMAP token is required whenever an enabled group talks JMAP (always,
      // with FASTMAIL_TOOLS unset), exactly as before groups existed.
      if (jmapRequired(groups)) initializeClient();

      return await dispatchToolCall(name, args as Record<string, unknown> | undefined, toolContext, groups);
    } catch (error) {
      if (error instanceof PostSendCleanupError) {
        // The message was already accepted for delivery. Surface this as a
        // tool-result warning (not a generic failure, which invites a resend).
        return {
          content: [{ type: 'text', text: formatPostSendCleanupWarning(error.message) }],
          isError: true,
        };
      }
      if (error instanceof ProtocolError) {
        // Redact defensively even on the ProtocolError path — in-file
        // ProtocolErrors are static today, but this makes redaction a single
        // choke point so a future error built from dynamic content can't slip a
        // secret through.
        const safe = redactBearerTokens(error.message);
        if (safe === error.message) throw error;
        throw new ProtocolError((error as any).code ?? ProtocolErrorCode.InternalError, safe);
      }
      if (error instanceof HiddenPathError) {
        // Always the same fixed sentence, whatever the tool and whether or not
        // the path exists.
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, error.message);
      }
      const raw = error instanceof Error ? error.message : String(error);
      throw new ProtocolError(
        ProtocolErrorCode.InternalError,
        `Tool execution failed: ${redactBearerTokens(raw)}`
      );
    }
  });
}

export const server = createServer();

/**
 * Check, before serving anything, the configuration the enabled tool groups
 * need. `strict` is set when the operator named the groups (FASTMAIL_TOOLS)
 * or runs HTTP mode: a missing credential is then a startup error rather than
 * a failure on first use, and clients are initialized here so their secrets
 * are registered for redaction before any request arrives. Without `strict`
 * nothing changes: clients stay lazy, as they always were.
 */
export function preflightToolConfig(groups: ReadonlySet<ToolGroup>, strict: boolean): void {
  if (!strict) return;
  if (jmapRequired(groups)) {
    const hasToken = Boolean(findEnvValue([
      'FASTMAIL_API_TOKEN',
      'USER_CONFIG_FASTMAIL_API_TOKEN',
      'USER_CONFIG_fastmail_api_token',
      'fastmail_api_token',
    ]).value);
    if (!hasToken) {
      throw new ConfigError(
        'FASTMAIL_API_TOKEN is required: an enabled tool group uses JMAP. '
        + 'Set FASTMAIL_TOOLS to groups that do not (for example files or calendar) to run without it.',
      );
    }
    try {
      initializeClient();
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      throw new ConfigError(`JMAP configuration is invalid: ${redactBearerTokens(reason)}`);
    }
  }
  let dav: WebDAVFilesClient | null;
  try {
    dav = initializeWebDAVClient();
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new ConfigError(`WebDAV configuration is invalid: ${redactBearerTokens(reason)}`);
  }
  if (groups.has('files') && !dav) {
    throw new ConfigError(
      'FASTMAIL_WEBDAV_URL, FASTMAIL_WEBDAV_USERNAME and FASTMAIL_WEBDAV_PASSWORD are required by the files tool group.',
    );
  }
  if (groups.has('files') || groups.has('files-write')) {
    // Limits and the trash folder: a bad value stops startup.
    const files = readFilesConfig();
    if (groups.has('files-write') && dav) dav.resolveTrashDir(files.trashDir);
  }
}

function logLine(entry: Record<string, unknown>): void {
  console.error(JSON.stringify({ time: new Date().toISOString(), ...entry }));
}

/**
 * HTTP mode: Streamable HTTP on FASTMAIL_HTTP_ADDR, every /mcp request
 * verified against OIDC_ISSUER / EXPECTED_CLIENT_ID / ALLOWED_EMAILS_FILE.
 * Startup fails unless all three are set and usable.
 */
async function runHttpServer(rawAddr: string, groups: ReadonlySet<ToolGroup>): Promise<void> {
  const auth = readHttpAuthConfig();
  const address = parseHttpAddr(rawAddr);
  preflightToolConfig(groups, true);

  let allowList: FileEmailAllowList;
  try {
    allowList = new FileEmailAllowList(auth.allowedEmailsFile, 60_000, () => logLine({ event: 'allowlist_reload_failed' }));
  } catch {
    throw new ConfigError('ALLOWED_EMAILS_FILE could not be read.');
  }
  if (allowList.size === 0) {
    throw new ConfigError('ALLOWED_EMAILS_FILE lists no email addresses.');
  }

  let jwksUri: URL;
  try {
    jwksUri = await discoverJwksUri(auth.issuer);
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new ConfigError(`OIDC discovery for OIDC_ISSUER failed: ${redactBearerTokens(reason)}`);
  }
  const verifier = new OidcTokenVerifier({
    issuer: auth.issuer,
    expectedClientId: auth.expectedClientId,
    allowList,
    jwksUri,
  });

  const app = createHttpApp({
    factory: () => createServer(),
    authenticate: (request) => authenticateRequest(request, verifier),
    log: logLine,
    // Big enough for a base64 upload at FASTMAIL_MAX_UPLOAD_BYTES when the
    // write tools are on (the setting is read only then); the 1 MiB base cap otherwise.
    maxRequestBodyBytes: groups.has('files-write') ? requestBodyLimit(readFilesConfig().maxUploadBytes, true) : requestBodyLimit(0, false),
  });
  const httpServer = await startHttpServer(app, address, logLine);
  const bound = httpServer.address();
  logLine({
    event: 'listening',
    port: typeof bound === 'object' && bound ? bound.port : address.port,
    toolGroups: [...groups],
    expectedClientId: auth.expectedClientId,
  });

  const shutdown = () => {
    logLine({ event: 'shutting_down' });
    httpServer.close();
    void app.close();
    setTimeout(() => process.exit(0), 10_000).unref();
  };
  process.once('SIGTERM', shutdown);
  process.once('SIGINT', shutdown);
}

async function runServer() {
  loadLocalCredentials(process.argv.slice(2));
  const groups = enabledToolGroups();
  const httpAddr = process.env.FASTMAIL_HTTP_ADDR?.trim();
  if (httpAddr) {
    await runHttpServer(httpAddr, groups);
    return;
  }
  preflightToolConfig(groups, toolGroupsExplicit());
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error('Fastmail MCP server running on stdio');
}

if (process.argv[1] && import.meta.url === pathToFileURL(realpathSync(process.argv[1])).href) {
  runServer().catch((error) => {
    // Avoid logging raw error objects to prevent accidental PII leakage.
    // ConfigError messages name settings only, so they are safe to print.
    if (error instanceof ConfigError) {
      console.error(`Fastmail MCP server failed to start: ${redactBearerTokens(error.message)}`);
    } else {
      console.error('Fastmail MCP server failed to start');
    }
    process.exit(1);
  });
}
