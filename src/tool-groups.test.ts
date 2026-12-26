import { afterEach, beforeEach, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';
import { ConfigError, parseHttpAddr, readHttpAuthConfig } from './config.js';
import {
  TOOL_GROUPS,
  buildToolDefinitions,
  enabledToolGroups,
  jmapRequired,
  toolGroupOf,
  toolGroupsExplicit,
} from './tools/index.js';
import { preflightToolConfig, server } from './index.js';

const ENV_KEYS = [
  'FASTMAIL_TOOLS',
  'FASTMAIL_API_TOKEN',
  'FASTMAIL_CALDAV_USERNAME',
  'FASTMAIL_CALDAV_PASSWORD',
  'FASTMAIL_ENABLE_TEST_TOOLS',
];

function snapshotEnv() {
  const saved = new Map(ENV_KEYS.map((key) => [key, process.env[key]]));
  return () => {
    for (const [key, value] of saved) {
      if (value === undefined) delete process.env[key];
      else process.env[key] = value;
    }
  };
}

describe('enabledToolGroups (FASTMAIL_TOOLS)', () => {
  it('enables every group when unset or blank', () => {
    assert.deepEqual([...enabledToolGroups({})], TOOL_GROUPS);
    assert.deepEqual([...enabledToolGroups({ FASTMAIL_TOOLS: '   ' })], TOOL_GROUPS);
    assert.equal(toolGroupsExplicit({}), false);
    assert.equal(toolGroupsExplicit({ FASTMAIL_TOOLS: ' ' }), false);
  });

  it('parses a comma-separated list, trimming and lower-casing names', () => {
    assert.deepEqual([...enabledToolGroups({ FASTMAIL_TOOLS: 'calendar' })], ['calendar']);
    assert.deepEqual([...enabledToolGroups({ FASTMAIL_TOOLS: ' Calendar , system,' })], ['calendar', 'system']);
    assert.equal(toolGroupsExplicit({ FASTMAIL_TOOLS: 'calendar' }), true);
  });

  it('stops on an unknown group name', () => {
    assert.throws(() => enabledToolGroups({ FASTMAIL_TOOLS: 'calendar,mail' }), (e: any) =>
      e instanceof ConfigError && /unknown tool group "mail"/.test(e.message) && /Known groups:/.test(e.message));
  });

  it('stops when the list names nothing', () => {
    assert.throws(() => enabledToolGroups({ FASTMAIL_TOOLS: ' , ,' }), ConfigError);
  });
});

describe('tool groups', () => {
  it('assigns every tool to exactly one group', () => {
    for (const tool of buildToolDefinitions(new Set(TOOL_GROUPS))) {
      assert.ok(toolGroupOf(tool.name), `${tool.name} has no group`);
    }
    assert.equal(toolGroupOf('no_such_tool'), undefined);
  });

  it('lists only the enabled groups', () => {
    const calendarOnly = buildToolDefinitions(new Set(['calendar'] as const));
    assert.ok(calendarOnly.length > 0);
    for (const tool of calendarOnly) assert.equal(toolGroupOf(tool.name), 'calendar');
    assert.ok(!calendarOnly.some((tool) => tool.name === 'list_emails'));
  });

  it('requires JMAP exactly when an enabled group uses it', () => {
    assert.equal(jmapRequired(new Set(TOOL_GROUPS)), true);
    assert.equal(jmapRequired(new Set(['calendar'] as const)), false);
    for (const group of ['email-read', 'email-write', 'contacts', 'system'] as const) {
      assert.equal(jmapRequired(new Set([group])), true, group);
    }
  });
});

describe('tools/list and tools/call honour FASTMAIL_TOOLS', () => {
  let restore: () => void;
  beforeEach(() => { restore = snapshotEnv(); });
  afterEach(() => restore());

  const context = { mcpReq: { requestState: () => undefined } } as any;
  const list = async () => ((await (server as any)._requestHandlers.get('tools/list')({ method: 'tools/list' }, {})).tools as any[]);
  const call = (name: string, args: Record<string, unknown> = {}) =>
    (server as any)._requestHandlers.get('tools/call')({ method: 'tools/call', params: { name, arguments: args } }, context);

  it('hides and refuses tools from disabled groups', async () => {
    process.env.FASTMAIL_TOOLS = 'calendar';
    process.env.FASTMAIL_API_TOKEN = 'dummy-token-value';
    const names = (await list()).map((tool) => tool.name);
    assert.ok(names.includes('list_calendars'));
    assert.ok(!names.includes('list_emails'));
    assert.ok(!names.includes('check_function_availability'));
    await assert.rejects(() => call('list_emails'), (e: any) =>
      e.code === ProtocolErrorCode.MethodNotFound && /Unknown tool: list_emails/.test(e.message));
  });

  it('runs a non-JMAP group without FASTMAIL_API_TOKEN', async () => {
    process.env.FASTMAIL_TOOLS = 'calendar';
    delete process.env.FASTMAIL_API_TOKEN;
    delete process.env.FASTMAIL_CALDAV_USERNAME;
    delete process.env.FASTMAIL_CALDAV_PASSWORD;
    // The call gets past the token check to the calendar handler's own
    // configuration error.
    await assert.rejects(() => call('list_calendars'), (e: any) =>
      e.code === ProtocolErrorCode.InvalidRequest && /CalDAV/i.test(e.message) && !/FASTMAIL_API_TOKEN/.test(e.message));
  });

  it('still requires the token for every call when FASTMAIL_TOOLS is unset', async () => {
    delete process.env.FASTMAIL_TOOLS;
    delete process.env.FASTMAIL_API_TOKEN;
    await assert.rejects(() => call('list_calendars'), (e: any) => /FASTMAIL_API_TOKEN environment variable is required/.test(e.message));
  });
});

describe('preflightToolConfig', () => {
  let restore: () => void;
  beforeEach(() => { restore = snapshotEnv(); });
  afterEach(() => restore());

  it('is a no-op unless strict (today\'s lazy behaviour)', () => {
    delete process.env.FASTMAIL_API_TOKEN;
    assert.doesNotThrow(() => preflightToolConfig(new Set(TOOL_GROUPS), false));
  });

  it('demands the JMAP token when strict and a JMAP group is enabled', () => {
    delete process.env.FASTMAIL_API_TOKEN;
    assert.throws(() => preflightToolConfig(new Set(['system'] as const), true), (e: any) =>
      e instanceof ConfigError && /FASTMAIL_API_TOKEN is required/.test(e.message));
    assert.doesNotThrow(() => preflightToolConfig(new Set(['calendar'] as const), true));
  });
});

describe('parseHttpAddr', () => {
  it('accepts the usual listen shapes', () => {
    assert.deepEqual(parseHttpAddr(':8080'), { host: undefined, port: 8080 });
    assert.deepEqual(parseHttpAddr('8080'), { host: undefined, port: 8080 });
    assert.deepEqual(parseHttpAddr('127.0.0.1:9000'), { host: '127.0.0.1', port: 9000 });
    assert.deepEqual(parseHttpAddr('[::1]:9000'), { host: '::1', port: 9000 });
    assert.deepEqual(parseHttpAddr(' :0 '), { host: undefined, port: 0 });
  });

  for (const bad of ['', 'localhost', ':http', ':65536', '::1:80', 'host:-1']) {
    it(`rejects ${JSON.stringify(bad)}`, () => {
      assert.throws(() => parseHttpAddr(bad), ConfigError);
    });
  }
});

describe('readHttpAuthConfig', () => {
  const full = {
    OIDC_ISSUER: 'https://issuer.example.com',
    EXPECTED_CLIENT_ID: 'files-client',
    ALLOWED_EMAILS_FILE: '/etc/allowed/emails',
  };

  it('returns the three settings', () => {
    assert.deepEqual(readHttpAuthConfig(full), {
      issuer: 'https://issuer.example.com',
      expectedClientId: 'files-client',
      allowedEmailsFile: '/etc/allowed/emails',
    });
  });

  it('names OIDC_ISSUER first when everything is missing', () => {
    assert.throws(() => readHttpAuthConfig({}), /OIDC_ISSUER is required/);
  });

  it('requires each of the three settings', () => {
    for (const key of Object.keys(full)) {
      const env: Record<string, string> = { ...full };
      delete env[key];
      assert.throws(() => readHttpAuthConfig(env), new RegExp(`${key} is required`), key);
      assert.throws(() => readHttpAuthConfig({ ...env, [key]: '   ' }), new RegExp(`${key} is required`), `${key} blank`);
    }
  });

  it('refuses a cleartext issuer except on loopback', () => {
    assert.throws(() => readHttpAuthConfig({ ...full, OIDC_ISSUER: 'http://issuer.example.com' }), /HTTPS/);
    assert.doesNotThrow(() => readHttpAuthConfig({ ...full, OIDC_ISSUER: 'http://127.0.0.1:5556/dex' }));
    assert.throws(() => readHttpAuthConfig({ ...full, OIDC_ISSUER: 'not a url' }), /absolute URL/);
    assert.throws(() => readHttpAuthConfig({ ...full, OIDC_ISSUER: 'https://issuer.example.com/?x=1' }), /query/);
  });
});
