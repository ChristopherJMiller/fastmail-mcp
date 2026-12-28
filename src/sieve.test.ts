import { afterEach, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { FastmailAuth } from './auth.js';
import { ConfigError } from './config.js';
import { SieveClient, assembleLocalSieve, parseSieveRuleSummary, sieveDir } from './sieve-client.js';
import { SIEVE_RFC_MAP, listSieveResources, readSieveResource } from './sieve-reference.js';
import { createServer } from './index.js';
import { ALL_TOOL_GROUPS, TOOL_GROUPS, buildToolDefinitions, enabledToolGroups } from './tools/index.js';
import { TOOL_ANNOTATIONS } from './tool-policy.js';
import { handleSieveTool } from './tools/sieve.js';

const BLOCKS = {
  id: 'singleton', sieveRequire: 'require "fileinto";', sieveForBlocked: '# blocked', sieveForRules: '# rules',
  sieveAtStart: '# start', sieveAtMiddle: '', sieveAtEnd: '# end',
};

function makeClient(cookies?: string): SieveClient {
  const client = new SieveClient(new FastmailAuth({ apiToken: 'fake-token', cookies }));
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.fastmail.com/jmap/api/', accountId: 'acct', capabilities: { core: {}, vendor: {} },
  }));
  mock.method(client, 'makeRequest', async () => ({ methodResponses: [['SieveBlocks/get', { list: [BLOCKS] }, 'g']], sessionState: '' }));
  return client;
}

function stubFetch(result: unknown, ok = true) {
  return mock.method(globalThis, 'fetch', async () => new Response(
    JSON.stringify({ methodResponses: [result], sessionState: '' }), { status: ok ? 200 : 403 },
  ));
}

describe('Sieve client', () => {
  let dir: string;
  beforeEach(() => { dir = join(mkdtempSync(join(tmpdir(), 'sieve-test-')), 'sieve'); });
  afterEach(() => { mock.restoreAll(); rmSync(join(dir, '..'), { recursive: true, force: true }); });

  it('pulls every block into private files and joins them in execution order', async () => {
    const paths = await makeClient().pullSieveToFiles(dir);
    assert.equal(paths.length, 6);
    assert.equal(statSync(dir).mode & 0o777, 0o700);
    assert.equal(statSync(join(dir, 'custom-end.sieve')).mode & 0o777, 0o600);
    assert.equal(await assembleLocalSieve(dir), 'require "fileinto";\n\n# blocked\n\n# start\n\n# rules\n\n# end');
  });

  it('does not write through a symlink', async () => {
    await makeClient().pullSieveToFiles(dir);
    const victim = join(dir, '..', 'victim');
    writeFileSync(victim, 'keep');
    rmSync(join(dir, 'rules.sieve'));
    symlinkSync(victim, join(dir, 'rules.sieve'));
    await assert.rejects(makeClient().pullSieveToFiles(dir));
    assert.equal(readFileSync(victim, 'utf8'), 'keep');
  });

  it('pushes only the named custom blocks, with the browser session', async () => {
    const client = makeClient('__Host-s=secret-cookie');
    await client.pullSieveToFiles(dir);
    writeFileSync(join(dir, 'custom-end.sieve'), '# edited');
    const fetched = stubFetch(['SieveBlocks/set', { updated: { singleton: null } }, 's']);
    await client.pushSieveFromFiles(dir, ['custom-end']);
    const init = (fetched.mock.calls[0].arguments as any[])[1];
    assert.equal(init.headers['X-TrustedClient'], 'Yes');
    assert.equal(init.headers.Authorization, 'Bearer fake-token');
    assert.equal(init.redirect, 'error');
    assert.deepEqual(JSON.parse(init.body).methodCalls[0][1].update, { singleton: { sieveAtEnd: '# edited' } });
  });

  it('refuses read-only blocks, a missing session, and unconfirmed writes', async () => {
    const fetched = stubFetch(['SieveBlocks/set', {}, 's']);
    const client = makeClient('__Host-s=secret-cookie');
    await assert.rejects(client.pushSieveFromFiles(dir, ['rules']), /read-only/);
    await assert.rejects(client.updateSieveBlocks({ sieveForRules: 'x' }), /read-only/);
    await assert.rejects(makeClient().updateSieveBlocks({ sieveAtEnd: 'x' }), /--firefox-token/);
    await assert.rejects(makeClient().testSieveScript('keep;', 'x'), /--firefox-token/);
    assert.equal(fetched.mock.callCount(), 0);
    await assert.rejects(client.updateSieveBlocks({ sieveAtEnd: 'x' }), /did not confirm/);
  });

  it('reports a rejected update', async () => {
    stubFetch(['SieveBlocks/set', { notUpdated: { singleton: { type: 'invalidProperties', description: 'bad script' } } }, 's']);
    await assert.rejects(makeClient('__Host-s=secret-cookie').updateSieveBlocks({ sieveAtEnd: 'x' }), /invalidProperties - bad script/);
  });
});

describe('Sieve helpers', () => {
  it('summarises generated rules', () => {
    const script = '# preamble\n# Rule News\n# Search: "from:news"\nset "read" "Y";\nset "L1_Lists_Daily" "Y";\nredirect :copy "me@example.com";\n# Search: "x"\nset "stop" "Y";';
    const rules = parseSieveRuleSummary(script);
    assert.ok(rules.some((rule) => rule.name === 'News'));
    assert.ok(rules.some((rule) => rule.actions.includes('label: Lists/Daily') && rule.actions.includes('mark read')));
    assert.deepEqual(parseSieveRuleSummary(''), []);
  });

  it('takes an absolute directory only', () => {
    assert.equal(sieveDir({ FASTMAIL_SIEVE_DIR: '/x/y' }), '/x/y');
    assert.equal(sieveDir({ XDG_CACHE_HOME: '/cache' }), '/cache/fastmail-mcp/sieve');
    assert.throws(() => sieveDir({ FASTMAIL_SIEVE_DIR: 'relative' }), /absolute/);
  });

  it('serves only the listed RFCs', async () => {
    assert.equal(listSieveResources().length, Object.keys(SIEVE_RFC_MAP).length);
    for (const uri of ['sieve-rfc://nope', 'sieve-rfc://constructor', 'file:///etc/passwd']) {
      await assert.rejects(readSieveResource(uri), /Unknown resource/);
    }
  });
});

describe('sieve tool group', () => {
  const saved = { ...process.env };
  afterEach(() => {
    for (const key of ['FASTMAIL_TOOLS', 'FASTMAIL_REQUIRE_CONFIRM']) {
      if (saved[key] === undefined) delete process.env[key]; else process.env[key] = saved[key];
    }
  });

  it('is opt-in and refused in HTTP mode', () => {
    assert.ok(ALL_TOOL_GROUPS.includes('sieve'));
    assert.ok(!TOOL_GROUPS.includes('sieve'));
    assert.deepEqual([...enabledToolGroups({ FASTMAIL_TOOLS: 'sieve' })], ['sieve']);
    assert.throws(() => enabledToolGroups({ FASTMAIL_TOOLS: 'files,sieve', FASTMAIL_HTTP_ADDR: ':8080' }), ConfigError);
  });

  it('annotates every tool and gates writes on confirmation', async () => {
    const tools = buildToolDefinitions(new Set(['sieve'] as const));
    assert.equal(tools.length, 6);
    for (const tool of tools) assert.ok(TOOL_ANNOTATIONS[tool.name], tool.name);
    process.env.FASTMAIL_REQUIRE_CONFIRM = 'true';
    const ctx = { getSieveClient: () => assert.fail('must not reach the client') } as any;
    await assert.rejects(handleSieveTool('push_sieve_filters', { blocks: ['custom-end'] }, ctx), /Confirmation required/);
    await assert.rejects(handleSieveTool('update_sieve_block', { block: 'sieveAtEnd', content: '' }, ctx), /Confirmation required/);
  });

  it('offers resources only when enabled', () => {
    const has = () => (createServer() as any)._requestHandlers.has('resources/read');
    delete process.env.FASTMAIL_TOOLS;
    assert.equal(has(), false);
    process.env.FASTMAIL_TOOLS = 'files, sieve';
    assert.equal(has(), true);
  });
});
