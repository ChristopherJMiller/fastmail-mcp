import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { Server as NodeHttpServer } from 'node:http';
import type { AddressInfo } from 'node:net';
import { spawn } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client, StreamableHTTPClientTransport } from '@modelcontextprotocol/client';
import { FakeIssuer, makeKey, mint, type SigningKey } from './oidc-fixture.test.js';
import { OidcTokenVerifier, authenticateRequest, discoverJwksUri, parseAllowList } from './http-auth.js';
import { createHttpApp, startHttpServer, type HttpApp } from './http-server.js';
import { createServer } from './index.js';
import { HIDDEN_PATH_MESSAGE } from './webdav-paths.js';

const CLIENT = 'files-client';
const ALLOWED = 'owner@example.com';

// The MCP servers this suite builds read their tool configuration from env.
const ENV: Record<string, string> = {
  FASTMAIL_TOOLS: 'files',
  FASTMAIL_WEBDAV_URL: 'https://files.example.com/',
  FASTMAIL_WEBDAV_USERNAME: 'user@example.com',
  FASTMAIL_WEBDAV_PASSWORD: 'pw-example',
  FASTMAIL_WEBDAV_HIDDEN_PATHS: 'ObsidianVault',
};

async function parseRpc(response: Response): Promise<any> {
  const text = await response.text();
  if ((response.headers.get('content-type') ?? '').includes('text/event-stream')) {
    const data = text.split('\n').filter((line) => line.startsWith('data:')).map((line) => line.slice(5).trim()).filter(Boolean);
    return JSON.parse(data[data.length - 1]);
  }
  return JSON.parse(text);
}

describe('HTTP mode', () => {
  const idp = new FakeIssuer();
  let key: SigningKey;
  let app: HttpApp;
  let http: NodeHttpServer;
  let base: string;
  const logs: Record<string, unknown>[] = [];
  const saved = new Map<string, string | undefined>();

  const token = (claims: Record<string, unknown> = {}) =>
    mint(key, { aud: CLIENT, email: ALLOWED, email_verified: true, ...claims }, { issuer: idp.issuer, expiresIn: '5m' });

  before(async () => {
    for (const [k, v] of Object.entries(ENV)) {
      saved.set(k, process.env[k]);
      process.env[k] = v;
    }
    await idp.start();
    key = await makeKey('k1');
    idp.jwks = [key.jwk];
    const verifier = new OidcTokenVerifier({
      issuer: idp.issuer,
      expectedClientId: CLIENT,
      allowList: { permits: (email) => parseAllowList(ALLOWED).has(email.toLowerCase()) },
      jwksUri: await discoverJwksUri(idp.issuer),
    });
    app = createHttpApp({
      factory: () => createServer(),
      authenticate: (request) => authenticateRequest(request, verifier),
      log: (entry) => logs.push(entry),
    });
    http = await startHttpServer(app, { host: '127.0.0.1', port: 0 });
    base = `http://127.0.0.1:${(http.address() as AddressInfo).port}`;
  });

  after(async () => {
    http.closeAllConnections();
    await new Promise<void>((resolve) => http.close(() => resolve()));
    await app.close();
    await idp.stop();
    for (const [k, v] of saved) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  });

  it('answers /healthz without authentication', async () => {
    const response = await fetch(`${base}/healthz`);
    assert.equal(response.status, 200);
    assert.equal(await response.text(), 'ok');
  });

  it('sends standard reason phrases', async () => {
    const { request } = await import('node:http');
    const line = await new Promise<string>((resolve, reject) => {
      const req = request(`${base}/mcp`, { method: 'POST' }, (res) => {
        res.resume();
        resolve(`${res.statusCode} ${res.statusMessage}`);
      });
      req.on('error', reject);
      req.end('{}');
    });
    assert.equal(line, '401 Unauthorized');
  });

  it('404s anything but /mcp and /healthz', async () => {
    assert.equal((await fetch(`${base}/`)).status, 404);
    assert.equal((await fetch(`${base}/mcpx`)).status, 404);
    assert.equal((await fetch(`${base}/mcp/../healthz`)).status, 200); // normalised by URL parsing, still just healthz
  });

  it('401s /mcp without a token, with a Bearer challenge', async () => {
    const response = await fetch(`${base}/mcp`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{}' });
    assert.equal(response.status, 401);
    assert.equal(response.headers.get('www-authenticate'), 'Bearer realm="fastmail-mcp"');
    assert.equal((await fetch(`${base}/mcp`)).status, 401);
  });

  it('401s a token minted for another client, and says nothing about why', async () => {
    const response = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', authorization: `Bearer ${await token({ aud: 'other-client' })}` },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
    });
    assert.equal(response.status, 401);
    assert.match(response.headers.get('www-authenticate') ?? '', /^Bearer realm="fastmail-mcp", error="invalid_token"$/);
    assert.doesNotMatch(await response.text(), /client/);
    assert.ok(logs.some((l) => l.event === 'auth_denied' && /another client/.test(String(l.reason))));
  });

  it('401s an email that is not on the list', async () => {
    const response = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', authorization: `Bearer ${await token({ email: 'stranger@example.com' })}` },
      body: '{}',
    });
    assert.equal(response.status, 401);
  });

  it('serves the MCP SDK client with a valid token', async () => {
    const transport = new StreamableHTTPClientTransport(new URL(`${base}/mcp`), {
      requestInit: { headers: { authorization: `Bearer ${await token()}` } },
    });
    const client = new Client({ name: 'test', version: '1.0.0' });
    await client.connect(transport);
    try {
      const { tools } = await client.listTools();
      assert.deepEqual(tools.map((t) => t.name), ['list_files', 'stat_file', 'read_file', 'find_files']);
      await assert.rejects(() => client.callTool({ name: 'list_files', arguments: { path: 'obsidianvault' } }), (e: any) =>
        String(e.message).includes(HIDDEN_PATH_MESSAGE));
    } finally {
      await client.close();
    }
  });

  it('serves a 2025-era stateless client (initialize, then plain POSTs with no session)', async () => {
    const headers = {
      'content-type': 'application/json',
      accept: 'application/json, text/event-stream',
      authorization: `Bearer ${await token()}`,
    };
    const init = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        jsonrpc: '2.0', id: 1, method: 'initialize',
        params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'legacy', version: '1' } },
      }),
    });
    assert.equal(init.status, 200);
    assert.equal(init.headers.get('mcp-session-id'), null, 'stateless: no session id');
    const initResult = await parseRpc(init);
    assert.equal(initResult.result.serverInfo.name, 'fastmail-mcp');

    const notified = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers: { ...headers, 'mcp-protocol-version': '2025-06-18' },
      body: JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }),
    });
    assert.equal(notified.status, 202);

    const list = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers: { ...headers, 'mcp-protocol-version': '2025-06-18' },
      body: JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/list' }),
    });
    assert.equal(list.status, 200);
    const listResult = await parseRpc(list);
    assert.equal(listResult.result.tools.length, 4);

    // Stateless: no standalone SSE stream and no session to delete.
    const get = await fetch(`${base}/mcp`, { headers: { authorization: headers.authorization, accept: 'text/event-stream' } });
    assert.equal(get.status, 405);
  });

  it('refuses an oversized body with 413', async () => {
    const response = await fetch(`${base}/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream', authorization: `Bearer ${await token()}` },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list', params: { pad: 'x'.repeat(2 * 1024 * 1024) } }),
    });
    assert.equal(response.status, 413);
  });
});

describe('HTTP mode startup (the real entry point)', () => {
  const entry = join(process.cwd(), 'src', 'index.ts');

  function run(env: Record<string, string>, until?: (stderr: string) => boolean) {
    return new Promise<{ code: number | null; stderr: string }>((resolve) => {
      const child = spawn(process.execPath, ['--import', 'tsx', entry], {
        env: { PATH: process.env.PATH ?? '', HOME: process.env.HOME ?? '', ...env },
        stdio: ['ignore', 'ignore', 'pipe'],
      });
      let stderr = '';
      child.stderr.on('data', (chunk) => {
        stderr += String(chunk);
        if (until?.(stderr)) child.kill('SIGTERM');
      });
      const timer = setTimeout(() => child.kill('SIGKILL'), 20_000);
      child.on('exit', (code) => {
        clearTimeout(timer);
        resolve({ code, stderr });
      });
    });
  }

  it('refuses to start without OIDC_ISSUER', async () => {
    const { code, stderr } = await run({ FASTMAIL_HTTP_ADDR: '127.0.0.1:0', FASTMAIL_TOOLS: 'files' });
    assert.equal(code, 1);
    assert.match(stderr, /OIDC_ISSUER is required/);
  });

  it('refuses to start without EXPECTED_CLIENT_ID or ALLOWED_EMAILS_FILE', async () => {
    const base = { FASTMAIL_HTTP_ADDR: '127.0.0.1:0', FASTMAIL_TOOLS: 'files', OIDC_ISSUER: 'https://issuer.example.com' };
    const noClient = await run(base);
    assert.equal(noClient.code, 1);
    assert.match(noClient.stderr, /EXPECTED_CLIENT_ID is required/);
    const noList = await run({ ...base, EXPECTED_CLIENT_ID: CLIENT });
    assert.equal(noList.code, 1);
    assert.match(noList.stderr, /ALLOWED_EMAILS_FILE is required/);
  });

  it('starts with everything set and stops on SIGTERM', async () => {
    const idp = new FakeIssuer();
    await idp.start();
    const dir = mkdtempSync(join(tmpdir(), 'fm-http-'));
    try {
      const key = await makeKey('k1');
      idp.jwks = [key.jwk];
      writeFileSync(join(dir, 'emails'), `${ALLOWED}\n`);
      const { stderr } = await run({
        FASTMAIL_HTTP_ADDR: '127.0.0.1:0',
        FASTMAIL_TOOLS: 'files',
        OIDC_ISSUER: idp.issuer,
        EXPECTED_CLIENT_ID: CLIENT,
        ALLOWED_EMAILS_FILE: join(dir, 'emails'),
        ...ENV,
      }, (out) => out.includes('"event":"listening"'));
      const listening = stderr.split('\n').filter(Boolean).map((line) => JSON.parse(line)).find((l) => l.event === 'listening');
      assert.ok(listening, stderr);
      assert.deepEqual(listening.toolGroups, ['files']);
      assert.doesNotMatch(stderr, /pw-example/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
      await idp.stop();
    }
  });
});
