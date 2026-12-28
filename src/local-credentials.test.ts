import { afterEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { FastmailAuth } from './auth.js';
import { ConfigError } from './config.js';
import { extractFirefoxSession, loadLocalCredentials, parseFirefoxToken } from './local-credentials.js';

const H1 = 'a1'.repeat(16);
const H2 = 'b2'.repeat(16);
const KEYS = 'sessions\nowm:be99400b:broadcast';

describe('parseFirefoxToken', () => {
  it('rebuilds the token around binary back-references, without overshooting', () => {
    const blob = Buffer.concat([Buffer.from('xx fma1-'), Buffer.from([0x00, 0xfe, 0x12]), Buffer.from(`-${H1}-0-${H2}abc`)]);
    assert.equal(parseFirefoxToken(blob, KEYS), `fma1-be99400b-${H1}-0-${H2}`);
  });

  it('returns null rather than a partial token', () => {
    assert.equal(parseFirefoxToken(Buffer.from(`fma1--${H1}-0-${H2}`), 'sessions'), null);
    assert.equal(parseFirefoxToken(Buffer.from('fma1--abc'), KEYS), null);
    assert.equal(parseFirefoxToken(Buffer.alloc(0), KEYS), null);
  });

  it('finds no session without a Firefox profile', () => {
    assert.equal(extractFirefoxSession('/nonexistent/firefox'), null);
  });
});

describe('loadLocalCredentials', () => {
  afterEach(() => mock.restoreAll());

  it('reads a token file and rejects a bad one without naming its content', () => {
    const dir = mkdtempSync(join(tmpdir(), 'token-test-'));
    try {
      const path = join(dir, 'token');
      writeFileSync(path, '  file-token\n');
      const env: NodeJS.ProcessEnv = {};
      loadLocalCredentials(['--token-file', path], env);
      assert.equal(env.FASTMAIL_API_TOKEN, 'file-token');
      writeFileSync(path, '\n');
      assert.throws(() => loadLocalCredentials(['--token-file', path], {}), ConfigError);
      assert.throws(() => loadLocalCredentials(['--token-file'], {}), ConfigError);
      assert.throws(() => loadLocalCredentials(['--token-file', join(dir, 'none')], {}), ConfigError);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('uses the Firefox session, falls back, and is refused in HTTP mode', () => {
    const log = mock.method(console, 'error', () => {});
    const env: NodeJS.ProcessEnv = { FASTMAIL_API_TOKEN: 'old', FASTMAIL_COOKIES: 'stale=1' };
    loadLocalCredentials(['--firefox-token'], env, () => ({ token: 'session-token', cookies: '' }));
    assert.equal(env.FASTMAIL_API_TOKEN, 'session-token');
    assert.equal(env.FASTMAIL_COOKIES, undefined);
    loadLocalCredentials(['--firefox-token'], env, () => null);
    assert.equal(env.FASTMAIL_API_TOKEN, 'session-token');
    assert.throws(
      () => loadLocalCredentials(['--firefox-token'], { FASTMAIL_HTTP_ADDR: ':8080' }, () => assert.fail('must not read Firefox')),
      ConfigError,
    );
    assert.ok(!JSON.stringify(log.mock.calls.map((call) => call.arguments)).includes('session-token'));
  });

  it('keeps cookies away from self-hosted servers', () => {
    const config = { apiToken: 't', cookies: '__Host-s=1' };
    assert.equal(new FastmailAuth(config).getAuthHeaders().Cookie, '__Host-s=1');
    const unsafe = new FastmailAuth({ ...config, baseUrl: 'https://jmap.example.com', allowUnsafeBaseUrl: true });
    assert.equal(unsafe.getAuthHeaders().Cookie, undefined);
    assert.equal(unsafe.getCookieHeaders(), null);
  });
});
