import { after, before, beforeEach, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { SignJWT, UnsecuredJWT, type JWTPayload } from 'jose';
import { FakeIssuer, makeKey, mint, type SigningKey } from './oidc-fixture.test.js';
import {
  FileEmailAllowList,
  OidcTokenVerifier,
  TokenRejected,
  authenticateRequest,
  bearerToken,
  discoverJwksUri,
  parseAllowList,
} from './http-auth.js';

const CLIENT = 'files-client';
const ALLOWED = 'owner@example.com';

describe('OidcTokenVerifier', () => {
  const idp = new FakeIssuer();
  let key: SigningKey;
  let verifier: OidcTokenVerifier;
  const allowList = { permits: (email: string) => parseAllowList(`${ALLOWED}\n`).has(email.trim().toLowerCase()) };
  const good = () => ({ aud: CLIENT, email: ALLOWED, email_verified: true, sub: 'user-1' });

  before(async () => {
    await idp.start();
    key = await makeKey('k1');
  });
  after(() => idp.stop());
  beforeEach(async () => {
    idp.jwks = [key.jwk];
    idp.jwksFetches = 0;
    idp.discovery = null;
    verifier = new OidcTokenVerifier({
      issuer: idp.issuer,
      expectedClientId: CLIENT,
      allowList,
      jwksUri: await discoverJwksUri(idp.issuer),
      jwksCooldownMs: 0,
    });
  });

  const rejects = async (token: string, reason: RegExp) => {
    await assert.rejects(() => verifier.verifyAccessToken(token), (e: any) => e instanceof TokenRejected && reason.test(e.reason));
  };

  it('accepts a good token and reports who it is for', async () => {
    const info = await verifier.verifyAccessToken(await mint(key, good(), { issuer: idp.issuer, expiresIn: '5m' }));
    assert.equal(info.clientId, CLIENT);
    assert.equal((info.extra as any).email, ALLOWED);
    assert.equal(typeof info.expiresAt, 'number');
  });

  it('accepts an allowed email in another case', async () => {
    await verifier.verifyAccessToken(await mint(key, { ...good(), email: 'Owner@EXAMPLE.com' }, { issuer: idp.issuer, expiresIn: '5m' }));
  });

  it('accepts a token without email_verified (the provider did not say)', async () => {
    const claims: JWTPayload = good();
    delete claims.email_verified;
    await verifier.verifyAccessToken(await mint(key, claims, { issuer: idp.issuer, expiresIn: '5m' }));
  });

  it('rejects a token for another client', async () => {
    await rejects(await mint(key, { ...good(), aud: 'other-client' }, { issuer: idp.issuer, expiresIn: '5m' }), /another client/);
  });

  it('rejects a multi-audience token without azp', async () => {
    await rejects(await mint(key, { ...good(), aud: [CLIENT, 'other-client'] }, { issuer: idp.issuer, expiresIn: '5m' }), /no azp/);
  });

  it('accepts a multi-audience token whose azp is this client', async () => {
    await verifier.verifyAccessToken(await mint(key, { ...good(), aud: ['other-client', CLIENT], azp: CLIENT }, { issuer: idp.issuer, expiresIn: '5m' }));
  });

  it('rejects a multi-audience token whose azp is another client', async () => {
    await rejects(await mint(key, { ...good(), aud: [CLIENT, 'other-client'], azp: 'other-client' }, { issuer: idp.issuer, expiresIn: '5m' }), /another client/);
  });

  it('rejects a token whose azp is this client but whose aud does not include it', async () => {
    await rejects(await mint(key, { ...good(), aud: ['a-client', 'b-client'], azp: CLIENT }, { issuer: idp.issuer, expiresIn: '5m' }), /another client/);
  });

  it('rejects a token with no aud', async () => {
    const claims: JWTPayload = good();
    delete claims.aud;
    await rejects(await mint(key, claims, { issuer: idp.issuer, expiresIn: '5m' }), /no usable aud/);
  });

  it('rejects an expired token', async () => {
    await rejects(await mint(key, good(), { issuer: idp.issuer, expiresIn: Math.floor(Date.now() / 1000) - 120 }), /verification failed \(ERR_JWT_EXPIRED\)/);
  });

  it('rejects a token without exp', async () => {
    await rejects(await mint(key, good(), { issuer: idp.issuer }), /verification failed/);
  });

  it('rejects a token that is not yet valid', async () => {
    await rejects(await mint(key, { ...good(), nbf: Math.floor(Date.now() / 1000) + 600 }, { issuer: idp.issuer, expiresIn: '1h' }), /verification failed/);
  });

  it('rejects a token from another issuer', async () => {
    await rejects(await mint(key, good(), { issuer: 'https://issuer.example.com', expiresIn: '5m' }), /verification failed \(ERR_JWT_CLAIM_VALIDATION_FAILED\)/);
  });

  it('rejects a token signed by a key the issuer does not publish, after refetching the JWKS', async () => {
    await verifier.verifyAccessToken(await mint(key, good(), { issuer: idp.issuer, expiresIn: '5m' }));
    const before = idp.jwksFetches;
    const stranger = await makeKey('unknown-kid');
    await rejects(await mint(stranger, good(), { issuer: idp.issuer, expiresIn: '5m' }), /verification failed/);
    assert.ok(idp.jwksFetches > before, 'an unknown kid should trigger a JWKS refetch');
  });

  it('rejects a forged token that reuses a known kid', async () => {
    const forger = await makeKey('k1');
    await rejects(await mint(forger, good(), { issuer: idp.issuer, expiresIn: '5m' }), /verification failed/);
  });

  it('picks up a rotated key on first sight of its kid', async () => {
    await verifier.verifyAccessToken(await mint(key, good(), { issuer: idp.issuer, expiresIn: '5m' }));
    const rotated = await makeKey('k2', 'ES256');
    idp.jwks = [key.jwk, rotated.jwk];
    const info = await verifier.verifyAccessToken(await mint(rotated, good(), { issuer: idp.issuer, expiresIn: '5m' }));
    assert.equal(info.clientId, CLIENT);
  });

  it('does not refetch on every unknown kid inside the cooldown', async () => {
    const cooled = new OidcTokenVerifier({ issuer: idp.issuer, expectedClientId: CLIENT, allowList, jwksUri: new URL(`${idp.issuer}/keys`), jwksCooldownMs: 60_000 });
    await cooled.verifyAccessToken(await mint(key, good(), { issuer: idp.issuer, expiresIn: '5m' }));
    const fetches = idp.jwksFetches;
    const stranger = await makeKey('unknown-kid');
    const token = await mint(stranger, good(), { issuer: idp.issuer, expiresIn: '5m' });
    for (let i = 0; i < 3; i++) {
      await assert.rejects(() => cooled.verifyAccessToken(token), TokenRejected);
    }
    assert.equal(idp.jwksFetches, fetches);
  });

  it('rejects an email that is not on the list', async () => {
    await rejects(await mint(key, { ...good(), email: 'someone-else@example.com' }, { issuer: idp.issuer, expiresIn: '5m' }), /not on the allowlist/);
  });

  it('rejects email_verified=false, and a non-boolean email_verified', async () => {
    await rejects(await mint(key, { ...good(), email_verified: false }, { issuer: idp.issuer, expiresIn: '5m' }), /not verified/);
    await rejects(await mint(key, { ...good(), email_verified: 'false' }, { issuer: idp.issuer, expiresIn: '5m' }), /not verified/);
  });

  it('rejects a token without an email', async () => {
    const claims: JWTPayload = good();
    delete claims.email;
    await rejects(await mint(key, claims, { issuer: idp.issuer, expiresIn: '5m' }), /no email/);
  });

  it('rejects an HMAC-signed token and an unsigned one', async () => {
    const hmac = await new SignJWT(good())
      .setProtectedHeader({ alg: 'HS256', kid: 'k1' })
      .setIssuer(idp.issuer)
      .setExpirationTime('5m')
      .sign(new TextEncoder().encode('a-shared-secret-of-sufficient-length'));
    await rejects(hmac, /verification failed/);
    const unsigned = new UnsecuredJWT(good()).setIssuer(idp.issuer).setExpirationTime('5m').encode();
    await rejects(unsigned, /verification failed/);
  });

  it('rejects a token whose payload was edited after signing', async () => {
    const token = await mint(key, { ...good(), email: 'someone-else@example.com' }, { issuer: idp.issuer, expiresIn: '5m' });
    const [header, , signature] = token.split('.');
    const payload = Buffer.from(JSON.stringify({ ...good(), iss: idp.issuer, exp: Math.floor(Date.now() / 1000) + 300 })).toString('base64url');
    await rejects(`${header}.${payload}.${signature}`, /verification failed/);
  });

  it('rejects garbage', async () => {
    await rejects('not-a-jwt', /verification failed/);
  });
});

describe('discoverJwksUri', () => {
  const idp = new FakeIssuer();
  before(() => idp.start());
  after(() => idp.stop());

  it('returns the jwks_uri for a matching issuer', async () => {
    idp.discovery = null;
    assert.equal((await discoverJwksUri(idp.issuer)).href, `${idp.issuer}/keys`);
  });

  it('refuses a document naming another issuer', async () => {
    idp.discovery = { issuer: 'https://issuer.example.com', jwks_uri: `${idp.issuer}/keys` };
    await assert.rejects(() => discoverJwksUri(idp.issuer), /different issuer/);
  });

  it('refuses a cleartext jwks_uri off loopback', async () => {
    idp.discovery = { issuer: idp.issuer, jwks_uri: 'http://keys.example.com/keys' };
    await assert.rejects(() => discoverJwksUri(idp.issuer), /HTTPS/);
  });

  it('refuses a document without jwks_uri, and a failed fetch', async () => {
    idp.discovery = { issuer: idp.issuer };
    await assert.rejects(() => discoverJwksUri(idp.issuer), /no jwks_uri/);
    await assert.rejects(() => discoverJwksUri(`${idp.issuer}/nope`), /HTTP 404/);
  });
});

describe('allowlist', () => {
  it('parses one entry per line with comments, blanks, CRLF and case', () => {
    const list = parseAllowList('# owners\n  Owner@Example.COM \r\nother@example.com # note\n\n   \n#x@example.com\n');
    assert.deepEqual([...list].sort(), ['other@example.com', 'owner@example.com']);
  });

  it('reloads the file and fails closed when it disappears', () => {
    const dir = mkdtempSync(join(tmpdir(), 'fm-allow-'));
    const file = join(dir, 'emails');
    try {
      writeFileSync(file, 'owner@example.com\n');
      const list = new FileEmailAllowList(file, 0);
      assert.equal(list.permits('OWNER@example.com'), true);
      writeFileSync(file, 'other@example.com\n');
      assert.equal(list.permits('owner@example.com'), false);
      assert.equal(list.permits('other@example.com'), true);
      rmSync(file);
      assert.equal(list.permits('other@example.com'), false);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('throws at construction when the file is unreadable', () => {
    assert.throws(() => new FileEmailAllowList(join(tmpdir(), 'fm-allow-missing', 'emails')));
  });
});

describe('bearer header parsing and the 401', () => {
  it('accepts only "Bearer <token>"', () => {
    assert.equal(bearerToken('Bearer abc.def.ghi'), 'abc.def.ghi');
    assert.equal(bearerToken('bearer abc'), 'abc');
    assert.equal(bearerToken('Basic abc'), null);
    assert.equal(bearerToken('Bearer'), null);
    assert.equal(bearerToken('Bearer a b'), null);
    assert.equal(bearerToken(null), null);
  });

  it('answers 401 with a Bearer challenge, naming invalid_token only when a token was sent', async () => {
    const deny = { verifyAccessToken: async () => { throw new TokenRejected('nope'); } };
    const none = await authenticateRequest(new Request('http://localhost/mcp', { method: 'POST' }), deny);
    assert.equal(none.ok, false);
    if (none.ok) return;
    assert.equal(none.response.status, 401);
    assert.equal(none.response.headers.get('www-authenticate'), 'Bearer realm="fastmail-mcp"');

    const bad = await authenticateRequest(new Request('http://localhost/mcp', { method: 'POST', headers: { authorization: 'Bearer xyz' } }), deny);
    assert.equal(bad.ok, false);
    if (bad.ok) return;
    assert.equal(bad.response.status, 401);
    assert.equal(bad.response.headers.get('www-authenticate'), 'Bearer realm="fastmail-mcp", error="invalid_token"');
    assert.equal(bad.reason, 'nope');
    assert.doesNotMatch(await bad.response.text(), /nope/, 'the reason is logged, never sent');
  });

  it('turns an unexpected verifier error into a 401 too', async () => {
    const broken = { verifyAccessToken: async () => { throw new Error('boom'); } };
    const outcome = await authenticateRequest(new Request('http://localhost/mcp', { headers: { authorization: 'Bearer xyz' } }), broken);
    assert.equal(outcome.ok, false);
    if (!outcome.ok) assert.equal(outcome.response.status, 401);
  });
});
