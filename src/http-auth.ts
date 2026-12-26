// Bearer-token verification for HTTP mode.
//
// HTTP mode serves only requests that carry an OIDC token (a signed JWT) that:
//  - is signed by a key from the issuer's JWKS (found through discovery);
//  - has the configured issuer (`iss`) and has not expired (`exp` required);
//  - was minted for this server's client: `aud` must contain
//    EXPECTED_CLIENT_ID, and the token's client (the single `aud`, or `azp`
//    when there are several) must be exactly that id;
//  - carries an `email` on the allowlist (ALLOWED_EMAILS_FILE, compared
//    case-insensitively) whose `email_verified` is not false.
// Anything else is a 401 with `WWW-Authenticate: Bearer`. There is no switch
// that turns this off.

import { readFileSync } from 'node:fs';
import { createRemoteJWKSet, customFetch, jwtVerify, type JWTPayload } from 'jose';
import type { AuthInfo } from '@modelcontextprotocol/server';
import { isLoopbackHost } from './config.js';

/** Asymmetric algorithms only: no HMAC (the "key" would be public) and no "none". */
const ALLOWED_ALGORITHMS = ['RS256', 'RS384', 'RS512', 'PS256', 'PS384', 'PS512', 'ES256', 'ES384', 'ES512', 'EdDSA'];

/**
 * Parse an allowlist file: one entry per line, cut at the first '#', trimmed,
 * blank lines dropped, lower-cased.
 */
export function parseAllowList(text: string): Set<string> {
  const entries = new Set<string>();
  for (const rawLine of text.split('\n')) {
    const hash = rawLine.indexOf('#');
    const line = (hash >= 0 ? rawLine.slice(0, hash) : rawLine).trim().toLowerCase();
    if (line !== '') entries.add(line);
  }
  return entries;
}

export interface EmailAllowList {
  permits(email: string): boolean;
}

/**
 * ALLOWED_EMAILS_FILE, re-read every `reloadMs` so an edited (e.g. remounted)
 * list takes effect without a restart. A read that fails after startup
 * empties the list, which denies everyone: the list fails closed.
 */
export class FileEmailAllowList implements EmailAllowList {
  private entries: Set<string>;
  private loadedAt: number;

  constructor(
    private readonly path: string,
    private readonly reloadMs = 60_000,
    private readonly onReloadError: (error: unknown) => void = () => {},
  ) {
    // Unreadable at startup is a startup error (thrown to the caller).
    this.entries = parseAllowList(readFileSync(path, 'utf8'));
    this.loadedAt = Date.now();
  }

  get size(): number {
    this.maybeReload();
    return this.entries.size;
  }

  private maybeReload(): void {
    if (Date.now() - this.loadedAt < this.reloadMs) return;
    this.loadedAt = Date.now();
    try {
      this.entries = parseAllowList(readFileSync(this.path, 'utf8'));
    } catch (error) {
      this.entries = new Set();
      this.onReloadError(error);
    }
  }

  permits(email: string): boolean {
    this.maybeReload();
    return this.entries.has(email.trim().toLowerCase());
  }
}

/** A refusal. `reason` is for the server log only; clients see a generic 401. */
export class TokenRejected extends Error {
  constructor(readonly reason: string) {
    super(reason);
    this.name = 'TokenRejected';
  }
}

function checkUrl(value: string, what: string): URL {
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    throw new Error(`${what} is not an absolute URL`);
  }
  if (url.protocol !== 'https:' && !(url.protocol === 'http:' && isLoopbackHost(url.hostname))) {
    throw new Error(`${what} must use HTTPS`);
  }
  return url;
}

/**
 * OIDC discovery: fetch `<issuer>/.well-known/openid-configuration`, insist
 * that it names the same issuer, and return its JWKS URL.
 */
export async function discoverJwksUri(issuer: string, fetchImpl: typeof fetch = fetch): Promise<URL> {
  const discoveryUrl = `${issuer.replace(/\/+$/, '')}/.well-known/openid-configuration`;
  checkUrl(discoveryUrl, 'OIDC discovery URL');
  const response = await fetchImpl(discoveryUrl, {
    redirect: 'error',
    headers: { accept: 'application/json' },
    signal: AbortSignal.timeout(10_000),
  });
  if (response.status !== 200) {
    throw new Error(`OIDC discovery failed: HTTP ${response.status}`);
  }
  const document = await response.json() as { issuer?: unknown; jwks_uri?: unknown };
  if (document.issuer !== issuer) {
    throw new Error('OIDC discovery document names a different issuer');
  }
  if (typeof document.jwks_uri !== 'string') {
    throw new Error('OIDC discovery document has no jwks_uri');
  }
  return checkUrl(document.jwks_uri, 'jwks_uri');
}

export interface TokenVerifierOptions {
  issuer: string;
  expectedClientId: string;
  allowList: EmailAllowList;
  jwksUri: URL;
  /** Minimum time between JWKS refetches triggered by an unknown `kid` (default 30 s). */
  jwksCooldownMs?: number;
  /** Allowed clock skew for `exp`/`nbf`/`iat` (default 30 s). */
  clockToleranceSec?: number;
  fetchImpl?: typeof fetch;
}

/**
 * Verifies OIDC access tokens. The JWKS is cached and refetched when a token
 * names a `kid` it does not hold (key rotation), at most once per cooldown.
 */
export class OidcTokenVerifier {
  private readonly jwks: ReturnType<typeof createRemoteJWKSet>;

  constructor(private readonly options: TokenVerifierOptions) {
    this.jwks = createRemoteJWKSet(options.jwksUri, {
      cooldownDuration: options.jwksCooldownMs ?? 30_000,
      timeoutDuration: 5_000,
      ...(options.fetchImpl && { [customFetch]: options.fetchImpl }),
    });
  }

  async verifyAccessToken(token: string): Promise<AuthInfo> {
    let payload: JWTPayload;
    try {
      ({ payload } = await jwtVerify(token, this.jwks, {
        issuer: this.options.issuer,
        algorithms: ALLOWED_ALGORITHMS,
        requiredClaims: ['exp'],
        clockTolerance: this.options.clockToleranceSec ?? 30,
      }));
    } catch (error) {
      const code = (error as { code?: unknown })?.code;
      throw new TokenRejected(`token verification failed${typeof code === 'string' ? ` (${code})` : ''}`);
    }

    const audience = typeof payload.aud === 'string' ? [payload.aud] : Array.isArray(payload.aud) ? payload.aud : [];
    if (audience.length === 0 || audience.some((a) => typeof a !== 'string')) {
      throw new TokenRejected('token has no usable aud');
    }
    // The token's client: the single audience, or `azp` when there are
    // several (Dex's GetClientID rule). It must be exactly this server's
    // client, and the audience must include it.
    let client: unknown;
    if (audience.length === 1) {
      client = audience[0];
    } else {
      client = payload.azp;
      if (typeof client !== 'string' || client === '') throw new TokenRejected('multi-audience token has no azp');
    }
    if (client !== this.options.expectedClientId || !audience.includes(this.options.expectedClientId)) {
      throw new TokenRejected('token was minted for another client');
    }

    const email = payload.email;
    if (typeof email !== 'string' || email.trim() === '') {
      throw new TokenRejected('token has no email claim');
    }
    // An explicit false disqualifies; absent means the provider did not say.
    if (payload.email_verified !== undefined && payload.email_verified !== true) {
      throw new TokenRejected('email is not verified');
    }
    if (!this.options.allowList.permits(email)) {
      throw new TokenRejected('email is not on the allowlist');
    }

    return {
      token,
      clientId: this.options.expectedClientId,
      scopes: typeof payload.scope === 'string' ? payload.scope.split(' ').filter(Boolean) : [],
      expiresAt: payload.exp,
      extra: { email: email.trim().toLowerCase(), sub: payload.sub },
    };
  }
}

/** The token from `Authorization: Bearer <token>`, or null. */
export function bearerToken(header: string | null): string | null {
  if (!header) return null;
  const match = /^\s*Bearer\s+([^\s]+)\s*$/i.exec(header);
  return match ? match[1] : null;
}

const REALM = 'fastmail-mcp';

/**
 * The 401 for every refusal. The body never says why (that is logged), so the
 * endpoint is no oracle for which emails or clients exist. Per RFC 6750 the
 * challenge carries `error="invalid_token"` only when a token was presented.
 */
export function unauthorizedResponse(tokenPresented: boolean): Response {
  const challenge = tokenPresented ? `Bearer realm="${REALM}", error="invalid_token"` : `Bearer realm="${REALM}"`;
  return new Response(JSON.stringify({ error: tokenPresented ? 'invalid_token' : 'unauthorized' }), {
    status: 401,
    headers: { 'content-type': 'application/json', 'www-authenticate': challenge, 'cache-control': 'no-store' },
  });
}

export type AuthOutcome =
  | { ok: true; authInfo: AuthInfo }
  | { ok: false; response: Response; reason: string };

export async function authenticateRequest(request: Request, verifier: Pick<OidcTokenVerifier, 'verifyAccessToken'>): Promise<AuthOutcome> {
  const header = request.headers.get('authorization');
  const token = bearerToken(header);
  if (!token) {
    return { ok: false, response: unauthorizedResponse(header !== null), reason: header === null ? 'no Authorization header' : 'not a Bearer token' };
  }
  try {
    return { ok: true, authInfo: await verifier.verifyAccessToken(token) };
  } catch (error) {
    const reason = error instanceof TokenRejected ? error.reason : 'token verification error';
    return { ok: false, response: unauthorizedResponse(true), reason };
  }
}
