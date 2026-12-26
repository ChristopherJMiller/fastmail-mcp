// Shared test fixture (no tests of its own): a local OIDC issuer serving
// discovery and a JWKS, and helpers to make keys and mint tokens.
import { createServer, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { SignJWT, exportJWK, generateKeyPair, type CryptoKey, type JWK, type JWTPayload } from 'jose';

export class FakeIssuer {
  server!: Server;
  issuer = '';
  jwks: JWK[] = [];
  jwksFetches = 0;
  discovery: Record<string, unknown> | null = null;

  async start() {
    this.server = createServer((req, res) => {
      if (req.url === '/dex/.well-known/openid-configuration') {
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify(this.discovery ?? { issuer: this.issuer, jwks_uri: `${this.issuer}/keys` }));
        return;
      }
      if (req.url === '/dex/keys') {
        this.jwksFetches++;
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify({ keys: this.jwks }));
        return;
      }
      res.writeHead(404).end();
    });
    await new Promise<void>((resolve) => this.server.listen(0, '127.0.0.1', resolve));
    this.issuer = `http://127.0.0.1:${(this.server.address() as AddressInfo).port}/dex`;
  }

  stop() {
    return new Promise<void>((resolve) => this.server.close(() => resolve()));
  }
}

export interface SigningKey {
  kid: string;
  privateKey: CryptoKey;
  jwk: JWK;
}

export async function makeKey(kid: string, alg: 'RS256' | 'ES256' = 'RS256'): Promise<SigningKey> {
  const { privateKey, publicKey } = await generateKeyPair(alg);
  const jwk = { ...(await exportJWK(publicKey)), kid, alg, use: 'sig' };
  return { kid, privateKey, jwk };
}

export async function mint(key: SigningKey, claims: JWTPayload, options: { issuer: string; expiresIn?: string | number; alg?: string } ): Promise<string> {
  let jwt = new SignJWT(claims)
    .setProtectedHeader({ alg: options.alg ?? key.jwk.alg ?? 'RS256', kid: key.kid, typ: 'JWT' })
    .setIssuer(options.issuer)
    .setIssuedAt();
  if (options.expiresIn !== undefined) jwt = jwt.setExpirationTime(options.expiresIn);
  return jwt.sign(key.privateKey);
}
