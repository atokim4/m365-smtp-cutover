import { createHmac, timingSafeEqual } from 'node:crypto';

/** Minimal HS256 JWT used only between the stub token endpoint and the stub SMTP/Graph servers. */
export interface StubClaims {
  aud: string;
  iss: string;
  tid: string;
  appid: string;
  roles: string[];
  iat: number;
  nbf: number;
  exp: number;
  jti: string;
}

const b64url = (buf: Buffer | string): string => Buffer.from(buf).toString('base64url');

export function signJwt(claims: StubClaims, key: Buffer): string {
  const head = b64url(JSON.stringify({ typ: 'JWT', alg: 'HS256', kid: 'stub' }));
  const body = b64url(JSON.stringify(claims));
  const sig = createHmac('sha256', key).update(`${head}.${body}`).digest('base64url');
  return `${head}.${body}.${sig}`;
}

export type VerifyResult =
  | { ok: true; claims: StubClaims }
  | { ok: false; reason: 'malformed' | 'signature' | 'expired' | 'not_yet_valid' };

export function verifyJwt(token: string, key: Buffer, nowSec: number): VerifyResult {
  const parts = token.split('.');
  if (parts.length !== 3) return { ok: false, reason: 'malformed' };
  const [head, body, sig] = parts as [string, string, string];
  const expected = createHmac('sha256', key).update(`${head}.${body}`).digest();
  const given = Buffer.from(sig, 'base64url');
  if (given.length !== expected.length || !timingSafeEqual(given, expected)) return { ok: false, reason: 'signature' };
  let claims: StubClaims;
  try {
    claims = JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as StubClaims;
  } catch {
    return { ok: false, reason: 'malformed' };
  }
  if (typeof claims.exp !== 'number' || nowSec >= claims.exp) return { ok: false, reason: 'expired' };
  if (typeof claims.nbf === 'number' && nowSec < claims.nbf) return { ok: false, reason: 'not_yet_valid' };
  return { ok: true, claims };
}
