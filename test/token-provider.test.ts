import { afterEach, describe, expect, it } from 'vitest';
import { EntraTokenError, EntraTokenProvider } from '../src/index.js';
import { ManualClock, type Stubs } from '../src/stub/index.js';
import { SAMPLE, stubs } from './helpers.js';

let s: Stubs;
afterEach(async () => s?.close());

const make = (st: Stubs, extra: Partial<ConstructorParameters<typeof EntraTokenProvider>[0]> = {}) =>
  new EntraTokenProvider({ tenantId: SAMPLE.tenantId, clientId: SAMPLE.clientId, clientSecret: SAMPLE.clientSecret, authorityHost: st.authorityHost, ...extra });

describe('EntraTokenProvider', () => {
  it('50 concurrent callers share one request', async () => {
    s = await stubs();
    const p = make(s);
    const tokens = await Promise.all(Array.from({ length: 50 }, () => p.getToken()));
    expect(new Set(tokens.map((t) => t.token)).size).toBe(1);
    expect(p.fetchCount).toBe(1);
    expect(s.tenant.counters.tokenRequests).toBe(1);
  });

  it('refreshes inside the skew window, not before', async () => {
    const clock = new ManualClock();
    s = await stubs({ clock });
    const p = make(s, { now: () => clock.now() });
    const a = await p.getToken();
    expect(a.expiresAt - a.refreshAt).toBe(5 * 60 * 1000);
    clock.advance(3599_000 - 5 * 60 * 1000 - 1000);
    expect((await p.getToken()).token).toBe(a.token);
    clock.advance(2000);
    expect((await p.getToken()).token).not.toBe(a.token);
    expect(p.fetchCount).toBe(2);
  });

  it('skew is capped at half the lifetime for short tokens', async () => {
    s = await stubs({ tokenLifetimeSec: 60 });
    const t = await make(s).getToken();
    expect(t.expiresAt - t.refreshAt).toBe(30_000);
  });

  it.each([
    [{ scope: 'https://outlook.office365.com/SMTP.Send' }, 1002012, /\/\.default/],
    [{ tenantId: 'common' }, 900023, /tenant ID/],
    [{ clientSecret: 'wrong' }, 7000215, /secret ID was pasted/],
    [{ clientId: '22222222-2222-4222-8222-222222222222' }, 700016, /not registered/],
  ] as const)('maps %o to AADSTS%i with a hint', async (over, code, hint) => {
    s = await stubs();
    const e = (await make(s, over).getToken().catch((x: unknown) => x)) as EntraTokenError;
    expect(e).toBeInstanceOf(EntraTokenError);
    expect(e.aadCode).toBe(code);
    expect(e.message).toMatch(hint);
  });

  it('a failed refresh does not poison the next call', async () => {
    s = await stubs();
    const p = make(s);
    s.tenant.rotateSecret(SAMPLE.clientId, 'new');
    await expect(p.getToken()).rejects.toBeInstanceOf(EntraTokenError);
    s.tenant.rotateSecret(SAMPLE.clientId, SAMPLE.clientSecret);
    await expect(p.getToken()).resolves.toHaveProperty('token');
  });

  it('network failure is wrapped', async () => {
    const p = new EntraTokenProvider({ tenantId: 't', clientId: 'c', clientSecret: 's', authorityHost: 'http://127.0.0.1:1' });
    await expect(p.getToken()).rejects.toThrow(/token request .* failed/);
  });
});
