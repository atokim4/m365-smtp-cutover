import nodemailer from 'nodemailer';
import { afterEach, describe, expect, it } from 'vitest';
import { EntraTokenProvider, SMTP_SCOPE, GRAPH_SCOPE, m365SmtpOptions, provisionCallback } from '../src/index.js';
import type { Stubs } from '../src/stub/index.js';
import { SAMPLE, msg, stubs, tlsFor } from './helpers.js';

let s: Stubs;
afterEach(async () => s?.close());

const creds = (st: Stubs, extra: Partial<ConstructorParameters<typeof EntraTokenProvider>[0]> = {}) => ({
  tenantId: SAMPLE.tenantId,
  clientId: SAMPLE.clientId,
  clientSecret: SAMPLE.clientSecret,
  authorityHost: st.authorityHost,
  ...extra,
});

const oauthTransport = (st: Stubs, extra: Record<string, unknown> = {}, provider?: EntraTokenProvider) =>
  nodemailer.createTransport(
    m365SmtpOptions({ ...creds(st), user: SAMPLE.mailbox, host: '127.0.0.1', port: st.smtpPort, smtp: { tls: tlsFor(st) }, provider, ...extra }) as never,
  );

describe('XOAUTH2 drop-in with unmodified nodemailer', () => {
  it('delivers over STARTTLS + XOAUTH2 while basic auth is off', async () => {
    s = await stubs({ basicAuth: 'disabled-tenant' });
    const info = await oauthTransport(s).sendMail(msg());
    expect(info.response).toMatch(/^250 2\.0\.0 OK/);
    expect(s.tenant.outbox[0]).toMatchObject({ via: 'smtp', authMethod: 'XOAUTH2', mailbox: SAMPLE.mailbox });
    expect(s.tenant.counters.tokensIssued).toBe(1);
  });

  it('From must be the mailbox the token is for (554 5.2.252 SendAsDenied)', async () => {
    s = await stubs();
    const e = (await oauthTransport(s).sendMail(msg('noreply@example.test')).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^554 5\.2\.252 SendAsDenied/);
  });

  it('535 5.7.3 when the app has no SMTP.SendAsApp consent', async () => {
    s = await stubs({ apps: [{ clientId: SAMPLE.clientId, secrets: [SAMPLE.clientSecret], roles: { outlook: [], graph: ['Mail.Send'] } }] });
    const e = (await oauthTransport(s).sendMail(msg()).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^535 5\.7\.3 /);
  });

  it('535 5.7.3 when Exchange has no mailbox permission for the app', async () => {
    s = await stubs();
    const t = nodemailer.createTransport(m365SmtpOptions({ ...creds(s), user: SAMPLE.otherMailbox, host: '127.0.0.1', port: s.smtpPort, smtp: { tls: tlsFor(s) } }) as never);
    const e = (await t.sendMail(msg(SAMPLE.otherMailbox)).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^535 5\.7\.3 /);
  });

  it('a Graph-audience token is refused by SMTP (wrong scope is a common copy-paste bug)', async () => {
    s = await stubs();
    const graphProvider = new EntraTokenProvider({ ...creds(s), scope: GRAPH_SCOPE });
    const e = (await oauthTransport(s, {}, graphProvider).sendMail(msg()).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^535 5\.7\.3 /);
  });

  it('rotated client secret: clear AADSTS7000215 error with a hint', async () => {
    s = await stubs();
    s.tenant.rotateSecret(SAMPLE.clientId, 'stub-secret-2');
    const e = (await oauthTransport(s).sendMail(msg()).catch((x: unknown) => x)) as Error;
    expect(e.message).toContain('AADSTS7000215');
    expect(e.message).toContain('rotated or expired');
  });
});

describe('pooled transport: token fetches under concurrency', () => {
  const N = 5;
  const send = (t: nodemailer.Transporter) => Promise.all(Array.from({ length: N }, (_, i) => t.sendMail(msg(SAMPLE.mailbox, { subject: `#${i}` }))));

  it('naive provision callback: every pooled connection fetches its own token (fail-without)', async () => {
    s = await stubs();
    // What blog snippets do: fetch a token inside the callback, no shared cache.
    const naiveFetch = async () => {
      const r = await fetch(`${s.authorityHost}/${SAMPLE.tenantId}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({ grant_type: 'client_credentials', client_id: SAMPLE.clientId, client_secret: SAMPLE.clientSecret, scope: SMTP_SCOPE }),
      });
      return ((await r.json()) as { access_token: string }).access_token;
    };
    const t = nodemailer.createTransport({
      host: '127.0.0.1', port: s.smtpPort, secure: false, requireTLS: true, pool: true, maxConnections: N, tls: tlsFor(s),
      auth: { type: 'OAuth2', user: SAMPLE.mailbox, provisionCallback: (_u: string, _r: boolean, cb: (e: Error | null, t?: string) => void) => { naiveFetch().then((x) => cb(null, x), cb); } },
    } as never);
    await send(t);
    t.close();
    expect(s.tenant.outbox).toHaveLength(N);
    expect(s.tenant.counters.tokensIssued).toBe(N);
  });

  it('shared provider: N concurrent pooled sends -> 1 token fetch', async () => {
    s = await stubs();
    const provider = new EntraTokenProvider({ ...creds(s), scope: SMTP_SCOPE });
    const t = oauthTransport(s, { pool: true, maxConnections: N }, provider);
    await send(t);
    t.close();
    expect(s.tenant.outbox).toHaveLength(N);
    expect(s.tenant.counters.tokensIssued).toBe(1);
    expect(provider.fetchCount).toBe(1);
  });
});

describe('token expiry between sends (real clock, 4 s token lifetime)', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

  it('cache-until-renew callback sends an expired token and nodemailer does not retry on 535 (fail-without)', async () => {
    s = await stubs({ tokenLifetimeSec: 4 });
    const p = new EntraTokenProvider(creds(s));
    let cached: string | undefined;
    const t = nodemailer.createTransport({
      host: '127.0.0.1', port: s.smtpPort, secure: false, requireTLS: true, tls: tlsFor(s),
      auth: { type: 'OAuth2', user: SAMPLE.mailbox, provisionCallback: (_u: string, renew: boolean, cb: (e: Error | null, t?: string) => void) => {
        if (cached && !renew) return cb(null, cached);
        p.getToken({ force: true }).then((x) => { cached = x.token; cb(null, x.token); }, cb);
      } },
    } as never);
    await t.sendMail(msg());
    await sleep(4500);
    const e = (await t.sendMail(msg()).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^535 5\.7\.3 /);
    expect(s.tenant.counters.tokensIssued).toBe(1);
  }, 15_000);

  it('drop-in refreshes before expiry and keeps sending', async () => {
    s = await stubs({ tokenLifetimeSec: 4 });
    const provider = new EntraTokenProvider(creds(s));
    const t = oauthTransport(s, {}, provider);
    await t.sendMail(msg());
    await sleep(4500);
    const info = await t.sendMail(msg());
    expect(info.response).toMatch(/^250 /);
    expect(provider.fetchCount).toBe(2);
  }, 15_000);

  it('provisionCallback renew=true only refreshes once for a burst of failures on the same token', async () => {
    s = await stubs();
    const provider = new EntraTokenProvider(creds(s));
    const cb = provisionCallback(provider);
    const get = (renew: boolean) => new Promise<string>((res, rej) => cb(SAMPLE.mailbox, renew, (e, tok) => (e ? rej(e) : res(tok!))));
    const first = await get(false);
    const renewed = await Promise.all([get(true), get(true), get(true)]);
    expect(new Set(renewed).size).toBe(1);
    expect(renewed[0]).not.toBe(first);
    expect(provider.fetchCount).toBe(2);
  });
});
