import { generate } from 'selfsigned';
import { startEntraStub } from './entra.js';
import { startGraphStub, type GraphStub } from './graph.js';
import { listen, readBody, sendJson, type Listening } from './http.js';
import { startSmtpStub, type SmtpStub } from './smtp.js';
import { Tenant, type BasicAuthPolicy, type TenantOptions } from './tenant.js';

export { Tenant, BASIC_AUTH_REPLIES, OUTLOOK_RESOURCE, GRAPH_RESOURCE } from './tenant.js';
export type { BasicAuthPolicy, TenantOptions, SentMessage, AppRegistration, Mailbox } from './tenant.js';
export { ManualClock, systemClock, type Clock } from './clock.js';
export { parseXoauth2 } from './smtp.js';
export { SENDMAIL_MAX_BYTES, INLINE_ATTACHMENT_MAX_BYTES } from './graph.js';

export interface Stubs {
  tenant: Tenant;
  /** Base URL to use instead of https://login.microsoftonline.com */
  authorityHost: string;
  /** Base URL to use instead of https://graph.microsoft.com */
  graphHost: string;
  graph: GraphStub;
  smtp: SmtpStub;
  smtpPort: number;
  /** PEM of the self-signed STARTTLS certificate (trust it in clients, or disable verification in tests). */
  tlsCert: string;
  close(): Promise<void>;
}

/** Sample tenant used by the CLI and the tests. Labelled sample data, not a real tenant. */
export const SAMPLE = {
  tenantId: '00000000-0000-4000-8000-000000000001',
  clientId: '11111111-1111-4111-8111-111111111111',
  clientSecret: 'stub-secret-1',
  mailbox: 'contact@example.test',
  password: 'stub-password',
  otherMailbox: 'billing@example.test',
} as const;

export function sampleTenantOptions(overrides: Partial<TenantOptions> = {}): TenantOptions {
  return {
    tenantId: SAMPLE.tenantId,
    apps: [{ clientId: SAMPLE.clientId, secrets: [SAMPLE.clientSecret], roles: { outlook: ['SMTP.SendAsApp'], graph: ['Mail.Send'] } }],
    mailboxes: [
      { address: SAMPLE.mailbox, password: SAMPLE.password, sendAsApps: [SAMPLE.clientId] },
      { address: SAMPLE.otherMailbox, password: SAMPLE.password, sendAsApps: [] },
    ],
    ...overrides,
  };
}

export async function startStubs(opts: TenantOptions & { smtpPort?: number; entraPort?: number; graphPort?: number } = sampleTenantOptions()): Promise<Stubs> {
  const tenant = new Tenant(opts);
  const pems = await generate([{ name: 'commonName', value: 'localhost' }], { keySize: 2048 });
  const entra = await startEntraStub(tenant, opts.entraPort ?? 0);
  const graph = await startGraphStub(tenant, opts.graphPort ?? 0);
  const smtp = await startSmtpStub(tenant, { port: opts.smtpPort ?? 0, tls: { key: pems.private, cert: pems.cert } });
  return {
    tenant,
    authorityHost: entra.url,
    graphHost: graph.url,
    graph,
    smtp,
    smtpPort: smtp.port,
    tlsCert: pems.cert,
    close: async () => {
      await Promise.all([entra.close(), graph.close(), smtp.close()]);
    },
  };
}

/**
 * Small HTTP control plane so tests in other languages (PHPUnit) can drive the stubs:
 * GET /state, POST /reset-outbox, POST /rotate {clientId, secret}, POST /policy {basicAuth},
 * POST /throttle {count, retryAfter}, POST /lifetime {seconds}.
 */
export function startControl(stubs: Stubs, port = 0): Promise<Listening> {
  const t = stubs.tenant;
  return listen(async (req, res) => {
    const path = new URL(req.url ?? '/', 'http://stub').pathname;
    const body = req.method === 'POST' ? (JSON.parse((await readBody(req, 64 * 1024)).toString('utf8') || '{}') as Record<string, unknown>) : {};
    switch (`${req.method} ${path}`) {
      case 'GET /state':
        return sendJson(res, 200, { counters: t.counters, basicAuth: t.basicAuth, outbox: t.outbox.map((m) => ({ ...m, raw: m.raw.slice(0, 4000) })) });
      case 'POST /reset-outbox':
        t.outbox.length = 0;
        for (const k of Object.keys(t.counters) as (keyof typeof t.counters)[]) t.counters[k] = 0;
        return sendJson(res, 200, { ok: true });
      case 'POST /rotate':
        t.rotateSecret(String(body.clientId), String(body.secret));
        return sendJson(res, 200, { ok: true });
      case 'POST /policy':
        t.basicAuth = String(body.basicAuth) as BasicAuthPolicy;
        return sendJson(res, 200, { ok: true });
      case 'POST /throttle':
        stubs.graph.throttleNext(Number(body.count), Number(body.retryAfter));
        return sendJson(res, 200, { ok: true });
      case 'POST /lifetime':
        t.tokenLifetimeSec = Number(body.seconds);
        return sendJson(res, 200, { ok: true });
      default:
        return sendJson(res, 404, { error: 'unknown control route' });
    }
  }, port);
}
