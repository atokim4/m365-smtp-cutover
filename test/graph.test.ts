import { randomBytes } from 'node:crypto';
import nodemailer from 'nodemailer';
import { afterEach, describe, expect, it } from 'vitest';
import { EntraTokenProvider, GRAPH_SCOPE, GraphTransport } from '../src/index.js';
import type { Stubs } from '../src/stub/index.js';
import { SAMPLE, msg, stubs } from './helpers.js';

let s: Stubs;
afterEach(async () => s?.close());

const provider = (st: Stubs) =>
  new EntraTokenProvider({ tenantId: SAMPLE.tenantId, clientId: SAMPLE.clientId, clientSecret: SAMPLE.clientSecret, authorityHost: st.authorityHost, scope: GRAPH_SCOPE });

function graphTransport(st: Stubs, extra: Partial<ConstructorParameters<typeof GraphTransport>[0]> = {}) {
  const sleeps: number[] = [];
  const t = nodemailer.createTransport(
    new GraphTransport({ provider: provider(st), graphHost: st.graphHost, sleep: async (ms) => void sleeps.push(ms), ...extra }) as never,
  );
  return { t, sleeps };
}

const token = async (st: Stubs) => (await provider(st).getToken()).token;

describe('Graph fallback transport', () => {
  it('small mail goes as MIME to sendMail (202)', async () => {
    s = await stubs();
    const { t } = graphTransport(s);
    const info = (await t.sendMail(msg(SAMPLE.mailbox, { attachments: [{ filename: 'a.txt', content: 'hi' }] }))) as unknown as { response: string };
    expect(info.response).toContain('sendMail MIME');
    expect(s.tenant.outbox[0]).toMatchObject({ via: 'graph', authMethod: 'graph-sendMail', mailbox: SAMPLE.mailbox, to: ['customer@example.org'] });
    expect(s.tenant.outbox[0]!.raw).toContain('Subject: Your invoice');
  });

  it('5 MB attachment inline in sendMail JSON is refused with 413 (fail-without)', async () => {
    s = await stubs();
    const body = JSON.stringify({ message: { subject: 'x', toRecipients: [{ emailAddress: { address: 'customer@example.org' } }], attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: 'big.pdf', contentBytes: randomBytes(5 * 1024 * 1024).toString('base64') }] } });
    const r = await fetch(`${s.graphHost}/v1.0/users/${SAMPLE.mailbox}/sendMail`, { method: 'POST', headers: { authorization: `Bearer ${await token(s)}`, 'content-type': 'application/json' }, body });
    expect(r.status).toBe(413);
    expect(s.tenant.outbox).toHaveLength(0);
  });

  it('5 MB attachment goes through draft + upload session in chunks, then send', async () => {
    s = await stubs();
    const { t } = graphTransport(s);
    const big = randomBytes(5 * 1024 * 1024);
    const info = (await t.sendMail(msg(SAMPLE.mailbox, { html: '<p>see attached</p>', attachments: [{ filename: 'big.pdf', content: big }, { filename: 'small.txt', content: 'ok' }] }))) as unknown as { response: string };
    expect(info.response).toContain('draft + send');
    const sent = s.tenant.outbox[0]!;
    expect(sent.authMethod).toBe('graph-draft');
    expect(sent.attachments).toEqual(expect.arrayContaining([{ name: 'big.pdf', size: big.length, via: 'upload-session' }, { name: 'small.txt', size: 2, via: 'inline' }]));
  });

  it('upload URL refuses a bearer token (what a generic HTTP client wrapper sends by default)', async () => {
    s = await stubs();
    const tok = await token(s);
    const h = { authorization: `Bearer ${tok}`, 'content-type': 'application/json' };
    const draft = (await (await fetch(`${s.graphHost}/v1.0/users/${SAMPLE.mailbox}/messages`, { method: 'POST', headers: h, body: JSON.stringify({ subject: 'x', toRecipients: [{ emailAddress: { address: 'c@example.org' } }] }) })).json()) as { id: string };
    const sess = (await (await fetch(`${s.graphHost}/v1.0/users/${SAMPLE.mailbox}/messages/${draft.id}/attachments/createUploadSession`, { method: 'POST', headers: h, body: JSON.stringify({ AttachmentItem: { attachmentType: 'file', name: 'f.bin', size: 10 } }) })).json()) as { uploadUrl: string };
    const r = await fetch(sess.uploadUrl, { method: 'PUT', headers: { ...h, 'content-range': 'bytes 0-9/10' }, body: new Uint8Array(10) });
    expect(r.status).toBe(401);
  });

  it('honours 429 Retry-After and succeeds', async () => {
    s = await stubs();
    s.graph.throttleNext(2, 3);
    const { t, sleeps } = graphTransport(s);
    await t.sendMail(msg());
    expect(sleeps).toEqual([3000, 3000]);
    expect(s.tenant.counters.throttled).toBe(2);
    expect(s.tenant.outbox).toHaveLength(1);
  });

  it('gives up when Retry-After is over the cap instead of hanging a web request', async () => {
    s = await stubs();
    s.graph.throttleNext(1, 600);
    const { t } = graphTransport(s, { maxRetryWaitMs: 30_000 });
    await expect(t.sendMail(msg())).rejects.toThrow(/Retry-After 600s is over the wait cap/);
  });

  it('403 when the app lacks Mail.Send', async () => {
    s = await stubs({ apps: [{ clientId: SAMPLE.clientId, secrets: [SAMPLE.clientSecret], roles: { outlook: ['SMTP.SendAsApp'], graph: [] } }] });
    const { t } = graphTransport(s);
    await expect(t.sendMail(msg())).rejects.toThrow(/403 ErrorAccessDenied/);
  });

  it('rejects a provider built for the SMTP scope', async () => {
    s = await stubs();
    const p = new EntraTokenProvider({ tenantId: SAMPLE.tenantId, clientId: SAMPLE.clientId, clientSecret: SAMPLE.clientSecret, authorityHost: s.authorityHost });
    expect(() => new GraphTransport({ provider: p })).toThrow(/scope/);
  });
});
