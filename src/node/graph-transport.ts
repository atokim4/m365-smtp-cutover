import { EntraTokenProvider, GRAPH_SCOPE, type EntraTokenProviderOptions } from './token-provider.js';

/** Graph rejects sendMail requests over 4 MB; MIME goes base64-encoded, so keep the encoded body under this. */
export const SENDMAIL_LIMIT = 4 * 1024 * 1024 - 64 * 1024;
/** Graph wants attachments of 3 MB and more through an upload session. */
export const LARGE_ATTACHMENT = 3 * 1024 * 1024;
const CHUNK = 3 * 1024 * 1024;

export class GraphSendError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly code: string | null,
  ) {
    super(message);
    this.name = 'GraphSendError';
  }
}

export interface GraphTransportOptions {
  provider?: EntraTokenProvider;
  /** Used to build a provider when `provider` is not given (scope is forced to Graph). */
  credentials?: Omit<EntraTokenProviderOptions, 'scope'>;
  /** Mailbox (UPN or object id) to send as. Default: the envelope sender. */
  mailbox?: string;
  graphHost?: string;
  saveToSentItems?: boolean;
  /** Retries for 429/503/504 (honouring Retry-After). Default 4. */
  maxRetries?: number;
  /** Give up instead of waiting longer than this for one Retry-After. Default 120 s. */
  maxRetryWaitMs?: number;
  fetch?: typeof fetch;
  sleep?: (ms: number) => Promise<void>;
}

interface Addr {
  name?: string;
  address: string;
}
type AddrInput = string | Addr | (string | Addr)[] | undefined;

interface NormalizedMail {
  from?: AddrInput;
  to?: AddrInput;
  cc?: AddrInput;
  bcc?: AddrInput;
  replyTo?: AddrInput;
  subject?: string;
  text?: string;
  html?: string;
  attachments?: { filename?: string; content?: string; encoding?: string; contentType?: string; cid?: string }[];
  envelope: { from: string; to: string[] };
  messageId: string;
}

/** Shape of nodemailer's MailMessage that a custom transport receives. */
interface MailLike {
  message: { build(cb: (err: Error | null, buf: Buffer) => void): void; getEnvelope(): { from: string; to: string[] }; messageId(): string };
  normalize(cb: (err: Error | null, data: NormalizedMail) => void): void;
}

const toList = (v: AddrInput): Addr[] => {
  if (!v) return [];
  const arr = Array.isArray(v) ? v : [v];
  const out: Addr[] = [];
  for (const item of arr) {
    if (typeof item !== 'string') {
      if (item.address) out.push(item);
      continue;
    }
    for (const part of item.split(',')) {
      const m = /^\s*(?:"?([^"<]*)"?\s*)?<([^>]+)>\s*$/.exec(part);
      if (m) out.push({ name: m[1]?.trim() || undefined, address: m[2]!.trim() });
      else if (part.trim()) out.push({ address: part.trim() });
    }
  }
  return out;
};
const recip = (v: AddrInput) => toList(v).map((a) => ({ emailAddress: a.name ? { name: a.name, address: a.address } : { address: a.address } }));

const promisify = <T>(fn: (cb: (err: Error | null, v: T) => void) => void) =>
  new Promise<T>((resolve, reject) => fn((err, v) => (err ? reject(err) : resolve(v))));

/**
 * nodemailer transport that sends through Microsoft Graph instead of SMTP:
 * small mail as MIME to /sendMail, big mail as a draft + upload sessions + /send. Honours 429 Retry-After.
 * Usage: nodemailer.createTransport(new GraphTransport({...}))
 */
export class GraphTransport {
  readonly name = 'm365-graph';
  readonly version = '0.1.0';
  private readonly provider: EntraTokenProvider;
  private readonly host: string;
  private readonly fetch: typeof fetch;
  private readonly sleep: (ms: number) => Promise<void>;

  constructor(private readonly opts: GraphTransportOptions) {
    if (opts.provider) {
      if (opts.provider.scope !== GRAPH_SCOPE) throw new TypeError(`GraphTransport: provider scope must be ${GRAPH_SCOPE}`);
      this.provider = opts.provider;
    } else if (opts.credentials) this.provider = new EntraTokenProvider({ ...opts.credentials, scope: GRAPH_SCOPE });
    else throw new TypeError('GraphTransport: pass provider or credentials');
    this.host = (opts.graphHost ?? 'https://graph.microsoft.com').replace(/\/+$/, '');
    this.fetch = opts.fetch ?? globalThis.fetch.bind(globalThis);
    this.sleep = opts.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
  }

  send(mail: MailLike, done: (err: Error | null, info?: unknown) => void): void {
    this.deliver(mail).then(
      (info) => done(null, info),
      (err: Error) => done(err),
    );
  }

  async deliver(mail: MailLike): Promise<{ envelope: { from: string; to: string[] }; messageId: string; response: string; path: 'mime' | 'draft' }> {
    const envelope = mail.message.getEnvelope();
    const messageId = mail.message.messageId();
    const mailbox = encodeURIComponent(this.opts.mailbox ?? envelope.from);
    const data = await promisify<NormalizedMail>((cb) => mail.normalize(cb));
    const atts = (data.attachments ?? []).map((a) => ({ ...a, bytes: Buffer.from(a.content ?? '', a.encoding === 'base64' ? 'base64' : ((a.encoding as BufferEncoding | undefined) ?? 'utf8')) }));
    const hasLarge = atts.some((a) => a.bytes.length >= LARGE_ATTACHMENT);
    if (!hasLarge) {
      const raw = await promisify<Buffer>((cb) => mail.message.build(cb));
      const b64 = raw.toString('base64');
      if (b64.length <= SENDMAIL_LIMIT) {
        await this.call('POST', `/v1.0/users/${mailbox}/sendMail`, b64, 'text/plain');
        return { envelope, messageId, response: '202 Accepted (sendMail MIME)', path: 'mime' };
      }
    }
    const message = {
      subject: data.subject ?? '',
      body: data.html ? { contentType: 'HTML', content: data.html } : { contentType: 'Text', content: data.text ?? '' },
      ...(data.from ? { from: recip(data.from)[0] } : {}),
      toRecipients: recip(data.to),
      ccRecipients: recip(data.cc),
      bccRecipients: recip(data.bcc),
      replyTo: recip(data.replyTo),
      internetMessageId: messageId,
    };
    const draft = (await this.call('POST', `/v1.0/users/${mailbox}/messages`, JSON.stringify(message), 'application/json')) as { id: string };
    const base = `/v1.0/users/${mailbox}/messages/${encodeURIComponent(draft.id)}/attachments`;
    for (const a of atts) {
      const name = a.filename ?? 'attachment';
      if (a.bytes.length < LARGE_ATTACHMENT) {
        await this.call('POST', base, JSON.stringify({ '@odata.type': '#microsoft.graph.fileAttachment', name, contentType: a.contentType, contentBytes: a.bytes.toString('base64'), ...(a.cid ? { contentId: a.cid, isInline: true } : {}) }), 'application/json');
        continue;
      }
      const sess = (await this.call('POST', `${base}/createUploadSession`, JSON.stringify({ AttachmentItem: { attachmentType: 'file', name, size: a.bytes.length, contentType: a.contentType, ...(a.cid ? { contentId: a.cid, isInline: true } : {}) } }), 'application/json')) as { uploadUrl: string };
      for (let off = 0; off < a.bytes.length; off += CHUNK) {
        const chunk = a.bytes.subarray(off, Math.min(off + CHUNK, a.bytes.length));
        // The upload URL carries its own auth; Graph refuses a bearer token here.
        await this.raw('PUT', sess.uploadUrl, chunk, { 'content-type': 'application/octet-stream', 'content-range': `bytes ${off}-${off + chunk.length - 1}/${a.bytes.length}` });
      }
    }
    await this.call('POST', `/v1.0/users/${mailbox}/messages/${encodeURIComponent(draft.id)}/send`, '', undefined);
    return { envelope, messageId, response: '202 Accepted (draft + send)', path: 'draft' };
  }

  private async call(method: string, path: string, body: string, ctype: string | undefined): Promise<unknown> {
    let rejected: string | undefined;
    for (let authTry = 0; ; authTry++) {
      const t = await this.provider.getToken(rejected ? { rejected } : {});
      try {
        return await this.raw(method, this.host + path, body, { authorization: `Bearer ${t.token}`, ...(ctype ? { 'content-type': ctype } : {}) });
      } catch (e) {
        if (e instanceof GraphSendError && e.status === 401 && authTry === 0) {
          rejected = t.token;
          continue;
        }
        throw e;
      }
    }
  }

  private async raw(method: string, url: string, body: string | Buffer, headers: Record<string, string>): Promise<unknown> {
    const maxRetries = this.opts.maxRetries ?? 4;
    for (let attempt = 0; ; attempt++) {
      const res = await this.fetch(url, { method, headers, body: body.length ? (typeof body === "string" ? body : new Uint8Array(body)) : undefined });
      const text = await res.text();
      if (res.ok) return text ? (JSON.parse(text) as unknown) : null;
      let code: string | null = null;
      let msg = text.slice(0, 300);
      try {
        const j = JSON.parse(text) as { error?: { code?: string; message?: string } };
        code = j.error?.code ?? null;
        msg = j.error?.message ?? msg;
      } catch {
        /* keep text */
      }
      const retryable = res.status === 429 || res.status === 503 || res.status === 504;
      if (retryable && attempt < maxRetries) {
        const ra = res.headers.get('retry-after');
        const secs = ra !== null && /^\d+$/.test(ra.trim()) ? Number(ra) : 2 ** attempt;
        const wait = secs * 1000;
        if (wait > (this.opts.maxRetryWaitMs ?? 120_000)) throw new GraphSendError(`Graph ${res.status} ${code ?? ''}: Retry-After ${secs}s is over the wait cap`, res.status, code);
        await this.sleep(wait);
        continue;
      }
      throw new GraphSendError(`Graph ${method} ${new URL(url).pathname} failed: ${res.status} ${code ?? ''} ${msg}`.trim(), res.status, code);
    }
  }
}
