import { randomUUID } from 'node:crypto';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { BodyTooLarge, listen, readBody, sendJson, type Listening } from './http.js';
import { verifyJwt } from './jwt.js';
import { GRAPH_RESOURCE, type Tenant } from './tenant.js';

/** Graph sendMail request size limit (stub models the documented 4 MB cap on the whole request). */
export const SENDMAIL_MAX_BYTES = 4 * 1024 * 1024;
/** Attachments of 3 MB and more must go through an upload session. */
export const INLINE_ATTACHMENT_MAX_BYTES = 3 * 1024 * 1024;
const UPLOAD_CHUNK_MAX = 4 * 1024 * 1024;

interface Draft {
  id: string;
  mailbox: string;
  message: GraphMessage;
  attachments: { name: string; size: number; via: 'inline' | 'upload-session' }[];
}

interface Upload {
  draft: Draft;
  name: string;
  size: number;
  received: number;
  expiresAt: number;
}

interface GraphRecipient {
  emailAddress?: { address?: string };
}
interface GraphMessage {
  subject?: string;
  from?: GraphRecipient;
  toRecipients?: GraphRecipient[];
  ccRecipients?: GraphRecipient[];
  bccRecipients?: GraphRecipient[];
  attachments?: { '@odata.type'?: string; name?: string; contentBytes?: string }[];
}

const gErr = (res: ServerResponse, status: number, code: string, message: string, headers: Record<string, string> = {}) =>
  sendJson(res, status, { error: { code, message, innerError: { 'request-id': randomUUID(), date: new Date().toISOString() } } }, headers);

const recipients = (m: GraphMessage): string[] =>
  [...(m.toRecipients ?? []), ...(m.ccRecipients ?? []), ...(m.bccRecipients ?? [])]
    .map((r) => r.emailAddress?.address ?? '')
    .filter(Boolean);

/** Pulls the envelope out of a MIME message (enough for the stub's outbox). */
function mimeHeaders(raw: string): { from: string; to: string[] } {
  const head = raw.split(/\r?\n\r?\n/, 1)[0] ?? '';
  const unfolded = head.replace(/\r?\n[ \t]+/g, ' ');
  const get = (name: string) => new RegExp(`^${name}:\\s*(.*)$`, 'im').exec(unfolded)?.[1] ?? '';
  const emails = (v: string) => [...v.matchAll(/[^\s<>,"]+@[^\s<>,"]+/g)].map((m) => m[0]);
  return { from: emails(get('From'))[0] ?? '', to: [...emails(get('To')), ...emails(get('Cc'))] };
}

export interface GraphStub extends Listening {
  /** The next `count` authenticated requests get 429 with this Retry-After (seconds). */
  throttleNext(count: number, retryAfterSec: number): void;
}

export async function startGraphStub(tenant: Tenant, port = 0): Promise<GraphStub> {
  const drafts = new Map<string, Draft>();
  const uploads = new Map<string, Upload>();
  let throttle = { count: 0, retryAfter: 1 };
  let baseUrl = '';

  const auth = (req: IncomingMessage, res: ServerResponse): { appid: string } | null => {
    const m = /^Bearer (.+)$/.exec(req.headers.authorization ?? '');
    if (!m) {
      gErr(res, 401, 'InvalidAuthenticationToken', 'Access token is empty.');
      return null;
    }
    const v = verifyJwt(m[1]!, tenant.signingKey, tenant.nowSec());
    if (!v.ok) {
      gErr(res, 401, 'InvalidAuthenticationToken', v.reason === 'expired' ? 'Lifetime validation failed, the token is expired.' : 'Access token validation failure. Invalid audience.');
      return null;
    }
    if (v.claims.aud !== GRAPH_RESOURCE) {
      gErr(res, 401, 'InvalidAuthenticationToken', 'Access token validation failure. Invalid audience.');
      return null;
    }
    if (!v.claims.roles.includes('Mail.Send')) {
      gErr(res, 403, 'ErrorAccessDenied', 'Access is denied. Check credentials and try again.');
      return null;
    }
    if (throttle.count > 0) {
      throttle.count--;
      tenant.counters.throttled++;
      gErr(res, 429, 'ApplicationThrottled', 'Application is over its MailboxConcurrency limit.', { 'retry-after': String(throttle.retryAfter) });
      return null;
    }
    return { appid: v.claims.appid };
  };

  const mailboxFor = (res: ServerResponse, id: string) => {
    const mb = tenant.mailbox(decodeURIComponent(id));
    if (!mb) gErr(res, 404, 'ErrorInvalidUser', `The requested user '${decodeURIComponent(id)}' is invalid.`);
    return mb;
  };

  const handler = async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    const url = new URL(req.url ?? '/', 'http://stub');
    const path = url.pathname;
    tenant.counters.graphRequests++;

    // Upload session PUTs are pre-authenticated by the URL; Graph rejects an Authorization header here.
    const up = /^\/upload\/([0-9a-f-]+)$/.exec(path);
    if (up && req.method === 'PUT') {
      const sess = uploads.get(up[1]!);
      if (!sess || tenant.clock.now() > sess.expiresAt) return gErr(res, 404, 'ErrorItemNotFound', 'Upload session not found or expired.');
      if (req.headers.authorization) return gErr(res, 401, 'InvalidAuthenticationToken', 'Do not send an Authorization header to an upload URL.');
      const range = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(String(req.headers['content-range'] ?? ''));
      const body = await readBody(req, UPLOAD_CHUNK_MAX + 1);
      if (!range) return gErr(res, 400, 'InvalidRequest', 'Content-Range header is required.');
      const [start, end, total] = [Number(range[1]), Number(range[2]), Number(range[3])];
      if (total !== sess.size || start !== sess.received || end - start + 1 !== body.length || body.length > UPLOAD_CHUNK_MAX)
        return gErr(res, 416, 'InvalidRange', `Expected range ${sess.received}- of ${sess.size}.`);
      sess.received = end + 1;
      if (sess.received < sess.size) return sendJson(res, 200, { expirationDateTime: new Date(sess.expiresAt).toISOString(), nextExpectedRanges: [`${sess.received}-`] });
      uploads.delete(up[1]!);
      sess.draft.attachments.push({ name: sess.name, size: sess.size, via: 'upload-session' });
      res.writeHead(201, { location: `${baseUrl}/v1.0/users/${sess.draft.mailbox}/messages/${sess.draft.id}/attachments/${randomUUID()}` });
      res.end();
      return;
    }

    const m = /^\/v1\.0\/users\/([^/]+)\/(sendMail|messages)(?:\/([^/]+)(?:\/(send|attachments)(?:\/(createUploadSession))?)?)?$/.exec(path);
    if (!m || req.method !== 'POST') return gErr(res, 404, 'UnknownError', `Stub has no route for ${req.method} ${path}`);
    const who = auth(req, res);
    if (!who) {
      req.resume();
      return;
    }
    const mb = mailboxFor(res, m[1]!);
    if (!mb) return;
    const [, , kind, msgId, sub, upload] = m;

    let body: Buffer;
    try {
      body = await readBody(req, kind === 'sendMail' ? SENDMAIL_MAX_BYTES : 40 * 1024 * 1024);
    } catch (e) {
      if (e instanceof BodyTooLarge) {
        return gErr(res, 413, 'RequestBodyTooLarge', 'The maximum request length supported is 4MB.');
      }
      throw e;
    }
    const ctype = (req.headers['content-type'] ?? '').split(';')[0]!.trim().toLowerCase();

    if (kind === 'sendMail') {
      if (ctype === 'text/plain') {
        const raw = Buffer.from(body.toString('latin1').trim(), 'base64').toString('latin1');
        const hdr = mimeHeaders(raw);
        if (!hdr.to.length) return gErr(res, 400, 'ErrorMimeContentInvalidBase64String', 'Invalid base64 string for MIME content.');
        tenant.outbox.push({ via: 'graph', authMethod: 'graph-sendMail', mailbox: mb.address, from: hdr.from || mb.address, to: hdr.to, raw, attachments: [] });
        res.writeHead(202);
        res.end();
        return;
      }
      if (ctype !== 'application/json') return gErr(res, 415, 'UnsupportedMediaType', 'Content-Type must be application/json or text/plain.');
      const parsed = JSON.parse(body.toString('utf8')) as { message?: GraphMessage };
      if (!parsed.message || !recipients(parsed.message).length) return gErr(res, 400, 'ErrorInvalidRecipients', 'At least one recipient is not valid.');
      const atts = (parsed.message.attachments ?? []).map((a) => ({ name: a.name ?? '', size: Buffer.from(a.contentBytes ?? '', 'base64').length, via: 'inline' as const }));
      tenant.outbox.push({
        via: 'graph',
        authMethod: 'graph-sendMail',
        mailbox: mb.address,
        from: parsed.message.from?.emailAddress?.address ?? mb.address,
        to: recipients(parsed.message),
        raw: body.toString('utf8'),
        attachments: atts,
      });
      res.writeHead(202);
      res.end();
      return;
    }

    // /messages: create draft, add attachment, upload session, send
    if (!msgId) {
      const message = JSON.parse(body.toString('utf8') || '{}') as GraphMessage;
      const draft: Draft = { id: randomUUID(), mailbox: mb.address, message, attachments: [] };
      for (const a of message.attachments ?? []) draft.attachments.push({ name: a.name ?? '', size: Buffer.from(a.contentBytes ?? '', 'base64').length, via: 'inline' });
      drafts.set(draft.id, draft);
      return sendJson(res, 201, { id: draft.id, isDraft: true });
    }
    const draft = drafts.get(msgId);
    if (!draft || draft.mailbox !== mb.address) return gErr(res, 404, 'ErrorItemNotFound', 'The specified object was not found in the store.');
    if (sub === 'attachments' && upload) {
      const item = (JSON.parse(body.toString('utf8') || '{}') as { AttachmentItem?: { attachmentType?: string; name?: string; size?: number } }).AttachmentItem;
      if (!item || item.attachmentType !== 'file' || !item.name || !Number.isInteger(item.size) || (item.size ?? 0) <= 0)
        return gErr(res, 400, 'ErrorInvalidRequest', 'AttachmentItem with attachmentType, name and size is required.');
      if ((item.size ?? 0) > 150 * 1024 * 1024) return gErr(res, 400, 'ErrorAttachmentSizeLimitExceeded', 'Attachment is over 150 MB.');
      const id = randomUUID();
      const expiresAt = tenant.clock.now() + 15 * 60 * 1000;
      uploads.set(id, { draft, name: item.name, size: item.size!, received: 0, expiresAt });
      return sendJson(res, 201, { uploadUrl: `${baseUrl}/upload/${id}`, expirationDateTime: new Date(expiresAt).toISOString(), nextExpectedRanges: ['0-'] });
    }
    if (sub === 'attachments') {
      const a = JSON.parse(body.toString('utf8')) as { name?: string; contentBytes?: string };
      const size = Buffer.from(a.contentBytes ?? '', 'base64').length;
      if (size >= INLINE_ATTACHMENT_MAX_BYTES) return gErr(res, 413, 'ErrorAttachmentSizeLimitExceeded', 'Use an upload session for attachments of 3 MB or more.');
      draft.attachments.push({ name: a.name ?? '', size, via: 'inline' });
      return sendJson(res, 201, { id: randomUUID() });
    }
    if (sub === 'send') {
      if (!recipients(draft.message).length) return gErr(res, 400, 'ErrorInvalidRecipients', 'At least one recipient is not valid.');
      drafts.delete(draft.id);
      tenant.outbox.push({
        via: 'graph',
        authMethod: 'graph-draft',
        mailbox: mb.address,
        from: draft.message.from?.emailAddress?.address ?? mb.address,
        to: recipients(draft.message),
        raw: JSON.stringify(draft.message),
        attachments: draft.attachments,
      });
      res.writeHead(202);
      res.end();
      return;
    }
    return gErr(res, 404, 'UnknownError', 'unsupported');
  };

  const l = await listen(handler, port);
  baseUrl = l.url;
  return {
    ...l,
    throttleNext(count: number, retryAfterSec: number) {
      throttle = { count, retryAfter: retryAfterSec };
    },
  };
}
