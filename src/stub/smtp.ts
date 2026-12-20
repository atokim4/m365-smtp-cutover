import { randomUUID } from 'node:crypto';
import { createServer, type AddressInfo, type Server, type Socket } from 'node:net';
import { TLSSocket, createSecureContext, type SecureContext } from 'node:tls';
import { verifyJwt } from './jwt.js';
import { BASIC_AUTH_REPLIES, OUTLOOK_RESOURCE, type Tenant } from './tenant.js';

const HOST = 'stub-smtp.outlook.test';
const MAX_LINE = 4096;
const MAX_MESSAGE = 35 * 1024 * 1024;

export interface SmtpStubOptions {
  port?: number;
  /** PEM key + cert for STARTTLS. */
  tls: { key: string; cert: string };
  /** Real smtp.office365.com refuses AUTH before STARTTLS. Kept on by default. */
  requireTls?: boolean;
}

export interface SmtpStub {
  port: number;
  server: Server;
  close(): Promise<void>;
}

type Phase =
  | { kind: 'command' }
  | { kind: 'login-user' }
  | { kind: 'login-pass'; user: string }
  | { kind: 'xoauth2-response' }
  | { kind: 'data'; lines: string[]; size: number };

/** XOAUTH2 initial response: base64("user=" user ^A "auth=Bearer " token ^A ^A). */
export function parseXoauth2(b64: string): { user: string; token: string } | null {
  const s = Buffer.from(b64, 'base64').toString('utf8');
  const fields = s.split('\x01').filter(Boolean);
  const user = fields.find((f) => f.startsWith('user='))?.slice(5);
  const auth = fields.find((f) => f.startsWith('auth='))?.slice(5);
  const m = auth ? /^Bearer\s+(.+)$/i.exec(auth) : null;
  if (!user || !m) return null;
  return { user, token: m[1]! };
}

/** Address in the From: header (unfolded), or null when there is none. */
export function headerFrom(lines: string[]): string | null {
  let value: string | null = null;
  for (const line of lines) {
    if (line === '') break;
    if (value !== null && /^[ \t]/.test(line)) {
      value += ' ' + line.trim();
      continue;
    }
    if (value !== null) break;
    const m = /^From:\s*(.*)$/i.exec(line);
    if (m) value = m[1]!;
  }
  if (value === null) return null;
  const angle = /<([^>]+)>/.exec(value);
  return (angle ? angle[1]! : value).trim();
}

const addrOf = (arg: string): string | null => {
  const m = /^<([^>]*)>/.exec(arg.trim());
  return m ? m[1]! : null;
};

class Session {
  private buf = '';
  private tls = false;
  private ehlo = false;
  private authUser: string | null = null;
  private authMethod: 'LOGIN' | 'XOAUTH2' | null = null;
  private from: string | null = null;
  private rcpt: string[] = [];
  private phase: Phase = { kind: 'command' };
  private closed = false;

  constructor(
    private sock: Socket | TLSSocket,
    private readonly tenant: Tenant,
    private readonly ctx: SecureContext,
    private readonly requireTls: boolean,
  ) {
    this.attach();
    this.reply('220 ' + HOST + ' Microsoft ESMTP MAIL Service ready (protocol stub)');
  }

  private attach(): void {
    this.sock.on('data', (d: Buffer) => this.onData(d));
    this.sock.on('error', () => this.sock.destroy());
    this.sock.on('close', () => (this.closed = true));
  }

  private reply(line: string): void {
    if (!this.closed) this.sock.write(line + '\r\n');
  }

  private onData(d: Buffer): void {
    this.buf += d.toString('latin1');
    let idx: number;
    while ((idx = this.buf.indexOf('\r\n')) >= 0) {
      const line = this.buf.slice(0, idx);
      this.buf = this.buf.slice(idx + 2);
      const upgraded = this.onLine(line);
      if (upgraded) return;
    }
    if (this.buf.length > MAX_LINE && this.phase.kind !== 'data') {
      this.reply('500 5.5.6 Line too long');
      this.buf = '';
    }
  }

  /** Returns true when the socket was handed over to TLS (pending plaintext must be dropped). */
  private onLine(line: string): boolean {
    const p = this.phase;
    switch (p.kind) {
      case 'data':
        return this.onDataLine(p, line);
      case 'login-user':
        if (line === '*') return this.abortAuth();
        this.phase = { kind: 'login-pass', user: Buffer.from(line, 'base64').toString('utf8') };
        this.reply('334 UGFzc3dvcmQ6');
        return false;
      case 'login-pass':
        if (line === '*') return this.abortAuth();
        this.phase = { kind: 'command' };
        this.finishLogin(p.user, Buffer.from(line, 'base64').toString('utf8'));
        return false;
      case 'xoauth2-response':
        if (line === '*') return this.abortAuth();
        this.phase = { kind: 'command' };
        this.finishXoauth2(line);
        return false;
      case 'command':
        return this.onCommand(line);
    }
  }

  private abortAuth(): boolean {
    this.phase = { kind: 'command' };
    this.reply('501 5.0.0 Authentication canceled');
    return false;
  }

  private onCommand(line: string): boolean {
    const sp = line.indexOf(' ');
    const verb = (sp < 0 ? line : line.slice(0, sp)).toUpperCase();
    const arg = sp < 0 ? '' : line.slice(sp + 1);
    switch (verb) {
      case 'EHLO':
      case 'HELO': {
        this.ehlo = true;
        this.resetTx();
        if (verb === 'HELO') {
          this.reply(`250 ${HOST} Hello`);
          return false;
        }
        const ext = ['SIZE 37748736', 'PIPELINING', 'DSN', 'ENHANCEDSTATUSCODES'];
        if (!this.tls) ext.push('STARTTLS');
        if (this.tls || !this.requireTls) ext.push('AUTH LOGIN XOAUTH2');
        ext.push('8BITMIME', 'BINARYMIME', 'CHUNKING', 'SMTPUTF8');
        this.reply(`250-${HOST} Hello [127.0.0.1]`);
        ext.forEach((e, i) => this.reply(`${i === ext.length - 1 ? '250 ' : '250-'}${e}`));
        return false;
      }
      case 'STARTTLS': {
        if (this.tls) {
          this.reply('503 5.5.1 TLS already active');
          return false;
        }
        this.reply('220 2.0.0 SMTP server ready');
        const plain = this.sock as Socket;
        plain.removeAllListeners('data');
        const secure = new TLSSocket(plain, { isServer: true, secureContext: this.ctx });
        this.sock = secure;
        this.tls = true;
        this.ehlo = false;
        this.authUser = null;
        this.buf = '';
        this.resetTx();
        this.attach();
        return true;
      }
      case 'AUTH':
        this.onAuth(arg);
        return false;
      case 'MAIL': {
        if (!this.ehlo) return this.bad('503 5.5.2 Send hello first');
        if (!this.authUser) return this.bad('530 5.7.57 Client not authenticated to send mail. [protocol stub]');
        const a = /^FROM:\s*(.*)$/i.exec(arg);
        const addr = a ? addrOf(a[1]!) : null;
        if (addr === null) return this.bad('501 5.5.4 Invalid arguments');
        this.from = addr;
        this.rcpt = [];
        this.reply('250 2.1.0 Sender OK');
        return false;
      }
      case 'RCPT': {
        if (this.from === null) return this.bad('503 5.5.1 Need MAIL command');
        const a = /^TO:\s*(.*)$/i.exec(arg);
        const addr = a ? addrOf(a[1]!) : null;
        if (!addr) return this.bad('501 5.5.4 Invalid arguments');
        this.rcpt.push(addr);
        this.reply('250 2.1.5 Recipient OK');
        return false;
      }
      case 'DATA':
        if (!this.rcpt.length) return this.bad('503 5.5.1 Need RCPT command');
        this.phase = { kind: 'data', lines: [], size: 0 };
        this.reply('354 Start mail input; end with <CRLF>.<CRLF>');
        return false;
      case 'RSET':
        this.resetTx();
        this.reply('250 2.0.0 Resetting');
        return false;
      case 'NOOP':
        this.reply('250 2.0.0 OK');
        return false;
      case 'QUIT':
        this.reply('221 2.0.0 Service closing transmission channel');
        this.sock.end();
        return false;
      default:
        this.reply('500 5.3.3 Unrecognized command');
        return false;
    }
  }

  private bad(line: string): false {
    this.reply(line);
    return false;
  }

  private resetTx(): void {
    this.from = null;
    this.rcpt = [];
  }

  private onAuth(arg: string): void {
    const [mech = '', initial] = arg.split(/\s+/, 2);
    if (!this.ehlo) {
      this.reply('503 5.5.2 Send hello first');
      return;
    }
    if (this.requireTls && !this.tls) {
      this.reply('504 5.7.4 Unrecognized authentication type');
      return;
    }
    if (this.authUser) {
      this.reply('503 5.5.1 Already authenticated');
      return;
    }
    this.tenant.counters.smtpAuthAttempts++;
    switch (mech.toUpperCase()) {
      case 'LOGIN':
        if (initial) {
          this.phase = { kind: 'login-pass', user: Buffer.from(initial, 'base64').toString('utf8') };
          this.reply('334 UGFzc3dvcmQ6');
        } else {
          this.phase = { kind: 'login-user' };
          this.reply('334 VXNlcm5hbWU6');
        }
        return;
      case 'XOAUTH2':
        if (initial) this.finishXoauth2(initial);
        else {
          this.phase = { kind: 'xoauth2-response' };
          this.reply('334 ');
        }
        return;
      default:
        // smtp.office365.com advertises only LOGIN and XOAUTH2; PLAIN and CRAM-MD5 are refused.
        this.reply('504 5.7.4 Unrecognized authentication type');
    }
  }

  private finishLogin(user: string, pass: string): void {
    const mb = this.tenant.mailbox(user);
    const policy = this.tenant.basicAuth;
    if (!mb || mb.password === undefined || mb.password !== pass) {
      this.reply('535 5.7.3 Authentication unsuccessful [protocol stub]');
      return;
    }
    if (policy !== 'enabled') {
      this.reply(BASIC_AUTH_REPLIES[policy]);
      return;
    }
    this.authUser = mb.address;
    this.authMethod = 'LOGIN';
    this.reply('235 2.7.0 Authentication successful');
  }

  private finishXoauth2(b64: string): void {
    const parsed = parseXoauth2(b64);
    const fail = () => this.reply('535 5.7.3 Authentication unsuccessful [protocol stub]');
    if (!parsed) return fail();
    const v = verifyJwt(parsed.token, this.tenant.signingKey, this.tenant.nowSec());
    if (!v.ok) return fail();
    const c = v.claims;
    const mb = this.tenant.mailbox(parsed.user);
    if (c.aud !== OUTLOOK_RESOURCE || c.tid !== this.tenant.tenantId) return fail();
    if (!c.roles.includes('SMTP.SendAsApp')) return fail();
    if (!mb || !mb.sendAsApps.includes(c.appid)) return fail();
    this.authUser = mb.address;
    this.authMethod = 'XOAUTH2';
    this.reply('235 2.7.0 Authentication successful');
  }

  private onDataLine(p: Extract<Phase, { kind: 'data' }>, line: string): boolean {
    if (line === '.') {
      this.phase = { kind: 'command' };
      const from = this.from ?? '';
      const authUser = this.authUser ?? '';
      if (p.size > MAX_MESSAGE) {
        this.reply('552 5.3.4 Message size exceeds fixed maximum message size');
      } else if ([from, headerFrom(p.lines) ?? from].some((a) => a.toLowerCase() !== authUser.toLowerCase())) {
        // Exchange checks the From header as well as the envelope sender (MAIL FROM).
        const denied = from.toLowerCase() !== authUser.toLowerCase() ? from : (headerFrom(p.lines) ?? from);
        this.reply(
          `554 5.2.252 SendAsDenied; ${authUser} not allowed to send as ${denied}; STOREDRV.Submission.Exception:SendAsDeniedException.MapiExceptionSendAsDenied (protocol stub)`,
        );
      } else {
        const id = randomUUID();
        this.tenant.outbox.push({
          via: 'smtp',
          authMethod: this.authMethod ?? 'LOGIN',
          mailbox: authUser,
          from,
          to: [...this.rcpt],
          raw: p.lines.join('\r\n'),
          attachments: [],
        });
        this.reply(`250 2.0.0 OK <${id}@${HOST}> [Hostname=${HOST}]`);
      }
      this.resetTx();
      return false;
    }
    const unstuffed = line.startsWith('..') ? line.slice(1) : line;
    p.size += unstuffed.length + 2;
    if (p.size <= MAX_MESSAGE) p.lines.push(unstuffed);
    return false;
  }
}

/** Plain-TCP SMTP submission stub with STARTTLS, modelled on smtp.office365.com:587. */
export async function startSmtpStub(tenant: Tenant, opts: SmtpStubOptions): Promise<SmtpStub> {
  const ctx = createSecureContext({ key: opts.tls.key, cert: opts.tls.cert });
  const sockets = new Set<Socket>();
  const server = createServer((sock) => {
    sockets.add(sock);
    sock.on('close', () => sockets.delete(sock));
    new Session(sock, tenant, ctx, opts.requireTls ?? true);
  });
  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(opts.port ?? 0, '127.0.0.1', () => resolve());
  });
  return {
    port: (server.address() as AddressInfo).port,
    server,
    close: () =>
      new Promise<void>((resolve) => {
        for (const s of sockets) s.destroy();
        server.close(() => resolve());
      }),
  };
}
