import { connect, type Socket } from 'node:net';
import { afterEach, describe, expect, it } from 'vitest';
import type { Stubs } from '../src/stub/index.js';
import { basicAuthTransport, msg, stubs } from './helpers.js';

let s: Stubs;
afterEach(async () => s?.close());

describe('unmodified nodemailer with user + password (what breaks at the cutover)', () => {
  it.each([
    ['disabled-tenant', 'SmtpClientAuthentication is disabled for the Tenant'],
    ['disabled-mailbox', 'SmtpClientAuthentication is disabled for the Mailbox'],
    ['disabled-basic', 'basic authentication is disabled'],
  ] as const)('policy %s -> 535 5.7.139', async (policy, text) => {
    s = await stubs({ basicAuth: policy });
    const err = await basicAuthTransport(s).sendMail(msg()).catch((e: Error & { responseCode?: number; response?: string }) => e);
    expect(err).toBeInstanceOf(Error);
    const e = err as Error & { responseCode?: number; response?: string; code?: string };
    expect(e.code).toBe('EAUTH');
    expect(e.responseCode).toBe(535);
    expect(e.response).toContain('5.7.139');
    expect(e.response).toContain(text);
    expect(s.tenant.outbox).toHaveLength(0);
  });

  it('same code delivers while the mailbox still accepts Basic auth (control: the stub is not just failing)', async () => {
    s = await stubs({ basicAuth: 'enabled' });
    const info = await basicAuthTransport(s).sendMail(msg());
    expect(info.response).toMatch(/^250 2\.0\.0 OK/);
    expect(s.tenant.outbox[0]).toMatchObject({ via: 'smtp', authMethod: 'LOGIN', from: 'contact@example.test' });
  });

  it('a wrong password is 5.7.3, not 5.7.139', async () => {
    s = await stubs({ basicAuth: 'disabled-tenant' });
    const e = (await basicAuthTransport(s, undefined, 'nope').sendMail(msg()).catch((x: unknown) => x)) as { response?: string };
    expect(e.response).toMatch(/^535 5\.7\.3 /);
  });
});

/** Talks raw SMTP to check protocol details nodemailer hides. */
async function dialog(port: number, lines: string[]): Promise<string[]> {
  const sock: Socket = connect(port, '127.0.0.1');
  let buf = '';
  sock.on('data', (d) => (buf += d.toString()));
  const waitFor = async (n: number) => {
    for (let i = 0; i < 200 && buf.split('\r\n').filter((l) => /^\d{3} /.test(l)).length < n; i++) await new Promise((r) => setTimeout(r, 5));
  };
  await waitFor(1);
  let expected = 1;
  for (const l of lines) {
    sock.write(l + '\r\n');
    await waitFor(++expected);
  }
  sock.destroy();
  return buf.split('\r\n').filter(Boolean);
}

describe('protocol details of the smtp.office365.com model', () => {
  it('does not offer AUTH before STARTTLS and refuses it', async () => {
    s = await stubs();
    const out = await dialog(s.smtpPort, ['EHLO app.local', 'AUTH LOGIN']);
    expect(out.some((l) => l.includes('STARTTLS'))).toBe(true);
    expect(out.some((l) => l.includes('AUTH '))).toBe(false);
    expect(out.at(-1)).toMatch(/^504 5\.7\.4/);
  });

  it('refuses MAIL FROM without auth with 530 5.7.57', async () => {
    s = await stubs();
    const out = await dialog(s.smtpPort, ['EHLO app.local', 'MAIL FROM:<contact@example.test>']);
    expect(out.at(-1)).toMatch(/^530 5\.7\.57/);
  });
});
