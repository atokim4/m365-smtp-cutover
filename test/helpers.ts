import nodemailer from 'nodemailer';
import { SAMPLE, sampleTenantOptions, startStubs, type Stubs, type TenantOptions } from '../src/stub/index.js';

export { SAMPLE };

export async function stubs(overrides: Partial<TenantOptions> = {}): Promise<Stubs> {
  return startStubs(sampleTenantOptions(overrides));
}

/** TLS options that trust the stub's self-signed certificate (no verification switched off). */
export const tlsFor = (s: Stubs) => ({ ca: s.tlsCert, servername: 'localhost' });

/** What most existing apps do today: host smtp.office365.com, port 587, user + password. */
export function basicAuthTransport(s: Stubs, user: string = SAMPLE.mailbox, pass: string = SAMPLE.password) {
  return nodemailer.createTransport({ host: '127.0.0.1', port: s.smtpPort, secure: false, requireTLS: true, auth: { user, pass }, tls: tlsFor(s) });
}

export const msg = (from: string = SAMPLE.mailbox, extra: Record<string, unknown> = {}) => ({
  from,
  to: 'customer@example.org',
  subject: 'Your invoice',
  text: 'Hello from the contact form',
  ...extra,
});
