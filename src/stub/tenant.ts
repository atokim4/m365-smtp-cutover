import { randomBytes } from 'node:crypto';
import { systemClock, type Clock } from './clock.js';

export const OUTLOOK_RESOURCE = 'https://outlook.office365.com';
export const GRAPH_RESOURCE = 'https://graph.microsoft.com';

/**
 * How the tenant answers AUTH LOGIN with a correct password.
 * The three `disabled-*` values reproduce the 535 5.7.139 texts users report (see SOURCES.md S2).
 * `enabled` models a mailbox that still accepts Basic auth (before the rollout, or exempted via aka.ms/SMTPBasicAuthDiag
 * until March 31, 2027; see SOURCES.md S5).
 */
export type BasicAuthPolicy = 'disabled-tenant' | 'disabled-mailbox' | 'disabled-basic' | 'enabled';

export const BASIC_AUTH_REPLIES: Record<Exclude<BasicAuthPolicy, 'enabled'>, string> = {
  'disabled-tenant':
    '535 5.7.139 Authentication unsuccessful, SmtpClientAuthentication is disabled for the Tenant. Visit https://aka.ms/smtp_auth_disabled for more information.',
  'disabled-mailbox':
    '535 5.7.139 Authentication unsuccessful, SmtpClientAuthentication is disabled for the Mailbox. Visit https://aka.ms/smtp_auth_disabled for more information.',
  'disabled-basic': '535 5.7.139 Authentication unsuccessful, basic authentication is disabled.',
};

export interface AppRegistration {
  clientId: string;
  /** Currently valid client secrets. Rotating replaces the set. */
  secrets: string[];
  /** Application permissions with admin consent, per resource. */
  roles: { outlook: string[]; graph: string[] };
}

export interface Mailbox {
  address: string;
  /** Only used when basic auth is allowed. */
  password?: string;
  /** Apps (client ids) that Exchange lets send as this mailbox (Add-MailboxPermission / service principal). */
  sendAsApps: string[];
}

export interface TenantOptions {
  tenantId?: string;
  apps?: AppRegistration[];
  mailboxes?: Mailbox[];
  basicAuth?: BasicAuthPolicy;
  tokenLifetimeSec?: number;
  clock?: Clock;
}

export interface SentMessage {
  via: 'smtp' | 'graph';
  authMethod: 'LOGIN' | 'XOAUTH2' | 'graph-sendMail' | 'graph-draft';
  mailbox: string;
  from: string;
  to: string[];
  /** Raw RFC 5322 data for SMTP and MIME sendMail, JSON for Graph JSON messages. */
  raw: string;
  attachments: { name: string; size: number; via: 'inline' | 'upload-session' }[];
}

/** Shared state of the fake tenant: app registrations, mailboxes, signing key, counters and the outbox. */
export class Tenant {
  readonly tenantId: string;
  readonly apps = new Map<string, AppRegistration>();
  readonly mailboxes = new Map<string, Mailbox>();
  basicAuth: BasicAuthPolicy;
  tokenLifetimeSec: number;
  readonly clock: Clock;
  readonly signingKey = randomBytes(32);
  readonly outbox: SentMessage[] = [];
  readonly counters = { tokenRequests: 0, tokensIssued: 0, smtpAuthAttempts: 0, graphRequests: 0, throttled: 0 };

  constructor(opts: TenantOptions = {}) {
    this.tenantId = opts.tenantId ?? '00000000-0000-4000-8000-000000000001';
    this.basicAuth = opts.basicAuth ?? 'disabled-tenant';
    this.tokenLifetimeSec = opts.tokenLifetimeSec ?? 3599;
    this.clock = opts.clock ?? systemClock;
    for (const a of opts.apps ?? []) this.apps.set(a.clientId, structuredClone(a));
    for (const m of opts.mailboxes ?? []) this.mailboxes.set(m.address.toLowerCase(), structuredClone(m));
  }

  nowSec(): number {
    return Math.floor(this.clock.now() / 1000);
  }

  mailbox(address: string): Mailbox | undefined {
    return this.mailboxes.get(address.toLowerCase());
  }

  /** Simulates rotating a client secret in Entra: old secrets stop working at once. */
  rotateSecret(clientId: string, newSecret: string): void {
    const app = this.apps.get(clientId);
    if (!app) throw new Error(`unknown app ${clientId}`);
    app.secrets = [newSecret];
  }
}
