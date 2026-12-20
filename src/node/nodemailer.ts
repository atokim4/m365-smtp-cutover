import { EntraTokenProvider, SMTP_SCOPE, type EntraTokenProviderOptions } from './token-provider.js';

/** nodemailer's provision callback signature: (user, renew, cb(err, accessToken, expiresMs)). */
export type ProvisionCallback = (user: string, renew: boolean, cb: (err: Error | null, token?: string, expires?: number) => void) => void;

/**
 * Hook for nodemailer's `auth.provisionCallback` / `transporter.set('oauth2_provision_cb', ...)`.
 * Every pooled connection builds its own XOAuth2 object, so without a shared source each connection fetches
 * its own token. This callback routes all of them through one EntraTokenProvider.
 * The expiry handed back to nodemailer is the provider's refresh time, so nodemailer asks again before expiry.
 */
export function provisionCallback(provider: EntraTokenProvider): ProvisionCallback {
  let last: string | undefined;
  return (_user, renew, cb) => {
    provider
      .getToken(renew ? { rejected: last } : {})
      .then((t) => {
        last = t.token;
        cb(null, t.token, t.refreshAt);
      })
      .catch((err: Error) => cb(err));
  };
}

export interface M365SmtpOptions extends Omit<EntraTokenProviderOptions, 'scope'> {
  /** Mailbox the app sends as (must match MAIL FROM, Exchange returns 554 5.2.252 SendAsDenied otherwise). */
  user: string;
  host?: string;
  port?: number;
  pool?: boolean;
  maxConnections?: number;
  /** Extra nodemailer SMTP options (tls, logger, ...). */
  smtp?: Record<string, unknown>;
  provider?: EntraTokenProvider;
}

/**
 * Builds nodemailer SMTP options for smtp.office365.com:587 + STARTTLS + XOAUTH2 with app-only tokens.
 * Usage: nodemailer.createTransport(m365SmtpOptions({...}))
 */
export function m365SmtpOptions(opts: M365SmtpOptions): Record<string, unknown> {
  const provider = opts.provider ?? new EntraTokenProvider({ ...opts, scope: SMTP_SCOPE });
  return {
    host: opts.host ?? 'smtp.office365.com',
    port: opts.port ?? 587,
    secure: false,
    requireTLS: true,
    pool: opts.pool ?? false,
    ...(opts.maxConnections ? { maxConnections: opts.maxConnections } : {}),
    auth: { type: 'OAuth2', user: opts.user, provisionCallback: provisionCallback(provider) },
    ...opts.smtp,
  };
}
