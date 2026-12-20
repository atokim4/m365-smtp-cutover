export const SMTP_SCOPE = 'https://outlook.office365.com/.default';
export const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

export interface AccessToken {
  token: string;
  /** Epoch ms when Entra says the token expires. */
  expiresAt: number;
  /** Epoch ms after which the provider fetches a new one. */
  refreshAt: number;
}

export interface EntraTokenProviderOptions {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  scope?: string;
  /** Defaults to https://login.microsoftonline.com (sovereign clouds and stubs override it). */
  authorityHost?: string;
  /** Refresh this long before expiry. Capped at half the token lifetime. Default 5 minutes. */
  refreshSkewMs?: number;
  timeoutMs?: number;
  fetch?: typeof fetch;
  now?: () => number;
}

/** Token endpoint failure with the AADSTS code and a plain-English hint for the common ones. */
export class EntraTokenError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly aadCode: number | null,
    readonly error: string | null,
  ) {
    super(message);
    this.name = 'EntraTokenError';
  }
}

const HINTS: Record<number, string> = {
  7000215: 'the client secret was rejected: it was rotated or expired, or the secret ID was pasted instead of the secret value',
  7000222: 'the client secret has expired: create a new one in the app registration',
  700016: 'the client ID is not registered in this tenant (wrong tenant ID or client ID)',
  90002: 'the tenant ID is wrong',
  900023: 'app-only tokens need the tenant ID or domain, not "common" or "organizations"',
  1002012: 'client-credentials scope must be the resource plus /.default, e.g. https://outlook.office365.com/.default',
};

/**
 * Client-credentials token source for Microsoft Entra ID.
 * One cached token per provider, refreshed before expiry, and at most one request in flight:
 * N concurrent callers during a refresh share the same fetch.
 */
export class EntraTokenProvider {
  private cached: AccessToken | null = null;
  private inflight: Promise<AccessToken> | null = null;
  private fetches = 0;
  private readonly opts: Required<Omit<EntraTokenProviderOptions, 'fetch' | 'now'>> & { fetch: typeof fetch; now: () => number };

  constructor(opts: EntraTokenProviderOptions) {
    for (const k of ['tenantId', 'clientId', 'clientSecret'] as const) {
      if (!opts[k] || typeof opts[k] !== 'string') throw new TypeError(`EntraTokenProvider: ${k} is required`);
    }
    this.opts = {
      scope: SMTP_SCOPE,
      authorityHost: 'https://login.microsoftonline.com',
      refreshSkewMs: 5 * 60 * 1000,
      timeoutMs: 15_000,
      fetch: globalThis.fetch.bind(globalThis),
      now: Date.now,
      ...opts,
    } as typeof this.opts;
  }

  /** How many token requests this provider has sent. */
  get fetchCount(): number {
    return this.fetches;
  }

  get scope(): string {
    return this.opts.scope;
  }

  /**
   * Returns a valid token. `rejected` = a token the server just refused: the provider refreshes only if that is
   * still the cached one, so a burst of failures after one expiry causes one refresh, not one per connection.
   */
  async getToken(opts: { rejected?: string; force?: boolean } = {}): Promise<AccessToken> {
    const now = this.opts.now();
    const c = this.cached;
    const stale = !c || now >= c.refreshAt || opts.force === true || (opts.rejected !== undefined && opts.rejected === c.token);
    if (!stale) return c;
    if (!this.inflight) {
      this.inflight = this.fetchToken().finally(() => {
        this.inflight = null;
      });
    }
    return this.inflight;
  }

  /** Drops the cached token (e.g. after the secret was rotated in config). */
  clear(): void {
    this.cached = null;
  }

  private async fetchToken(): Promise<AccessToken> {
    const { authorityHost, tenantId, clientId, clientSecret, scope, timeoutMs } = this.opts;
    const url = `${authorityHost.replace(/\/+$/, '')}/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
    this.fetches++;
    const started = this.opts.now();
    let res: Response;
    try {
      res = await this.opts.fetch(url, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded', accept: 'application/json' },
        body: new URLSearchParams({ grant_type: 'client_credentials', client_id: clientId, client_secret: clientSecret, scope }).toString(),
        signal: AbortSignal.timeout(timeoutMs),
      });
    } catch (err) {
      throw new EntraTokenError(`token request to ${url} failed: ${(err as Error).message}`, 0, null, null);
    }
    const text = await res.text();
    let body: Record<string, unknown> = {};
    try {
      body = JSON.parse(text) as Record<string, unknown>;
    } catch {
      /* non-JSON error page */
    }
    if (!res.ok || typeof body.access_token !== 'string') {
      const codes = Array.isArray(body.error_codes) ? (body.error_codes as unknown[]) : [];
      const fromDesc = /AADSTS(\d+)/.exec(String(body.error_description ?? ''));
      const aad = typeof codes[0] === 'number' ? codes[0] : fromDesc ? Number(fromDesc[1]) : null;
      const hint = aad !== null && HINTS[aad] ? ` (${HINTS[aad]})` : '';
      const err = typeof body.error === 'string' ? body.error : null;
      throw new EntraTokenError(`Entra token request failed: HTTP ${res.status} ${err ?? ''} AADSTS${aad ?? '?'}${hint}`.replace(/\s+/g, ' '), res.status, aad, err);
    }
    const lifetimeMs = Math.max(0, Number(body.expires_in ?? 0) * 1000);
    const expiresAt = started + lifetimeMs;
    const skew = Math.min(this.opts.refreshSkewMs, lifetimeMs / 2);
    const token: AccessToken = { token: body.access_token, expiresAt, refreshAt: expiresAt - skew };
    this.cached = token;
    return token;
  }
}
