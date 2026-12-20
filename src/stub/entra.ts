import { randomUUID } from 'node:crypto';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { listen, readBody, sendJson, type Listening } from './http.js';
import { signJwt } from './jwt.js';
import { GRAPH_RESOURCE, OUTLOOK_RESOURCE, type Tenant } from './tenant.js';

/** Error body in the shape the Microsoft identity platform v2.0 endpoint returns. */
function aadError(res: ServerResponse, tenant: Tenant, status: number, error: string, code: number, text: string): void {
  sendJson(res, status, {
    error,
    error_description: `AADSTS${code}: ${text} Trace ID: ${randomUUID()} Correlation ID: ${randomUUID()} Timestamp: ${new Date(tenant.clock.now()).toISOString().replace('T', ' ').slice(0, 19)}Z`,
    error_codes: [code],
    timestamp: new Date(tenant.clock.now()).toISOString().replace('T', ' ').slice(0, 19) + 'Z',
    trace_id: randomUUID(),
    correlation_id: randomUUID(),
  });
}

const RESOURCES: Record<string, { aud: string; key: 'outlook' | 'graph' }> = {
  'https://outlook.office365.com/.default': { aud: OUTLOOK_RESOURCE, key: 'outlook' },
  'https://outlook.office.com/.default': { aud: OUTLOOK_RESOURCE, key: 'outlook' },
  'https://graph.microsoft.com/.default': { aud: GRAPH_RESOURCE, key: 'graph' },
};

/**
 * Stub of POST https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token, client-credentials grant only.
 * Path: /{tenantId}/oauth2/v2.0/token (the tenant domain "organizations" is rejected like the real endpoint does
 * for app-only tokens).
 */
export function entraHandler(tenant: Tenant) {
  return async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    const url = new URL(req.url ?? '/', 'http://stub');
    const m = /^\/([^/]+)\/oauth2\/v2\.0\/token$/.exec(url.pathname);
    if (!m || req.method !== 'POST') {
      sendJson(res, 404, { error: 'not_found' });
      return;
    }
    tenant.counters.tokenRequests++;
    const tenantSeg = decodeURIComponent(m[1]!);
    if (tenantSeg !== tenant.tenantId) {
      if (tenantSeg === 'common' || tenantSeg === 'organizations') {
        aadError(res, tenant, 400, 'invalid_request', 900023, `Specified tenant identifier '${tenantSeg}' is neither a valid DNS name, nor a valid external domain.`);
      } else {
        aadError(res, tenant, 400, 'invalid_request', 90002, `Tenant '${tenantSeg}' not found.`);
      }
      return;
    }
    const ctype = (req.headers['content-type'] ?? '').split(';')[0]!.trim();
    const raw = (await readBody(req, 64 * 1024)).toString('utf8');
    if (ctype !== 'application/x-www-form-urlencoded') {
      aadError(res, tenant, 400, 'invalid_request', 900144, "The request body must contain the following parameter: 'grant_type'.");
      return;
    }
    const form = new URLSearchParams(raw);
    let clientId = form.get('client_id') ?? '';
    let clientSecret = form.get('client_secret') ?? '';
    const basic = /^Basic (.+)$/i.exec(req.headers.authorization ?? '');
    if (basic) {
      const [id, ...rest] = Buffer.from(basic[1]!, 'base64').toString('utf8').split(':');
      clientId = decodeURIComponent(id ?? '');
      clientSecret = decodeURIComponent(rest.join(':'));
    }
    const grant = form.get('grant_type');
    if (grant !== 'client_credentials') {
      aadError(res, tenant, 400, 'unsupported_grant_type', 70003, `The app requested an unsupported grant type '${grant ?? ''}'.`);
      return;
    }
    const app = tenant.apps.get(clientId);
    if (!app) {
      aadError(res, tenant, 400, 'unauthorized_client', 700016, `Application with identifier '${clientId}' was not found in the directory.`);
      return;
    }
    if (!clientSecret) {
      aadError(res, tenant, 401, 'invalid_client', 7000218, "The request body must contain the following parameter: 'client_assertion' or 'client_secret'.");
      return;
    }
    if (!app.secrets.includes(clientSecret)) {
      aadError(res, tenant, 401, 'invalid_client', 7000215, `Invalid client secret provided. Ensure the secret being sent in the request is the client secret value, not the client secret ID, for a secret added to app '${clientId}'.`);
      return;
    }
    const scope = (form.get('scope') ?? '').trim();
    const resource = RESOURCES[scope];
    if (!resource) {
      aadError(res, tenant, 400, 'invalid_scope', 1002012, `The provided value for scope ${scope} is not valid. Client credential flows must have a scope value with /.default suffixed to the resource identifier (application ID URI).`);
      return;
    }
    const now = tenant.nowSec();
    const token = signJwt(
      {
        aud: resource.aud,
        iss: `https://sts.windows.net/${tenant.tenantId}/`,
        tid: tenant.tenantId,
        appid: app.clientId,
        roles: [...app.roles[resource.key]],
        iat: now,
        nbf: now,
        exp: now + tenant.tokenLifetimeSec,
        jti: randomUUID(),
      },
      tenant.signingKey,
    );
    tenant.counters.tokensIssued++;
    sendJson(res, 200, {
      token_type: 'Bearer',
      expires_in: tenant.tokenLifetimeSec,
      ext_expires_in: tenant.tokenLifetimeSec,
      access_token: token,
    });
  };
}

export function startEntraStub(tenant: Tenant, port = 0): Promise<Listening> {
  return listen(entraHandler(tenant), port);
}
