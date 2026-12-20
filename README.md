# m365-smtp-cutover

Your contact form or invoice mailer logs in to `smtp.office365.com` with a username and password, and one morning it
stops sending:

```
535 5.7.139 Authentication unsuccessful, SmtpClientAuthentication is disabled for the Tenant.
```

This repo is the kit for moving that code to app-only OAuth (XOAUTH2 over SMTP) or to Microsoft Graph `sendMail`,
without a user signing in and without refresh tokens:

- **m365-doctor**: point it at a project folder and it tells you which path the app uses (password SMTP, XOAUTH2,
  Graph, relay) with file:line evidence, then prints the exact Entra/Exchange steps and the code change for your stack.
- **Node drop-ins** for nodemailer: an Entra client-credentials token provider (single-flight, refresh before expiry)
  and a Graph transport (MIME send, upload sessions for big attachments, bounded 429 retry).
- **PHP package** (`packages/php`): XOAUTH2 for PHPMailer, a Symfony Mailer transport (`m365+smtp://`, `m365+graph://`),
  a Laravel mail driver (`MAIL_MAILER=m365`), a Graph client, and a token cache that works across PHP-FPM workers.
- **Protocol stubs**: a local Entra v2.0 token endpoint, an SMTP server modelled on `smtp.office365.com:587` and a Graph
  `sendMail` stub. Every test in this repo runs against them.

> Everything here is tested against a **protocol stub** that models Exchange Online's replies. It is not tested on a
> real Microsoft 365 tenant. The stub is written from Microsoft's docs and the error strings people post in issues.

## When does this hit you

From the Exchange Team ([Dec 16 2026 reminder](https://techcommunity.microsoft.com/blog/exchange/reminder-smtp-auth-basic-authentication-will-be-disabled-by-default-soon/4583078),
[timeline post](https://techcommunity.microsoft.com/blog/exchange/updated-exchange-online-smtp-auth-basic-authentication-deprecation-timeline/4489835)):

- SMTP AUTH Basic is turned off by default for existing tenants, rolling out gradually from late January 2027.
- Admins can exempt up to 50 mailboxes until March 31, 2027 (aka.ms/SMTPBasicAuthDiag). The old
  `SmtpClientAuthenticationDisabled = $false` setting does **not** exempt a mailbox from this change.
- The final removal date is to be announced in the second half of 2027.

So an exemption buys you a few weeks. The fix is OAuth.

## Quick start

```bash
git clone https://github.com/atokim4/m365-smtp-cutover && cd m365-smtp-cutover
npm ci && npm run build
node dist/doctor/cli.js /path/to/your/app        # exit 2 = password login to M365 found
```

Sample output on a Laravel app (made-up `.env`):

```
Verdict: BASIC-AUTH  confidence: high
Password login to smtp.office365.com. This is the path that fails with "535 5.7.139 Authentication unsuccessful".
Stack: laravel

Evidence:
  .env:3  [m365-host] MAIL_HOST=smtp.office365.com
  .env:6  [basic-auth] MAIL_PASSWORD=***

Fix:
  1. Entra admin center > App registrations > New registration (single tenant) ...
  3. SMTP: API permissions > "Office 365 Exchange Online" > Application permissions > SMTP.SendAsApp, Grant admin consent.
  4. SMTP: New-ServicePrincipal -AppId <client id> -ObjectId <Object ID from Enterprise applications, NOT App registrations>
  5. SMTP: Add-MailboxPermission -Identity <mailbox> -User <service principal id> -AccessRights FullAccess
  [laravel] .env: MAIL_MAILER=m365, M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET, M365_MAILBOX. Remove MAIL_PASSWORD.
```

Secrets are masked in the evidence. The doctor only reads files; nothing leaves your machine. `--json` for CI.

### Node (nodemailer)

```ts
import nodemailer from 'nodemailer';
import { m365SmtpOptions } from 'm365-smtp-cutover';

const transport = nodemailer.createTransport(m365SmtpOptions({
  tenantId: process.env.M365_TENANT_ID!,
  clientId: process.env.M365_CLIENT_ID!,
  clientSecret: process.env.M365_CLIENT_SECRET!,
  user: 'orders@yourcompany.com',      // must be the From address, or Exchange answers 554 5.2.252
  pool: true, maxConnections: 5,
}));
```

Why not just pass `type: 'OAuth2'` and your own callback? Two things bit in the tests:

- nodemailer's pool gives every connection its own token cache, so a pool of 5 with a naive callback asked Entra for
  5 tokens for 5 messages. The shared provider asks once (R2).
- nodemailer only retries XOAUTH2 with a fresh token after a `334` challenge. When the server answers a stale token
  with a straight `535` (how the stub models Exchange), a callback that caches until nodemailer asks for renewal just
  fails. The provider refreshes before expiry instead (R3).

For Graph: `nodemailer.createTransport(new GraphTransport({ credentials: { tenantId, clientId, clientSecret }, mailbox }))`.
Attachments over 3 MB go through a draft + upload session, since a plain `sendMail` request is capped at 4 MB.

### PHP

Not on Packagist yet. Use a Composer path repository pointing at `packages/php`:

```json
{ "repositories": [{ "type": "path", "url": "../m365-smtp-cutover/packages/php" }],
  "require": { "m365-smtp-cutover/mailer": "*" } }
```

**PHPMailer**

```php
use M365Cutover\Entra\{ClientCredentialsTokenProvider, FileTokenCache};
use M365Cutover\PHPMailer\ClientCredentialsOAuth;

$tokens = new ClientCredentialsTokenProvider($tenantId, $clientId, $clientSecret, cache: new FileTokenCache());
ClientCredentialsOAuth::configure($mail, $tokens, 'orders@yourcompany.com');
$mail->setFrom('orders@yourcompany.com');
$mail->send();
```

`configure()` sets `AuthType = 'XOAUTH2'`. That line matters: with `setOAuth()` alone PHPMailer 7.5 still picks
`AUTH LOGIN` and never asks for a token (R8).

**Symfony Mailer**: `MAILER_DSN=m365+smtp://CLIENT_ID:CLIENT_SECRET@default?tenant=TENANT_ID&mailbox=orders@yourcompany.com`
(or `m365+graph://`). Register `M365Cutover\Symfony\M365TransportFactory` as a `mailer.transport_factory`.

**Laravel**: the service provider is auto-discovered. `.env`:

```
MAIL_MAILER=m365
M365_TENANT_ID=...
M365_CLIENT_ID=...
M365_CLIENT_SECRET=...
M365_MAILBOX=orders@yourcompany.com
# M365_VIA=graph
```

The file token cache uses `flock` + atomic rename, so 8 PHP-FPM workers starting cold share one token instead of
fetching 8 (R9).

## What was tested

All numbers are from `vitest` and PHPUnit runs against the stubs (Node 22, PHP 8.4, nodemailer 10.6.8, PHPMailer
7.5.0, symfony/mailer 8.2.2, Laravel 13 via Testbench). Unmodified PHPMailer, symfony/mailer and nodemailer with a
password all get `535 5.7.139` from the stub; the drop-ins deliver.

| | without | with the drop-in |
|---|---|---|
| nodemailer pool, 5 connections, 5 sends | 5 token requests | 1 |
| PHPMailer `setOAuth()` without `AuthType` | AUTH LOGIN, 0 tokens | XOAUTH2, 3 sends / 1 token |
| 8 cold PHP processes | 8 token requests | 1 (file cache, mode 0600) |
| Symfony stock XOAUTH2 with a stale token | 535, no recovery | renews once, 235 on the same connection |
| Graph, 5 MiB attachment | 413 | draft + upload session, sent |
| Graph (PHP), `Retry-After: 600` | | fails fast instead of sleeping 10 min (60 s cap in the test) |

## Census: how much public code still logs in with a password

`src/census` searched Sourcegraph's public index for `smtp.office365.com` in PHP/JS/TS/Python/C# code and config
files (231 repos, no forks), pulled each repo's tarball at the indexed commit and ran the doctor rules on it.

- 20 repos were held out and labelled by hand, by a separate reviewer, before any rule tuning. Exact verdict agreement
  was only 11/20; on the simpler question "is there a password login to M365 here, yes or no" it was 17/20 (that
  metric was picked after unsealing, so take it as a rough guide). The rules mostly confuse "basic-auth" with "mixed"
  when an unrelated OAuth keyword sits elsewhere in the repo.
- On the other 207 repos scanned, 141 still have a password path to `smtp.office365.com`. Python (62) and nodemailer
  (41) lead, then .NET and PHPMailer (11 each).
- Control: 40 repos that send through Gmail/SendGrid/Mailgun, 39 classified not-M365. The 40th really does send
  through Graph.

This is open-source apps and libraries, not small-business sites (those are private), so don't read it as a share of
businesses. Re-run it with `node dist/census/cli.js`.

## Repo layout

```
src/stub      Entra token endpoint, SMTP 587 + STARTTLS, Graph sendMail/upload sessions, control API (m365-stub)
src/node      EntraTokenProvider, nodemailer options/provision callback, GraphTransport
src/doctor    rules, classifier, fixes, CLI (m365-doctor)
src/census    Sourcegraph frame, streaming tarball scan, seeded split, agreement
packages/php  Composer package + PHPUnit suite that drives the same stubs
```

## Tests

```bash
npm ci && npm run build && npm test     # vitest
npm run test:php                        # composer install, PHPUnit, PHPStan (needs PHP >= 8.2 and composer)
```

## License

MIT
