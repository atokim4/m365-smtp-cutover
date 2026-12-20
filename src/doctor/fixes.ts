import type { Diagnosis, Verdict } from './classify.js';
import type { Stack } from './rules.js';

/** Dates as Microsoft published them (Exchange Team blog, Dec 16 2026). Keep in sync with SOURCES.md S5. */
export const TIMELINE =
  'Microsoft starts turning off SMTP AUTH Basic authentication by default from late January 2027 (gradual rollout). ' +
  'Admins can exempt up to 50 mailboxes until March 31, 2027 at aka.ms/SMTPBasicAuthDiag; the old ' +
  'SmtpClientAuthenticationDisabled=$false setting does not exempt a mailbox.';

export const HEADLINES: Record<Verdict, string> = {
  'basic-auth': 'Password login to smtp.office365.com. This is the path that fails with "535 5.7.139 Authentication unsuccessful".',
  mixed: 'Both a password login and an OAuth/Graph path are present. Make sure production uses the OAuth/Graph one.',
  xoauth2: 'SMTP with OAuth (XOAUTH2). Not affected by the Basic auth change. Check token refresh and that SMTP AUTH stays enabled for the mailbox.',
  graph: 'Microsoft Graph sendMail. Not affected by the SMTP AUTH change.',
  relay: 'Relay to *.mail.protection.outlook.com (no SMTP AUTH). Not affected by this change; it depends on a connector or IP allow-list.',
  'm365-unknown-auth': 'Microsoft 365 SMTP host found, but no credentials in the scanned files. Check where the password or token comes from (secrets store, admin panel, database).',
  'outlook-com': 'Consumer Outlook.com / Hotmail SMTP host. Microsoft 365 tenant settings do not apply; consumer accounts need delegated OAuth (user sign-in).',
  'not-m365': 'No Microsoft 365 / Outlook SMTP usage found.',
};

const ADMIN_STEPS = [
  'Entra admin center > App registrations > New registration (single tenant). Note the Application (client) ID and Directory (tenant) ID.',
  'Certificates & secrets > New client secret. Copy the VALUE (not the secret ID).',
  'SMTP: API permissions > Add > APIs my organization uses > "Office 365 Exchange Online" > Application permissions > SMTP.SendAsApp, then Grant admin consent.',
  'SMTP: in Exchange Online PowerShell: New-ServicePrincipal -AppId <client id> -ObjectId <Object ID from Enterprise applications, NOT from App registrations>',
  'SMTP: Add-MailboxPermission -Identity <mailbox> -User <service principal id> -AccessRights FullAccess (plus Add-RecipientPermission ... -AccessRights SendAs if you send as another address).',
  'Graph instead of SMTP: API permissions > Microsoft Graph > Application permissions > Mail.Send, Grant admin consent (scope it to the sending mailbox with RBAC for Applications).',
];

const STACK_FIX: Record<Stack, string[]> = {
  laravel: [
    'composer require the PHP package from this repo (packages/php), it registers a "m365" mail transport.',
    '.env: MAIL_MAILER=m365, M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET, M365_MAILBOX (the From address). Remove MAIL_PASSWORD.',
    'M365_VIA=graph sends through Microsoft Graph instead of SMTP.',
  ],
  symfony: [
    'Register M365Cutover\\Symfony\\M365TransportFactory as a mailer.transport_factory service.',
    'MAILER_DSN=m365+smtp://CLIENT_ID:URL_ENCODED_SECRET@default?tenant=TENANT_ID&mailbox=you@yourdomain.com (or m365+graph://...).',
  ],
  phpmailer: [
    'Keep PHPMailer. Replace Username/Password with: ClientCredentialsOAuth::configure($mail, new ClientCredentialsTokenProvider($tenant, $clientId, $secret, cache: new FileTokenCache()), "you@yourdomain.com");',
    'If you set it up by hand, set $mail->AuthType = "XOAUTH2": with AuthType empty PHPMailer tries LOGIN before XOAUTH2.',
  ],
  wordpress: [
    'The SMTP plugin is sending with a password. Switch its mailer to the Microsoft 365 / Outlook OAuth option if it has one,',
    'or hook phpmailer_init and call ClientCredentialsOAuth::configure($phpmailer, ...) with the app registration above.',
  ],
  nodemailer: [
    'Keep nodemailer. Use auth: { type: "OAuth2", user: mailbox } with a provisionCallback that gets client-credentials tokens (m365SmtpOptions() in this repo does this).',
    'Share one token provider across the pool: nodemailer builds a separate XOAuth2 cache per pooled connection.',
  ],
  python: [
    'smtplib: after starttls(), send "AUTH XOAUTH2 " + base64(user=<mailbox>\\x01auth=Bearer <token>\\x01\\x01) with smtp.docmd() instead of login().',
    'Get the token with msal.ConfidentialClientApplication(...).acquire_token_for_client(scopes=["https://outlook.office365.com/.default"]).',
  ],
  django: [
    'EMAIL_HOST_PASSWORD stops working. Use a custom EMAIL_BACKEND that does XOAUTH2 (see python) or sends via Graph.',
  ],
  dotnet: [
    'System.Net.Mail.SmtpClient cannot do XOAUTH2. Use MailKit: await client.AuthenticateAsync(new SaslMechanismOAuth2(mailbox, token)) with a token from MSAL AcquireTokenForClient(["https://outlook.office365.com/.default"]).',
  ],
  go: [
    'net/smtp has no XOAUTH2. Write a small smtp.Auth whose Start returns "XOAUTH2" and "user=<mailbox>\\x01auth=Bearer <token>\\x01\\x01".',
    'Get the token with golang.org/x/oauth2/clientcredentials (TokenURL https://login.microsoftonline.com/<tenant>/oauth2/v2.0/token, scope https://outlook.office365.com/.default).',
  ],
  rust: ['lettre: use Mechanism::Xoauth2 with Credentials::new(mailbox, access_token) and refresh the token before it expires.'],
  java: ['Jakarta Mail: set mail.smtp.auth.mechanisms=XOAUTH2 and pass the access token where the password went; get it with MSAL4J client credentials.'],
  ruby: ['Net::SMTP / Rails smtp_settings: switch authentication to XOAUTH2 (e.g. the net-smtp-xoauth2 gem) and pass a client-credentials access token instead of the password.'],
  env: ['Find the code that reads these variables and apply the fix for that stack.'],
};

export function fixFor(d: Diagnosis): string[] {
  if (d.verdict !== 'basic-auth' && d.verdict !== 'mixed' && d.verdict !== 'm365-unknown-auth') return [];
  const stacks: Stack[] = d.stacks.length ? d.stacks : ['env'];
  return [...ADMIN_STEPS.map((s, i) => `${i + 1}. ${s}`), ...stacks.flatMap((s) => STACK_FIX[s].map((t) => `[${s}] ${t}`))];
}
