/**
 * Detection rules shared by the doctor CLI and the census. Each rule looks at one file and emits signals;
 * classify() turns the signals of a whole project into a verdict. Rules are deliberately textual: they must
 * run on any repo (PHP, Node, Python, C#, WordPress) without installing it.
 */

export type SignalKind = 'm365-host' | 'outlook-com-host' | 'relay' | 'basic-auth' | 'xoauth2' | 'graph-send' | 'smtp-context';
export type Stack = 'laravel' | 'symfony' | 'phpmailer' | 'wordpress' | 'nodemailer' | 'python' | 'django' | 'dotnet' | 'go' | 'rust' | 'java' | 'ruby' | 'env';

export interface Signal {
  kind: SignalKind;
  file: string;
  line: number;
  /** Matched text with secrets redacted. */
  evidence: string;
  rule: string;
  stack?: Stack;
}

export interface SourceFile {
  path: string;
  content: string;
}

interface LineRule {
  id: string;
  kind: SignalKind;
  re: RegExp;
  stack?: Stack;
  /** Only apply to files whose path matches. */
  files?: RegExp;
  /** Only count when the file also matches this (keeps ".login(" from matching an FTP client). */
  needs?: RegExp;
  /** Only count when the file, with every dotted hostname removed, matches this (mail context, not a domain list). */
  context?: RegExp;
}

const CODE = /\.(php|phtml|inc|js|mjs|cjs|ts|mts|cts|jsx|tsx|py|cs|vb|java|kt|go|rs|rb|json|ya?ml|toml|ini|conf|cfg|config|xml|properties|neon)$/i;
const ENVLIKE = /(^|\/)(\.env(\.[\w.-]+)?|[\w.-]+\.env|env(\.[\w-]+)?\.(example|sample|dist))$/i;
const PHP = /\.(php|phtml|inc)$/i;
const JS = /\.(js|mjs|cjs|ts|mts|cts|jsx|tsx)$/i;
const PY = /\.py$/i;
const CS = /\.(cs|vb)$/i;

const SMTP_PHP = /PHPMailer|Swift_SmtpTransport|SmtpTransport|EsmtpTransport|smtp/i;
const SMTP_JS = /nodemailer|createTransport|emailjs|SMTPClient/;
const SMTP_PY = /smtplib|aiosmtplib|EMAIL_HOST|yagmail|redmail/;
const SMTP_CS = /SmtpClient|MailKit|System\.Net\.Mail/;
const GO = /\.go$/i;
const RS = /\.rs$/i;
const JAVA = /\.(java|kt)$/i;
const RB = /\.rb$/i;
/** Mail words left after hostnames are stripped: a proxy rule list or a threat-detection rule has none. */
const MAIL_CONTEXT = /smtp|\b(e-?)?mail|mailer/i;

export const RULES: LineRule[] = [
  // ---- hosts
  { id: 'host.office365', kind: 'm365-host', re: /\bsmtp\.office365\.com\b|\boutlook\.office365\.com\b(?=[^\n]*\b(587|smtp)\b)/i, context: MAIL_CONTEXT },
  { id: 'host.nodemailer-service', kind: 'm365-host', re: /\bservice\s*:\s*['"`](Outlook365|Office365)['"`]/i, files: JS, stack: 'nodemailer' },
  { id: 'host.outlook-com', kind: 'outlook-com-host', re: /\bsmtp-mail\.outlook\.com\b|\bservice\s*:\s*['"`](hotmail|outlook)['"`]/i, context: MAIL_CONTEXT },
  { id: 'host.relay', kind: 'relay', re: /\b[a-z0-9-]+\.mail\.protection\.outlook\.com\b/i },

  // ---- modern paths
  { id: 'xoauth2.keyword', kind: 'xoauth2', re: /\bXOAUTH2\b|SaslMechanismOAuth2|XOAuth2Authenticator|\bm365\+smtp:\/\//i },
  { id: 'xoauth2.phpmailer-setoauth', kind: 'xoauth2', re: /->setOAuth\s*\(/, files: PHP, stack: 'phpmailer' },
  { id: 'xoauth2.nodemailer-oauth2', kind: 'xoauth2', re: /\btype\s*:\s*['"`]OAuth2['"`]/i, files: JS, stack: 'nodemailer' },
  { id: 'xoauth2.scope', kind: 'xoauth2', re: /outlook\.office(365)?\.com\/(\.default|SMTP\.Send)\b/i },
  { id: 'graph.sendmail-url', kind: 'graph-send', re: /graph\.microsoft\.com\/v1\.0\/(users|me)\b[^\n]*sendMail|['"`]\/(users\/[^'"`\s]+|me)\/sendMail['"`]/i },
  { id: 'graph.sdk-cs', kind: 'graph-send', re: /\.SendMail\.PostAsync\s*\(/, files: CS, stack: 'dotnet' },
  { id: 'graph.sdk-py', kind: 'graph-send', re: /\.send_mail\.post\s*\(/, files: PY, stack: 'python' },
  { id: 'graph.dsn', kind: 'graph-send', re: /\b(m365\+graph|microsoftgraph(\+api)?):\/\//i },

  // ---- password logins (only where the file is about SMTP)
  { id: 'basic.env-password', kind: 'basic-auth', re: /^\s*(export\s+)?(MAIL_PASSWORD|MAIL_PASS|SMTP_PASSWORD|SMTP_PASS|EMAIL_PASSWORD|EMAIL_PASS|EMAIL_HOST_PASSWORD|MAILER_PASSWORD|WPMS_SMTP_PASS)\s*=/, files: ENVLIKE, stack: 'env' },
  { id: 'basic.dsn-userpass', kind: 'basic-auth', re: /\bsmtps?:\/\/[^:/\s@'"]+:[^@\s'"]+@(smtp\.office365\.com|smtp-mail\.outlook\.com)/i, stack: 'symfony' },
  { id: 'basic.phpmailer-password', kind: 'basic-auth', re: /->Password\s*=\s*(?!['"]{2}\s*;)/, files: PHP, needs: SMTP_PHP, stack: 'phpmailer' },
  { id: 'basic.wp-define', kind: 'basic-auth', re: /define\s*\(\s*['"](SMTP_PASS(WORD)?|WPMS_SMTP_PASS|MAIL_PASSWORD)['"]\s*,\s*(?!['"]{2})/, files: PHP, stack: 'wordpress' },
  { id: 'basic.laravel-config', kind: 'basic-auth', re: /['"]password['"]\s*=>\s*env\(\s*['"]MAIL_PASSWORD['"]/, files: /config\/mail\.php$/i, stack: 'laravel' },
  { id: 'basic.nodemailer-pass', kind: 'basic-auth', re: /\bpass(word)?\s*:\s*(?!undefined\b|null\b)[^,}\n]+/, files: JS, needs: SMTP_JS, stack: 'nodemailer' },
  { id: 'basic.python-login', kind: 'basic-auth', re: /\.login\s*\(/, files: PY, needs: SMTP_PY, stack: 'python' },
  { id: 'basic.django-setting', kind: 'basic-auth', re: /^\s*EMAIL_HOST_PASSWORD\s*=\s*(?!['"]{2}\s*$)\S+/, files: PY, stack: 'django' },
  { id: 'basic.dotnet-credential', kind: 'basic-auth', re: /new\s+(System\.Net\.)?NetworkCredential\s*\(|\.Authenticate(Async)?\s*\(\s*[^,)]+,\s*[^,)]+(,\s*\w+)?\)/, files: CS, needs: SMTP_CS, stack: 'dotnet' },
  { id: 'basic.go-auth', kind: 'basic-auth', re: /\bsmtp\.(PlainAuth|CRAMMD5Auth)\s*\(|\bgomail\.NewDialer\s*\(|\bmail\.WithPassword\s*\(|SMTPAuth(Plain|Login)\b/, files: GO, stack: 'go' },
  { id: 'basic.rust-lettre', kind: 'basic-auth', re: /\bCredentials::new\s*\(/, files: RS, needs: /lettre/, stack: 'rust' },
  { id: 'basic.java-mail', kind: 'basic-auth', re: /new\s+(javax\.mail\.|jakarta\.mail\.)?PasswordAuthentication\s*\(|^\s*spring\.mail\.password\s*[=:]/, files: /\.(java|kt|properties)$/i, needs: /(javax|jakarta)\.mail|spring\.mail/, stack: 'java' },
  { id: 'basic.ruby-smtp', kind: 'basic-auth', re: /\b(:password\s*=>|password:)\s*[^,\n]+/, files: RB, needs: /smtp_settings|Net::SMTP/, stack: 'ruby' },
  { id: 'basic.json-password', kind: 'basic-auth', re: /"(Smtp|Mail|Email)?Pass(word)?"\s*:\s*"[^"]+"/i, files: /(appsettings[\w.]*|config[\w.-]*|settings[\w.-]*)\.json$/i, needs: /smtp|mail/i, stack: 'dotnet' },

  // ---- context: which stack sends mail (used to pick the fix text)
  { id: 'ctx.laravel', kind: 'smtp-context', re: /^\s*MAIL_MAILER\s*=|^\s*MAIL_HOST\s*=/, files: ENVLIKE, stack: 'laravel' },
  { id: 'ctx.symfony', kind: 'smtp-context', re: /^\s*MAILER_DSN\s*=/, files: ENVLIKE, stack: 'symfony' },
  { id: 'ctx.phpmailer', kind: 'smtp-context', re: /new\s+(\\?PHPMailer\\PHPMailer\\)?PHPMailer\s*\(|use\s+PHPMailer\\PHPMailer\\PHPMailer/, files: PHP, stack: 'phpmailer' },
  { id: 'ctx.wordpress', kind: 'smtp-context', re: /phpmailer_init|wp_mail\s*\(|WPMS_ON/, files: PHP, stack: 'wordpress' },
  { id: 'ctx.nodemailer', kind: 'smtp-context', re: /require\(\s*['"]nodemailer['"]\s*\)|from\s+['"]nodemailer['"]/, files: JS, stack: 'nodemailer' },
  { id: 'ctx.python', kind: 'smtp-context', re: /\bimport\s+smtplib\b|\bfrom\s+smtplib\b|aiosmtplib/, files: PY, stack: 'python' },
  { id: 'ctx.django', kind: 'smtp-context', re: /^\s*EMAIL_BACKEND\s*=|^\s*EMAIL_HOST\s*=/, files: PY, stack: 'django' },
  { id: 'ctx.go', kind: 'smtp-context', re: /"net\/smtp"|gopkg\.in\/gomail|github\.com\/wneessen\/go-mail/, files: GO, stack: 'go' },
  { id: 'ctx.rust', kind: 'smtp-context', re: /\blettre::/, files: RS, stack: 'rust' },
  { id: 'ctx.java', kind: 'smtp-context', re: /import\s+(javax|jakarta)\.mail\b|JavaMailSender/, files: JAVA, stack: 'java' },
  { id: 'ctx.ruby', kind: 'smtp-context', re: /smtp_settings|Net::SMTP/, files: RB, stack: 'ruby' },
  { id: 'ctx.dotnet', kind: 'smtp-context', re: /new\s+SmtpClient\s*\(|using\s+MailKit/, files: CS, stack: 'dotnet' },
];

/** DNS names (ending in a TLD), so "smtp.gmail.com" in a domain list is not mail context but "mail.host" or "jakarta.mail" is. */
const HOSTNAME = /[\w-]+(\.[\w-]+)*\.(com|net|org|io|cn|de|ru|jp|uk|co|info|biz|me|cloud|app|dev|edu|gov|us|eu|fr|nl|in|br|au|ca)\b/gi;

const SECRET_KEY = /(pass(word)?|secret|token|pwd)/i;

/** Replaces credential values in an evidence line so reports and census rows never carry secrets. */
export function redact(line: string): string {
  let s = line.trim().slice(0, 200);
  s = s.replace(/(\bsmtps?:\/\/[^:/\s@'"]+:)[^@\s'"]+@/gi, '$1***@');
  s = s.replace(/^((?:export\s+)?[A-Z0-9_]*(PASS|SECRET|TOKEN|PWD)[A-Z0-9_]*\s*=\s*).+$/i, '$1***');
  s = s.replace(/(['"]?[\w-]*(?:pass(?:word)?|secret|token|pwd)['"]?\s*(?:[:=]|=>)\s*)(['"`])(?:(?!\2).)*\2/gi, '$1$2***$2');
  s = s.replace(/(->Password\s*=\s*)(['"]).*?\2/g, '$1$2***$2');
  s = s.replace(/(define\s*\(\s*['"][A-Z_]*(?:PASS|SECRET)[A-Z_]*['"]\s*,\s*)(['"]).*?\2/gi, '$1$2***$2');
  s = s.replace(/(NetworkCredential\s*\([^,]+,\s*)(['"]).*?\2/g, '$1$2***$2');
  if (SECRET_KEY.test(s) && /eyJ[\w-]{10,}\./.test(s)) s = s.replace(/eyJ[\w.-]+/g, '***');
  return s;
}

/** Package manifests and lockfiles describe a package (keywords like "xoauth2"), not how it sends mail. */
const MANIFEST = /(^|\/)(package(-lock)?\.json|composer\.(json|lock)|yarn\.lock|pnpm-lock\.yaml|bower\.json)$/i;

export function isScannable(path: string): boolean {
  if (MANIFEST.test(path)) return false;
  return CODE.test(path) || ENVLIKE.test(path) || /(^|\/)wp-config\.php$/.test(path);
}

export function scanFile(f: SourceFile): Signal[] {
  if (!isScannable(f.path)) return [];
  const out: Signal[] = [];
  const lines = f.content.split(/\r?\n/);
  let stripped: string | undefined;
  for (const rule of RULES) {
    if (rule.files && !rule.files.test(f.path)) continue;
    if (rule.needs && !rule.needs.test(f.content)) continue;
    if (rule.context && !rule.context.test((stripped ??= f.content.replace(HOSTNAME, ' ')))) continue;
    lines.forEach((text, i) => {
      if (text.length > 2000) return; // minified bundles
      if (rule.re.test(text)) out.push({ kind: rule.kind, file: f.path, line: i + 1, evidence: redact(text), rule: rule.id, ...(rule.stack ? { stack: rule.stack } : {}) });
    });
  }
  return out;
}
