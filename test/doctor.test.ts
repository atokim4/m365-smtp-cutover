import { execFile } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { promisify } from 'node:util';
import { afterAll, describe, expect, it } from 'vitest';
import { diagnoseDir } from '../src/doctor/scan.js';
import { redact } from '../src/doctor/rules.js';

/** Small sample projects (made up for the tests, not real repos). */
const CASES: Record<string, { files: Record<string, string>; verdict: string; stacks?: string[]; confidence?: string }> = {
  'laravel-basic': {
    files: {
      '.env': 'APP_NAME=Shop\nMAIL_MAILER=smtp\nMAIL_HOST=smtp.office365.com\nMAIL_PORT=587\nMAIL_USERNAME=orders@example.test\nMAIL_PASSWORD=hunter2-secret\nMAIL_ENCRYPTION=tls\n',
      'config/mail.php': "<?php return ['mailers' => ['smtp' => ['transport' => 'smtp', 'host' => env('MAIL_HOST'), 'password' => env('MAIL_PASSWORD')]]];\n",
    },
    verdict: 'basic-auth',
    stacks: ['laravel'],
    confidence: 'high',
  },
  'phpmailer-basic': {
    files: {
      'contact.php': "<?php\nuse PHPMailer\\PHPMailer\\PHPMailer;\n$mail = new PHPMailer(true);\n$mail->isSMTP();\n$mail->Host = 'smtp.office365.com';\n$mail->SMTPAuth = true;\n$mail->Username = 'info@example.test';\n$mail->Password = 'Winter2026!';\n$mail->Port = 587;\n",
    },
    verdict: 'basic-auth',
    stacks: ['phpmailer'],
  },
  'phpmailer-xoauth2': {
    files: {
      'mail.php': "<?php\nuse PHPMailer\\PHPMailer\\PHPMailer;\n$mail = new PHPMailer(true);\n$mail->Host = 'smtp.office365.com';\n$mail->AuthType = 'XOAUTH2';\n$mail->setOAuth($provider);\n",
    },
    verdict: 'xoauth2',
  },
  'phpmailer-mixed': {
    files: {
      'mail.php': "<?php\nuse PHPMailer\\PHPMailer\\PHPMailer;\n$mail = new PHPMailer(true);\n$mail->Host = 'smtp.office365.com';\nif ($cfg['oauth']) { $mail->AuthType = 'XOAUTH2'; $mail->setOAuth($p); } else { $mail->Password = $cfg['pass']; }\n",
    },
    verdict: 'mixed',
  },
  'symfony-dsn': {
    files: { '.env': 'MAILER_DSN=smtp://alerts%40example.test:S3cr3tP4ss@smtp.office365.com:587\n' },
    verdict: 'basic-auth',
    stacks: ['symfony'],
  },
  'wordpress-define': {
    files: {
      'wp-config.php': "<?php\ndefine('WPMS_ON', true);\ndefine('WPMS_SMTP_HOST', 'smtp.office365.com');\ndefine('WPMS_SMTP_PASS', 'pa55word');\n",
    },
    verdict: 'basic-auth',
    stacks: ['wordpress'],
  },
  'nodemailer-service-basic': {
    files: {
      'src/mailer.js': "const nodemailer = require('nodemailer');\nmodule.exports = nodemailer.createTransport({\n  service: 'Outlook365',\n  auth: { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS },\n});\n",
    },
    verdict: 'basic-auth',
    stacks: ['nodemailer'],
  },
  'nodemailer-oauth2': {
    files: {
      'mailer.ts': "import nodemailer from 'nodemailer';\nexport const t = nodemailer.createTransport({ host: 'smtp.office365.com', port: 587, auth: { type: 'OAuth2', user: 'a@example.test' } });\nawait t.sendMail({ to: 'b@example.test' });\n",
    },
    verdict: 'xoauth2',
  },
  'gmail-control': {
    files: {
      'mail.js': "const nodemailer = require('nodemailer');\nnodemailer.createTransport({ host: 'smtp.gmail.com', auth: { user: 'x', pass: 'y' } });\n",
      '.env': 'SMTP_HOST=smtp.gmail.com\nSMTP_PASS=abc\n',
    },
    verdict: 'not-m365',
  },
  'python-smtplib': {
    files: {
      'notify.py': "import smtplib\nwith smtplib.SMTP('smtp.office365.com', 587) as s:\n    s.starttls()\n    s.login(USER, PASSWORD)\n    s.send_message(msg)\n",
    },
    verdict: 'basic-auth',
    stacks: ['python'],
  },
  'dotnet-smtpclient': {
    files: {
      'Mailer.cs': 'using System.Net;\nusing System.Net.Mail;\nvar c = new SmtpClient(cfg.Host, 587) { EnableSsl = true, Credentials = new NetworkCredential(cfg.User, "P@ss") };\n',
      'appsettings.json': '{ "Smtp": { "Host": "smtp.office365.com", "Port": 587, "Password": "P@ss" } }\n',
    },
    verdict: 'basic-auth',
    stacks: ['dotnet'],
  },
  'graph-fetch': {
    files: {
      'send.ts': "await fetch(`https://graph.microsoft.com/v1.0/users/${id}/sendMail`, { method: 'POST' });\nawait transporter.sendMail(x);\n",
    },
    verdict: 'graph',
  },
  relay: {
    files: { 'config.yml': 'smtp:\n  host: example-test.mail.protection.outlook.com\n  port: 25\n' },
    verdict: 'relay',
  },
  'host-only': {
    files: { 'settings.ini': '[mail]\nserver = smtp.office365.com\nport = 587\n' },
    verdict: 'm365-unknown-auth',
    confidence: 'low',
  },
  'node-modules-ignored': {
    files: { 'node_modules/nodemailer/lib/well-known/services.json': '{"Outlook365":{"host":"smtp.office365.com"}}', 'index.js': 'console.log(1)\n' },
    verdict: 'not-m365',
  },
  'manifest-keywords-ignored': {
    files: {
      'composer.json': '{"name":"acme/mailer","keywords":["office365","xoauth2","smtp.office365.com"]}',
      'package.json': '{"name":"acme-mailer","keywords":["XOAUTH2"]}',
      'src/send.php': "<?php\n$mail = new PHPMailer(true);\n$mail->Host = 'smtp.office365.com';\n$mail->Password = getenv('SMTP_PASS');\n",
    },
    verdict: 'basic-auth',
  },
  'proxy-rule-list': {
    files: { 'rules/microsoft.yaml': 'payload:\n  - DOMAIN-SUFFIX,outlook.office365.com\n  - DOMAIN,smtp.office365.com\n  - DOMAIN-SUFFIX,teams.microsoft.com\n' },
    verdict: 'not-m365',
  },
  'go-plainauth': {
    files: { 'internal/mail/send.go': 'package mail\n\nimport "net/smtp"\n\nconst host = "smtp.office365.com"\n\nfunc auth(u, p string) smtp.Auth { return smtp.PlainAuth("", u, p, host) }\n' },
    verdict: 'basic-auth',
    stacks: ['go'],
  },
  'env-named-example': {
    files: { 'config/env.email.example': 'SMTP_HOST=smtp.office365.com\nSMTP_PASSWORD=change-me\n' },
    verdict: 'basic-auth',
  },
  'fixtures-ignored': {
    files: { 'tests/fixtures/thunderbird/prefs.js': 'user_pref("mail.smtpserver.smtp1.hostname", "smtp.office365.com");\n', 'src/app.js': 'console.log(1)\n' },
    verdict: 'not-m365',
  },
  'java-net-proxy-auth-not-mail': {
    files: {
      'Downloader.java': 'import java.net.Authenticator;\nimport java.net.PasswordAuthentication;\nclass D { PasswordAuthentication p() { return new PasswordAuthentication(u, pw); } }\n',
      'mail.properties': 'mail.host=smtp.office365.com\n',
    },
    verdict: 'm365-unknown-auth',
  },
  'jakarta-mail-password': {
    files: { 'Mailer.java': 'import jakarta.mail.*;\nclass M { String host = "smtp.office365.com"; Authenticator a = new Authenticator() { protected PasswordAuthentication getPasswordAuthentication() { return new PasswordAuthentication(user, pass); } }; }\n' },
    verdict: 'basic-auth',
    stacks: ['java'],
  },
  'transporter-sendmail-not-graph': {
    files: { 'a.js': "const nodemailer = require('nodemailer');\nconst t = nodemailer.createTransport({ host: 'smtp.example.org', auth: { user: 'u', pass: 'p' } });\nt.sendMail({});\n" },
    verdict: 'not-m365',
  },
};

const root = mkdtempSync(join(tmpdir(), 'm365-doctor-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));
for (const [name, c] of Object.entries(CASES)) {
  for (const [p, content] of Object.entries(c.files)) {
    const full = join(root, name, p);
    mkdirSync(dirname(full), { recursive: true });
    writeFileSync(full, content);
  }
}

describe('doctor verdicts on sample projects', () => {
  it.each(Object.keys(CASES))('%s', async (name) => {
    const c = CASES[name]!;
    const d = await diagnoseDir(join(root, name));
    expect(d.verdict).toBe(c.verdict);
    if (c.stacks) expect(d.stacks).toEqual(c.stacks);
    if (c.confidence) expect(d.confidence).toBe(c.confidence);
    // No secret value from the fixtures may appear in the evidence.
    const evidence = d.signals.map((s) => s.evidence).join('\n');
    for (const secret of ['hunter2-secret', 'Winter2026!', 'S3cr3tP4ss', 'pa55word', 'P@ss']) expect(evidence).not.toContain(secret);
  });
});

describe('redact', () => {
  it.each([
    ['MAIL_PASSWORD=hunter2', 'MAIL_PASSWORD=***'],
    ["$mail->Password = 'x y';", "$mail->Password = '***';"],
    ['smtp://u:pw@smtp.office365.com:587', 'smtp://u:***@smtp.office365.com:587'],
    ["define('SMTP_PASS', 'abc');", "define('SMTP_PASS', '***');"],
    ['pass: "abc",', 'pass: "***",'],
  ])('%s', (input, out) => expect(redact(input)).toBe(out));
});

describe('m365-doctor CLI', () => {
  const run = promisify(execFile);
  const cli = join(import.meta.dirname, '../dist/doctor/cli.js');
  it('exit 2 with a fix for a password login, no secrets printed', async () => {
    const err = await run('node', [cli, join(root, 'laravel-basic')]).catch((e: { code: number; stdout: string }) => e);
    expect((err as { code: number }).code).toBe(2);
    const out = (err as { stdout: string }).stdout;
    expect(out).toContain('Verdict: BASIC-AUTH');
    expect(out).toContain('.env:3');
    expect(out).toContain('SMTP.SendAsApp');
    expect(out).toContain('[laravel] ');
    expect(out).not.toContain('hunter2');
  });
  it('exit 0 and JSON for a Graph project', async () => {
    const { stdout } = await run('node', [cli, join(root, 'graph-fetch'), '--json']);
    const j = JSON.parse(stdout) as { verdict: string; fix: string[] };
    expect(j.verdict).toBe('graph');
    expect(j.fix).toEqual([]);
  });
});
