<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use M365Cutover\PHPMailer\ClientCredentialsOAuth;
use PHPMailer\PHPMailer\Exception as MailerException;
use PHPMailer\PHPMailer\PHPMailer;

/** Unmodified phpmailer/phpmailer against the SMTP stub. */
final class PHPMailerSmtpTest extends StubTestCase
{
    private string $log = '';

    private function mailer(): PHPMailer
    {
        $m = new PHPMailer(true);
        $m->isSMTP();
        $m->Host = '127.0.0.1';
        $m->Port = $this->stub->smtpPort();
        $m->SMTPSecure = PHPMailer::ENCRYPTION_STARTTLS;
        $m->SMTPAuth = true;
        $m->SMTPOptions = $this->stub->sslOptions();
        $m->SMTPDebug = 2;
        $m->Debugoutput = function (string $s): void { $this->log .= $s; };
        $m->setFrom($this->stub->s('mailbox'), 'Contact form');
        $m->addAddress('customer@example.org');
        $m->Subject = 'Order #1';
        $m->Body = 'Thanks for your order.';

        return $m;
    }

    public function testBasicAuthIsRefusedWith535_5_7_139(): void
    {
        $m = $this->mailer();
        $m->Username = $this->stub->s('mailbox');
        $m->Password = $this->stub->s('password');

        try {
            $m->send();
            self::fail('send() should fail while SMTP AUTH basic auth is off');
        } catch (MailerException $e) {
            self::assertStringContainsString('Could not authenticate', $e->getMessage());
        }
        self::assertStringContainsString('535 5.7.139 Authentication unsuccessful, SmtpClientAuthentication is disabled for the Tenant', $this->log);
        self::assertSame([], $this->outbox());
    }

    public function testSameCodeSendsWhileMailboxStillAcceptsBasicAuth(): void
    {
        $this->stub->control('policy', ['basicAuth' => 'enabled']);
        $m = $this->mailer();
        $m->Username = $this->stub->s('mailbox');
        $m->Password = $this->stub->s('password');

        self::assertTrue($m->send());
        self::assertSame('LOGIN', $this->outbox()[0]['authMethod']);
    }

    public function testOAuthWithoutAuthTypeStillTriesLogin(): void
    {
        // A common half-migration: setOAuth() is called but AuthType is left empty.
        // PHPMailer then picks LOGIN (it tries CRAM-MD5, LOGIN, PLAIN before XOAUTH2).
        $m = $this->mailer();
        $m->Username = $this->stub->s('mailbox');
        $m->Password = '';
        $m->setOAuth(new ClientCredentialsOAuth($this->provider(), $this->stub->s('mailbox')));

        $this->expectException(MailerException::class);
        try {
            $m->send();
        } finally {
            self::assertStringContainsString('AUTH LOGIN', $this->log);
            self::assertStringNotContainsString('AUTH XOAUTH2', $this->log);
            self::assertSame(0, $this->counter('tokenRequests'));
        }
    }

    public function testDropInSendsWithXoauth2AndReusesOneToken(): void
    {
        $provider = $this->provider();
        for ($i = 1; $i <= 3; ++$i) {
            $m = $this->mailer();
            ClientCredentialsOAuth::configure($m, $provider, $this->stub->s('mailbox'), '127.0.0.1', $this->stub->smtpPort());
            $m->SMTPOptions = $this->stub->sslOptions();
            $m->Subject = "Order #{$i}";
            self::assertTrue($m->send());
        }
        $out = $this->outbox();
        self::assertCount(3, $out);
        self::assertSame(['XOAUTH2', 'XOAUTH2', 'XOAUTH2'], array_column($out, 'authMethod'));
        self::assertSame(1, $this->counter('tokenRequests'));
    }

    public function testFromAnotherMailboxIsSendAsDenied(): void
    {
        $m = $this->mailer();
        ClientCredentialsOAuth::configure($m, $this->provider(), $this->stub->s('mailbox'), '127.0.0.1', $this->stub->smtpPort());
        $m->SMTPOptions = $this->stub->sslOptions();
        $m->setFrom($this->stub->s('otherMailbox'));

        $this->expectException(MailerException::class);
        try {
            $m->send();
        } finally {
            self::assertStringContainsString('554 5.2.252 SendAsDenied', $this->log);
        }
    }
}
