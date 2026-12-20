<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use M365Cutover\Entra\AccessToken;
use M365Cutover\Entra\InMemoryTokenCache;
use M365Cutover\Symfony\EntraXoauth2Authenticator;
use M365Cutover\Symfony\M365TransportFactory;
use Symfony\Component\Mailer\Exception\TransportException;
use Symfony\Component\Mailer\Transport;
use Symfony\Component\Mailer\Transport\Smtp\Auth\XOAuth2Authenticator;
use Symfony\Component\Mailer\Transport\Smtp\EsmtpTransport;
use Symfony\Component\Mime\Email;

/** Unmodified symfony/mailer (the transport Laravel uses) against the SMTP stub. */
final class SymfonyMailerTest extends StubTestCase
{
    private function email(): Email
    {
        return (new Email())->from($this->stub->s('mailbox'))->to('customer@example.org')->subject('Invoice 42')->text('Your invoice is attached.');
    }

    private function esmtp(array $authenticators): EsmtpTransport
    {
        $t = new EsmtpTransport('127.0.0.1', $this->stub->smtpPort(), null, null, null, null, $authenticators);
        $t->getStream()->setStreamOptions($this->stub->sslOptions());
        $t->setUsername($this->stub->s('mailbox'));

        return $t;
    }

    public function testStockSmtpDsnWithPasswordFailsWith535_5_7_139(): void
    {
        $dsn = \sprintf('smtp://%s:%s@127.0.0.1:%d?verify_peer=0', rawurlencode($this->stub->s('mailbox')), $this->stub->s('password'), $this->stub->smtpPort());
        try {
            Transport::fromDsn($dsn)->send($this->email());
            self::fail('expected 535');
        } catch (TransportException $e) {
            self::assertSame(535, $e->getCode());
            self::assertStringContainsString('5.7.139', $e->getMessage());
        }
        self::assertSame([], $this->outbox());
    }

    public function testM365SmtpDsnSendsWithXoauth2(): void
    {
        $s = $this->stub;
        $dsn = \sprintf(
            'm365+smtp://%s:%s@127.0.0.1:%d?tenant=%s&mailbox=%s&authority_host=%s&token_cache=memory&cafile=%s&peer_name=localhost',
            $s->s('clientId'), rawurlencode($s->s('clientSecret')), $s->smtpPort(), $s->s('tenantId'), rawurlencode($s->s('mailbox')), rawurlencode($s->s('authorityHost')), rawurlencode($s->caFile),
        );
        $transport = (new Transport([new M365TransportFactory()]))->fromString($dsn);
        $transport->send($this->email());
        $transport->send($this->email()->subject('Invoice 43'));

        $out = $this->outbox();
        self::assertCount(2, $out);
        self::assertSame('XOAUTH2', $out[0]['authMethod']);
        self::assertSame(1, $this->counter('tokenRequests'));
    }

    public function testStaticTokenInStockXoauth2AuthenticatorDiesWhenTokenIsBad(): void
    {
        // What many guides suggest: put an access token in the DSN password. It works until the token expires.
        $t = $this->esmtp([new XOAuth2Authenticator()]);
        $t->setPassword('expired-or-revoked-token');
        $this->expectException(TransportException::class);
        $this->expectExceptionCode(535);
        $t->send($this->email());
    }

    public function testRejectedCachedTokenIsRenewedOnceOnTheSameConnection(): void
    {
        $cache = new InMemoryTokenCache();
        $provider = $this->provider(cache: $cache);
        // Poison the cache with a token that still looks fresh (revoked, or minted for another tenant).
        $key = (new \ReflectionMethod($provider, 'cacheKey'))->invoke($provider);
        $cache->set($key, new AccessToken('revoked-token', time(), time() + 3600));

        $this->esmtp([new EntraXoauth2Authenticator($provider)])->send($this->email());

        self::assertCount(1, $this->outbox());
        self::assertSame(1, $this->counter('tokenRequests'));
        self::assertSame(2, $this->counter('smtpAuthAttempts'));
    }
}
