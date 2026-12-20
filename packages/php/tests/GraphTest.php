<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Graph\GraphClient;
use M365Cutover\Graph\GraphException;
use M365Cutover\M365Exception;
use M365Cutover\PHPMailer\GraphMailer;
use M365Cutover\Symfony\GraphTransport;
use M365Cutover\Symfony\M365TransportFactory;
use PHPMailer\PHPMailer\PHPMailer;
use Symfony\Component\Mailer\Transport;
use Symfony\Component\Mime\Email;

final class GraphTest extends StubTestCase
{
    /** @var list<int> */
    private array $sleeps = [];

    private function client(int $maxRetries = 4, int $maxWait = 120): GraphClient
    {
        return new GraphClient(
            $this->provider(ClientCredentialsTokenProvider::GRAPH_SCOPE),
            null,
            $this->stub->s('graphHost'),
            $maxRetries,
            $maxWait,
            function (int $s): void { $this->sleeps[] = $s; },
        );
    }

    private function email(): Email
    {
        return (new Email())->from($this->stub->s('mailbox'))->to('customer@example.org')->subject('Report')->html('<p>Monthly report</p>');
    }

    public function testSmallMailGoesAsMime(): void
    {
        $t = new GraphTransport($this->client(), $this->stub->s('mailbox'));
        $t->send($this->email());
        self::assertSame('mime', $t->lastPath());
        self::assertSame('graph-sendMail', $this->outbox()[0]['authMethod']);
    }

    public function testFiveMegabyteAttachmentUsesUploadSession(): void
    {
        $t = new GraphTransport($this->client(), $this->stub->s('mailbox'));
        $t->send($this->email()->attach(random_bytes(5 * 1024 * 1024), 'scan.pdf', 'application/pdf'));
        self::assertSame('draft', $t->lastPath());
        $out = $this->outbox();
        self::assertSame('graph-draft', $out[0]['authMethod']);
        self::assertSame([['name' => 'scan.pdf', 'size' => 5 * 1024 * 1024, 'via' => 'upload-session']], $out[0]['attachments']);
    }

    public function testThrottlingHonoursRetryAfter(): void
    {
        $this->stub->control('throttle', ['count' => 2, 'retryAfter' => 3]);
        (new GraphTransport($this->client(), $this->stub->s('mailbox')))->send($this->email());
        self::assertSame([3, 3], $this->sleeps);
        self::assertCount(1, $this->outbox());
    }

    public function testRetryAfterOverTheCapFailsFast(): void
    {
        $this->stub->control('throttle', ['count' => 1, 'retryAfter' => 600]);
        try {
            $this->client(maxWait: 60)->send($this->stub->s('mailbox'), "Subject: x\r\n\r\nx", GraphMailer::toMessage(new PHPMailer()));
            self::fail('expected GraphException');
        } catch (GraphException $e) {
            self::assertSame(429, $e->status);
            self::assertSame([], $this->sleeps);
        }
    }

    public function testSmtpScopedProviderIsRefused(): void
    {
        $this->expectException(M365Exception::class);
        new GraphClient($this->provider(ClientCredentialsTokenProvider::SMTP_SCOPE));
    }

    public function testPHPMailerMessageThroughGraphWithLargeAttachment(): void
    {
        $m = new PHPMailer(true);
        $m->setFrom($this->stub->s('mailbox'), 'Billing');
        $m->addAddress('customer@example.org', 'Customer');
        $m->addCC('accounts@example.org');
        $m->Subject = 'Statement';
        $m->isHTML(true);
        $m->Body = '<p>Statement attached</p>';
        $m->addStringAttachment(random_bytes(4 * 1024 * 1024), 'statement.pdf', PHPMailer::ENCODING_BASE64, 'application/pdf');
        $m->addStringAttachment('a,b', 'small.csv', PHPMailer::ENCODING_BASE64, 'text/csv');

        self::assertSame('draft', (new GraphMailer($this->client()))->send($m));
        $sent = $this->outbox()[0];
        self::assertSame(['customer@example.org', 'accounts@example.org'], $sent['to']);
        self::assertSame(['upload-session', 'inline'], array_column($sent['attachments'], 'via'));
    }

    public function testGraphDsn(): void
    {
        $s = $this->stub;
        $dsn = \sprintf('m365+graph://%s:%s@default?tenant=%s&mailbox=%s&authority_host=%s&graph_host=%s&token_cache=memory',
            $s->s('clientId'), rawurlencode($s->s('clientSecret')), $s->s('tenantId'), rawurlencode($s->s('mailbox')), rawurlencode($s->s('authorityHost')), rawurlencode($s->s('graphHost')));
        (new Transport([new M365TransportFactory()]))->fromString($dsn)->send($this->email());
        self::assertSame('graph-sendMail', $this->outbox()[0]['authMethod']);
    }
}
