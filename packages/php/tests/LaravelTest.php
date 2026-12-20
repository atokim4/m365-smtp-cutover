<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use Illuminate\Support\Facades\Mail;
use M365Cutover\Laravel\M365MailServiceProvider;
use Orchestra\Testbench\TestCase;

/** Laravel 13 (Testbench) with MAIL_MAILER=m365 against the stubs. */
final class LaravelTest extends TestCase
{
    private Stub $stub;

    protected function setUp(): void
    {
        $this->stub = Stub::get();
        $this->stub->reset();
        parent::setUp();
        foreach (glob($this->app->storagePath('framework/cache/m365-mail').'/*') ?: [] as $f) {
            unlink($f);
        }
    }

    protected function getPackageProviders($app): array
    {
        return [M365MailServiceProvider::class];
    }

    protected function defineEnvironment($app): void
    {
        $s = Stub::get();
        $base = [
            'transport' => 'm365',
            'tenant_id' => $s->s('tenantId'),
            'client_id' => $s->s('clientId'),
            'client_secret' => $s->s('clientSecret'),
            'mailbox' => $s->s('mailbox'),
            'authority_host' => $s->s('authorityHost'),
        ];
        $app['config']->set('mail.default', 'm365');
        $app['config']->set('mail.mailers.m365', $base + ['via' => 'smtp', 'smtp_host' => '127.0.0.1', 'smtp_port' => $s->smtpPort(), 'cafile' => $s->caFile, 'peer_name' => 'localhost']);
        $app['config']->set('mail.mailers.m365graph', $base + ['via' => 'graph', 'graph_host' => $s->s('graphHost')]);
        $app['config']->set('mail.from', ['address' => $s->s('mailbox'), 'name' => 'Shop']);
    }

    public function testDefaultMailerSendsOverSmtpXoauth2(): void
    {
        Mail::raw('Your order shipped.', fn ($m) => $m->to('customer@example.org')->subject('Shipped'));
        Mail::raw('Your order arrived.', fn ($m) => $m->to('customer@example.org')->subject('Arrived'));
        $state = $this->stub->state();
        self::assertSame(['XOAUTH2', 'XOAUTH2'], array_column($state['outbox'], 'authMethod'));
        self::assertSame(1, $state['counters']['tokenRequests']);
        // Laravel keeps the SMTP connection open between the two mails: one AUTH.
        self::assertSame(1, $state['counters']['smtpAuthAttempts']);
        // Token cache defaults to storage/framework/cache/m365-mail so FPM workers share it.
        self::assertNotEmpty(glob($this->app->storagePath('framework/cache/m365-mail').'/*.json'));
    }

    public function testGraphMailer(): void
    {
        Mail::mailer('m365graph')->raw('Report', fn ($m) => $m->to('customer@example.org')->subject('Report'));
        self::assertSame('graph-sendMail', $this->stub->state()['outbox'][0]['authMethod']);
    }

    public function testZeroConfigFromEnv(): void
    {
        // When config/mail.php has no m365 mailer, the provider adds one built from M365_* env vars.
        $this->app['config']->set('mail.mailers.m365', null);
        (new M365MailServiceProvider($this->app))->register();
        self::assertSame('m365', $this->app['config']->get('mail.mailers.m365.transport'));
    }
}
