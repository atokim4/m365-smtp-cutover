<?php

declare(strict_types=1);

namespace M365Cutover\Laravel;

use Illuminate\Contracts\Config\Repository;
use Illuminate\Mail\MailManager;
use Illuminate\Support\ServiceProvider;
use M365Cutover\Symfony\M365Transports;

/**
 * Adds a "m365" mail transport. With no config changes, MAIL_MAILER=m365 plus the M365_* variables works:
 *
 *   MAIL_MAILER=m365
 *   M365_TENANT_ID=...   M365_CLIENT_ID=...   M365_CLIENT_SECRET=...
 *   M365_MAILBOX=contact@yourdomain.com   M365_VIA=smtp   (or graph)
 */
final class M365MailServiceProvider extends ServiceProvider
{
    public function register(): void
    {
        $config = $this->app->make(Repository::class);
        if (null === $config->get('mail.mailers.m365')) {
            $config->set('mail.mailers.m365', [
                'transport' => 'm365',
                'via' => env('M365_VIA', 'smtp'),
                'tenant_id' => env('M365_TENANT_ID'),
                'client_id' => env('M365_CLIENT_ID'),
                'client_secret' => env('M365_CLIENT_SECRET'),
                'mailbox' => env('M365_MAILBOX', env('MAIL_FROM_ADDRESS')),
                'token_cache' => env('M365_TOKEN_CACHE'),
            ]);
        }
    }

    public function boot(): void
    {
        $this->callAfterResolving('mail.manager', function (MailManager $manager): void {
            $manager->extend('m365', function (array $config): \Symfony\Component\Mailer\Transport\TransportInterface {
                /** @var array<string, mixed> $config */
                if (empty($config['token_cache'])) {
                    // Shared across PHP-FPM workers so they reuse one token instead of fetching per request.
                    $config['token_cache'] = $this->app->storagePath('framework/cache/m365-mail');
                }

                return M365Transports::create($config);
            });
        });
    }
}
