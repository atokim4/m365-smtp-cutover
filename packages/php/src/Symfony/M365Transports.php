<?php

declare(strict_types=1);

namespace M365Cutover\Symfony;

use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Entra\FileTokenCache;
use M365Cutover\Entra\InMemoryTokenCache;
use M365Cutover\Entra\TokenCache;
use M365Cutover\Graph\GraphClient;
use M365Cutover\M365Exception;
use Psr\EventDispatcher\EventDispatcherInterface;
use Psr\Log\LoggerInterface;
use Symfony\Component\Mailer\Transport\Smtp\EsmtpTransport;
use Symfony\Component\Mailer\Transport\Smtp\Stream\SocketStream;
use Symfony\Component\Mailer\Transport\TransportInterface;

/**
 * Builds the two transports from one flat option array, shared by the DSN factory and the Laravel provider.
 *
 * Options: tenant_id, client_id, client_secret, mailbox (required); via = smtp|graph; token_cache = directory
 * path, "memory" or null (system temp dir); authority_host; smtp_host, smtp_port; graph_host;
 * verify_peer (bool), cafile, peer_name (for a private CA or a local stub only).
 */
final class M365Transports
{
    /** @param array<string, mixed> $o */
    public static function create(array $o, ?EventDispatcherInterface $dispatcher = null, ?LoggerInterface $logger = null): TransportInterface
    {
        return match (self::str($o, 'via', 'smtp')) {
            'smtp' => self::smtp($o, $dispatcher, $logger),
            'graph' => self::graph($o, $dispatcher, $logger),
            default => throw new M365Exception('Option "via" must be "smtp" or "graph".'),
        };
    }

    /** @param array<string, mixed> $o */
    public static function smtp(array $o, ?EventDispatcherInterface $dispatcher = null, ?LoggerInterface $logger = null): EsmtpTransport
    {
        $tokens = self::provider($o, ClientCredentialsTokenProvider::SMTP_SCOPE);
        $port = (int) self::str($o, 'smtp_port', '587');
        // Port 587 = STARTTLS (tls null lets Symfony upgrade); 465 is not offered by smtp.office365.com.
        $transport = new EsmtpTransport(self::str($o, 'smtp_host', 'smtp.office365.com'), $port, null, $dispatcher, $logger, null, [new EntraXoauth2Authenticator($tokens)]);
        $transport->setRequireTls(true);
        $transport->setUsername(self::required($o, 'mailbox'));

        $stream = $transport->getStream();
        if ($stream instanceof SocketStream) {
            $opts = $stream->getStreamOptions();
            $ssl = \is_array($opts['ssl'] ?? null) ? $opts['ssl'] : [];
            if (isset($o['verify_peer']) && !filter_var($o['verify_peer'], \FILTER_VALIDATE_BOOLEAN)) {
                $ssl['verify_peer'] = false;
                $ssl['verify_peer_name'] = false;
            }
            if ('' !== $cafile = self::str($o, 'cafile', '')) {
                $ssl['cafile'] = $cafile;
            }
            if ('' !== $peer = self::str($o, 'peer_name', '')) {
                $ssl['peer_name'] = $peer;
            }
            $opts['ssl'] = $ssl;
            $stream->setStreamOptions($opts);
        }

        return $transport;
    }

    /** @param array<string, mixed> $o */
    public static function graph(array $o, ?EventDispatcherInterface $dispatcher = null, ?LoggerInterface $logger = null): GraphTransport
    {
        $client = new GraphClient(self::provider($o, ClientCredentialsTokenProvider::GRAPH_SCOPE), null, self::str($o, 'graph_host', 'https://graph.microsoft.com'));

        return new GraphTransport($client, self::required($o, 'mailbox'), $dispatcher, $logger);
    }

    /** @param array<string, mixed> $o */
    private static function provider(array $o, string $scope): ClientCredentialsTokenProvider
    {
        return new ClientCredentialsTokenProvider(
            self::required($o, 'tenant_id'),
            self::required($o, 'client_id'),
            self::required($o, 'client_secret'),
            $scope,
            self::cache($o),
            null,
            self::str($o, 'authority_host', 'https://login.microsoftonline.com'),
        );
    }

    /** @param array<string, mixed> $o */
    private static function cache(array $o): TokenCache
    {
        $c = self::str($o, 'token_cache', '');

        return match ($c) {
            'memory' => new InMemoryTokenCache(),
            '' => new FileTokenCache(),
            default => new FileTokenCache($c),
        };
    }

    /** @param array<string, mixed> $o */
    private static function required(array $o, string $key): string
    {
        $v = self::str($o, $key, '');
        if ('' === $v) {
            throw new M365Exception("Missing mailer option \"{$key}\".");
        }

        return $v;
    }

    /** @param array<string, mixed> $o */
    private static function str(array $o, string $key, string $default): string
    {
        $v = $o[$key] ?? null;

        return \is_scalar($v) && '' !== (string) $v ? (string) $v : $default;
    }
}
