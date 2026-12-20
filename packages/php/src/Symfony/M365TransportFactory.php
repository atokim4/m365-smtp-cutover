<?php

declare(strict_types=1);

namespace M365Cutover\Symfony;

use Symfony\Component\Mailer\Exception\UnsupportedSchemeException;
use Symfony\Component\Mailer\Transport\AbstractTransportFactory;
use Symfony\Component\Mailer\Transport\Dsn;
use Symfony\Component\Mailer\Transport\TransportInterface;

/**
 * MAILER_DSN=m365+smtp://CLIENT_ID:CLIENT_SECRET@default?tenant=TENANT_ID&mailbox=contact@example.com
 * MAILER_DSN=m365+graph://CLIENT_ID:CLIENT_SECRET@default?tenant=TENANT_ID&mailbox=contact@example.com
 * URL-encode the secret (Entra secrets often contain "~" and "."; "~" is fine, but "+", "/" and "=" are not).
 */
final class M365TransportFactory extends AbstractTransportFactory
{
    public function create(Dsn $dsn): TransportInterface
    {
        $scheme = $dsn->getScheme();
        if (!\in_array($scheme, $this->getSupportedSchemes(), true)) {
            throw new UnsupportedSchemeException($dsn, 'm365', $this->getSupportedSchemes());
        }
        $o = [
            'via' => 'm365+graph' === $scheme ? 'graph' : 'smtp',
            'tenant_id' => $dsn->getOption('tenant'),
            'client_id' => $this->getUser($dsn),
            'client_secret' => $this->getPassword($dsn),
            'mailbox' => $dsn->getOption('mailbox'),
            'token_cache' => $dsn->getOption('token_cache'),
            'authority_host' => $dsn->getOption('authority_host'),
            'graph_host' => $dsn->getOption('graph_host'),
            'verify_peer' => $dsn->getOption('verify_peer'),
            'cafile' => $dsn->getOption('cafile'),
            'peer_name' => $dsn->getOption('peer_name'),
        ];
        if ('default' !== $dsn->getHost()) {
            $o['smtp_host'] = $dsn->getHost();
        }
        if (null !== $dsn->getPort()) {
            $o['smtp_port'] = $dsn->getPort();
        }

        return M365Transports::create($o, $this->dispatcher, $this->logger);
    }

    /** @return list<string> */
    protected function getSupportedSchemes(): array
    {
        return ['m365+smtp', 'm365+graph'];
    }
}
