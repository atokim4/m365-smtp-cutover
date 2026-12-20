<?php

declare(strict_types=1);

namespace M365Cutover\Symfony;

use M365Cutover\Entra\TokenProvider;
use Symfony\Component\Mailer\Exception\UnexpectedResponseException;
use Symfony\Component\Mailer\Transport\Smtp\Auth\AuthenticatorInterface;
use Symfony\Component\Mailer\Transport\Smtp\EsmtpTransport;

/**
 * XOAUTH2 with a token from Entra instead of a static password. Symfony's own XOAuth2Authenticator sends
 * whatever string is in the DSN password, which stops working an hour later; this one asks the provider
 * at every AUTH, so reconnects in long-running workers (queue consumers) get a fresh token.
 * If the server rejects a token with 535 it renews once and retries on the same connection.
 */
final class EntraXoauth2Authenticator implements AuthenticatorInterface
{
    public function __construct(private readonly TokenProvider $tokens)
    {
    }

    public function getAuthKeyword(): string
    {
        return 'XOAUTH2';
    }

    public function authenticate(EsmtpTransport $client): void
    {
        $token = $this->tokens->getToken();
        try {
            $this->auth($client, $token);
        } catch (UnexpectedResponseException $e) {
            if (535 !== $e->getCode()) {
                throw $e;
            }
            $fresh = $this->tokens->getToken($token);
            if ($fresh === $token) {
                throw $e;
            }
            $this->auth($client, $fresh);
        }
    }

    private function auth(EsmtpTransport $client, string $token): void
    {
        $client->executeCommand('AUTH XOAUTH2 '.base64_encode('user='.$client->getUsername()."\x01auth=Bearer ".$token."\x01\x01")."\r\n", [235]);
    }
}
