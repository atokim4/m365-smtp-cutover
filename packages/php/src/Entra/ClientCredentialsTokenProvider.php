<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

use M365Cutover\Http\HttpClient;
use M365Cutover\Http\StreamHttpClient;
use M365Cutover\M365Exception;

/**
 * App-only (client credentials) access tokens from the Microsoft identity platform v2.0 endpoint.
 *
 * - Refreshes before expiry (5 min margin, at most half the lifetime).
 * - Single-flight: with FileTokenCache, concurrent PHP processes make one token request.
 * - getToken($rejected) renews only if the cached token is the one the server just rejected,
 *   so a burst of failures does not turn into a burst of token requests.
 */
final class ClientCredentialsTokenProvider implements TokenProvider
{
    public const SMTP_SCOPE = 'https://outlook.office365.com/.default';
    public const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

    private readonly HttpClient $http;
    private readonly TokenCache $cache;
    private readonly string $authorityHost;
    /** @var \Closure(): int */
    private readonly \Closure $clock;
    private int $requests = 0;

    /** @param (\Closure(): int)|null $clock */
    public function __construct(
        private readonly string $tenantId,
        private readonly string $clientId,
        #[\SensitiveParameter] private readonly string $clientSecret,
        private readonly string $scope = self::SMTP_SCOPE,
        ?TokenCache $cache = null,
        ?HttpClient $http = null,
        string $authorityHost = 'https://login.microsoftonline.com',
        ?\Closure $clock = null,
    ) {
        foreach (['tenantId' => $tenantId, 'clientId' => $clientId, 'clientSecret' => $clientSecret] as $name => $value) {
            if ('' === trim($value)) {
                throw new M365Exception("Missing {$name} for the Entra app registration.");
            }
        }
        if (\in_array(strtolower($tenantId), ['common', 'organizations', 'consumers'], true)) {
            throw new M365Exception("Tenant \"{$tenantId}\" cannot issue app-only tokens; use the Directory (tenant) ID.");
        }
        $this->cache = $cache ?? new InMemoryTokenCache();
        $this->http = $http ?? new StreamHttpClient();
        $this->authorityHost = rtrim($authorityHost, '/');
        $this->clock = $clock ?? static fn (): int => time();
    }

    public function scope(): string
    {
        return $this->scope;
    }

    /** Token requests this instance sent (for tests and diagnostics). */
    public function requestCount(): int
    {
        return $this->requests;
    }

    public function getToken(?string $rejected = null): string
    {
        $key = $this->cacheKey();
        $cached = $this->cache->get($key);
        if (null !== $cached && $cached->token !== $rejected && $cached->isFresh(($this->clock)())) {
            return $cached->token;
        }

        return $this->cache->synchronized($key, function () use ($key, $rejected): string {
            // Another process may have refreshed while we waited for the lock.
            $cached = $this->cache->get($key);
            if (null !== $cached && $cached->token !== $rejected && $cached->isFresh(($this->clock)())) {
                return $cached->token;
            }
            $token = $this->fetch();
            $this->cache->set($key, $token);

            return $token->token;
        });
    }

    private function fetch(): AccessToken
    {
        ++$this->requests;
        $url = \sprintf('%s/%s/oauth2/v2.0/token', $this->authorityHost, rawurlencode($this->tenantId));
        $now = ($this->clock)();
        $res = $this->http->request('POST', $url, ['Content-Type' => 'application/x-www-form-urlencoded', 'Accept' => 'application/json'], http_build_query([
            'grant_type' => 'client_credentials',
            'client_id' => $this->clientId,
            'client_secret' => $this->clientSecret,
            'scope' => $this->scope,
        ], '', '&', \PHP_QUERY_RFC3986));
        $body = $res->json();
        if ($res->status < 200 || $res->status >= 300) {
            throw EntraException::fromResponse($res->status, $body);
        }
        $token = $body['access_token'] ?? null;
        $expiresIn = $body['expires_in'] ?? null;
        if (!\is_string($token) || '' === $token || !is_numeric($expiresIn)) {
            throw new M365Exception('Entra token response has no access_token/expires_in.');
        }

        return new AccessToken($token, $now, $now + (int) $expiresIn);
    }

    private function cacheKey(): string
    {
        // The secret is part of the key so a rotated secret never reuses a token minted with the old one.
        return implode('|', [$this->authorityHost, $this->tenantId, $this->clientId, hash('sha256', $this->clientSecret), $this->scope]);
    }
}
