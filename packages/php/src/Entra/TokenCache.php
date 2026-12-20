<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

/**
 * Where access tokens live between requests. PHP-FPM runs many short processes, so the default
 * in-memory cache would fetch a token per request; FileTokenCache shares one token across processes.
 */
interface TokenCache
{
    public function get(string $key): ?AccessToken;

    public function set(string $key, AccessToken $token): void;

    public function delete(string $key): void;

    /**
     * Runs $fn while holding an exclusive lock for $key (across processes when the cache supports it),
     * so only one caller refreshes an expired token and the rest reuse it.
     *
     * @template T
     *
     * @param \Closure(): T $fn
     *
     * @return T
     */
    public function synchronized(string $key, \Closure $fn): mixed;
}
