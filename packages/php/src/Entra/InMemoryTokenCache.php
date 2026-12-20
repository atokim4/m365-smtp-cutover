<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

/** Per-process cache. Fine for CLI workers and long-running daemons; use FileTokenCache under PHP-FPM. */
final class InMemoryTokenCache implements TokenCache
{
    /** @var array<string, AccessToken> */
    private array $tokens = [];

    public function get(string $key): ?AccessToken
    {
        return $this->tokens[$key] ?? null;
    }

    public function set(string $key, AccessToken $token): void
    {
        $this->tokens[$key] = $token;
    }

    public function delete(string $key): void
    {
        unset($this->tokens[$key]);
    }

    public function synchronized(string $key, \Closure $fn): mixed
    {
        return $fn();
    }
}
