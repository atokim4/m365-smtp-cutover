<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

final class AccessToken
{
    public function __construct(
        public readonly string $token,
        /** Unix time the token was issued (our clock). */
        public readonly int $issuedAt,
        /** Unix time the token expires (issuedAt + expires_in). */
        public readonly int $expiresAt,
    ) {
    }

    /**
     * Fresh = still valid after a safety margin. The margin is 5 minutes, but never more than half the
     * token lifetime, so short-lived tokens are not refreshed on every call.
     */
    public function isFresh(int $now, int $maxSkew = 300): bool
    {
        $skew = min($maxSkew, intdiv(max(0, $this->expiresAt - $this->issuedAt), 2));

        return $now < $this->expiresAt - $skew;
    }

    /** @return array{token: string, issuedAt: int, expiresAt: int} */
    public function toArray(): array
    {
        return ['token' => $this->token, 'issuedAt' => $this->issuedAt, 'expiresAt' => $this->expiresAt];
    }

    /** @param array<mixed> $a */
    public static function fromArray(array $a): ?self
    {
        if (!\is_string($a['token'] ?? null) || !\is_int($a['issuedAt'] ?? null) || !\is_int($a['expiresAt'] ?? null)) {
            return null;
        }

        return new self($a['token'], $a['issuedAt'], $a['expiresAt']);
    }
}
