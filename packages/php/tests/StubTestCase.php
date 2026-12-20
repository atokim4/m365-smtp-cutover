<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Entra\TokenCache;
use PHPUnit\Framework\TestCase;

abstract class StubTestCase extends TestCase
{
    protected Stub $stub;

    protected function setUp(): void
    {
        $this->stub = Stub::get();
        $this->stub->reset();
    }

    protected function provider(string $scope = ClientCredentialsTokenProvider::SMTP_SCOPE, ?TokenCache $cache = null, ?string $secret = null, ?\Closure $clock = null): ClientCredentialsTokenProvider
    {
        return new ClientCredentialsTokenProvider(
            $this->stub->s('tenantId'),
            $this->stub->s('clientId'),
            $secret ?? $this->stub->s('clientSecret'),
            $scope,
            $cache,
            null,
            $this->stub->s('authorityHost'),
            $clock,
        );
    }

    /** @return list<array<string, mixed>> */
    protected function outbox(): array
    {
        return $this->stub->state()['outbox'];
    }

    protected function counter(string $name): int
    {
        return $this->stub->state()['counters'][$name];
    }
}
