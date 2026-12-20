<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

use M365Cutover\Entra\AccessToken;
use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Entra\EntraException;
use M365Cutover\Entra\FileTokenCache;
use M365Cutover\Entra\InMemoryTokenCache;
use M365Cutover\M365Exception;

final class TokenProviderTest extends StubTestCase
{
    public function testRefreshesBeforeExpiryNotOnEveryCall(): void
    {
        $this->stub->control('lifetime', ['seconds' => 600]);
        $now = 1_000_000;
        $p = $this->provider(clock: static function () use (&$now): int { return $now; });

        $a = $p->getToken();
        $now += 299; // margin is min(300 s, lifetime/2) = 300 s
        self::assertSame($a, $p->getToken());
        $now += 2;
        self::assertNotSame($a, $p->getToken());
        self::assertSame(2, $p->requestCount());
    }

    public function testRejectedTokenIsRenewedOnce(): void
    {
        $p = $this->provider();
        $a = $p->getToken();
        $b = $p->getToken($a);
        self::assertNotSame($a, $b);
        // A second caller reporting the same old token gets the new one without another request.
        self::assertSame($b, $p->getToken($a));
        self::assertSame(2, $p->requestCount());
    }

    public function testRotatedSecretGivesAadsts7000215WithAFix(): void
    {
        $this->stub->control('rotate', ['clientId' => $this->stub->s('clientId'), 'secret' => 'new-secret-after-rotation']);
        try {
            $this->provider()->getToken();
            self::fail('expected EntraException');
        } catch (EntraException $e) {
            self::assertSame(401, $e->httpStatus);
            self::assertSame(7000215, $e->aadstsCode);
            self::assertStringContainsString('secret VALUE', $e->getMessage());
            self::assertStringNotContainsString('Trace ID', $e->getMessage());
        }
    }

    public function testWrongScopeGivesAadsts1002012(): void
    {
        $this->expectException(EntraException::class);
        $this->expectExceptionMessage('AADSTS1002012');
        $this->provider('https://outlook.office365.com/SMTP.Send')->getToken();
    }

    public function testCommonTenantIsRejectedBeforeAnyRequest(): void
    {
        $this->expectException(M365Exception::class);
        new ClientCredentialsTokenProvider('common', 'id', 'secret');
    }

    public function testAccessTokenMarginIsCappedAtHalfTheLifetime(): void
    {
        $t = new AccessToken('x', 100, 160); // 60 s token: margin 30 s
        self::assertTrue($t->isFresh(129));
        self::assertFalse($t->isFresh(130));
    }

    /**
     * PHP-FPM: every request is its own process. N workers that start with an empty cache:
     * per-process cache = N token requests, FileTokenCache = 1.
     *
     * @return iterable<string, array{string, int}>
     */
    public static function caches(): iterable
    {
        yield 'in-memory (per process)' => ['memory', 8];
        yield 'file cache with flock' => ['file', 1];
    }

    #[\PHPUnit\Framework\Attributes\DataProvider('caches')]
    public function testConcurrentProcesses(string $kind, int $expectedRequests): void
    {
        if (!\function_exists('pcntl_fork')) {
            self::markTestSkipped('needs pcntl');
        }
        $dir = sys_get_temp_dir().'/m365-race-'.bin2hex(random_bytes(4));
        mkdir($dir);
        $go = $dir.'/go';
        $workers = 8;
        $pids = [];
        for ($i = 0; $i < $workers; ++$i) {
            $pid = pcntl_fork();
            if (0 === $pid) {
                try {
                    while (!is_file($go)) {
                        usleep(500);
                    }
                    $cache = 'file' === $kind ? new FileTokenCache($dir.'/cache') : new InMemoryTokenCache();
                    file_put_contents("{$dir}/token-{$i}", $this->provider(cache: $cache)->getToken());
                } finally {
                    // Die without running shutdown handlers: they belong to the parent (one of them stops the stub).
                    posix_kill(posix_getpid(), \SIGKILL);
                }
            }
            $pids[] = $pid;
        }
        touch($go);
        foreach ($pids as $pid) {
            pcntl_waitpid($pid, $status);
        }
        $tokens = array_map(static fn (int $i): string => (string) @file_get_contents("{$dir}/token-{$i}"), range(0, $workers - 1));
        self::assertNotContains('', $tokens, 'every worker got a token');
        self::assertSame($expectedRequests, $this->counter('tokenRequests'));
        self::assertCount($expectedRequests, array_unique($tokens));
        if ('file' === $kind) {
            self::assertSame('0600', substr(\sprintf('%o', fileperms((string) glob($dir.'/cache/*.json')[0])), -4));
        }
        exec('rm -rf '.escapeshellarg($dir));
    }
}
