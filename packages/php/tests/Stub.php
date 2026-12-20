<?php

declare(strict_types=1);

namespace M365Cutover\Tests;

/**
 * Runs the protocol stubs (Entra v2.0 token endpoint, SMTP 587 with STARTTLS, Graph) from the Node package
 * as a child process and drives them through the control plane. Sample tenant only; NOT Microsoft 365.
 */
final class Stub
{
    private static ?self $instance = null;

    /** @var resource */
    private $proc;
    /** @var array<string, mixed> */
    public array $info;
    public string $caFile;

    private function __construct()
    {
        $cli = \dirname(__DIR__, 3).'/dist/stub/cli.js';
        if (!is_file($cli)) {
            throw new \RuntimeException("Build the Node package first (npm run build): {$cli} is missing");
        }
        $proc = proc_open(['node', $cli], [0 => ['pipe', 'r'], 1 => ['pipe', 'w'], 2 => STDERR], $pipes);
        if (!\is_resource($proc)) {
            throw new \RuntimeException('Cannot start the stub');
        }
        $this->proc = $proc;
        $line = fgets($pipes[1]);
        if (false === $line) {
            throw new \RuntimeException('Stub printed nothing');
        }
        $this->info = json_decode($line, true, 512, \JSON_THROW_ON_ERROR);
        $this->caFile = tempnam(sys_get_temp_dir(), 'm365-stub-ca');
        file_put_contents($this->caFile, $this->info['tlsCert']);
    }

    public static function get(): self
    {
        if (null === self::$instance) {
            self::$instance = new self();
            register_shutdown_function(static function (): void {
                self::$instance?->stop();
            });
        }

        return self::$instance;
    }

    public function stop(): void
    {
        @unlink($this->caFile);
        proc_terminate($this->proc);
        proc_close($this->proc);
    }

    public function s(string $key): string
    {
        return (string) $this->info[$key];
    }

    public function smtpPort(): int
    {
        return (int) $this->info['smtpPort'];
    }

    /** Back to the sample tenant defaults: basic auth off for the tenant, 1 h tokens, original secret, empty outbox. */
    public function reset(): void
    {
        $this->control('reset-outbox');
        $this->control('policy', ['basicAuth' => 'disabled-tenant']);
        $this->control('lifetime', ['seconds' => 3599]);
        $this->control('rotate', ['clientId' => $this->s('clientId'), 'secret' => $this->s('clientSecret')]);
    }

    /** @param array<string, mixed> $body */
    public function control(string $route, array $body = []): void
    {
        $ctx = stream_context_create(['http' => ['method' => 'POST', 'header' => 'Content-Type: application/json', 'content' => json_encode($body), 'ignore_errors' => true]]);
        $res = file_get_contents($this->s('control').'/'.$route, false, $ctx);
        if (false === $res || !str_contains($res, '"ok":true')) {
            throw new \RuntimeException("control {$route} failed: ".var_export($res, true));
        }
    }

    /** @return array{counters: array<string, int>, basicAuth: string, outbox: list<array<string, mixed>>} */
    public function state(): array
    {
        return json_decode((string) file_get_contents($this->s('control').'/state'), true, 512, \JSON_THROW_ON_ERROR);
    }

    /** SMTP transport options that trust the stub's self-signed certificate. */
    public function sslOptions(): array
    {
        return ['ssl' => ['cafile' => $this->caFile, 'peer_name' => 'localhost', 'verify_peer' => true, 'verify_peer_name' => true]];
    }
}
