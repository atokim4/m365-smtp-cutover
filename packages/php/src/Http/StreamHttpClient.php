<?php

declare(strict_types=1);

namespace M365Cutover\Http;

use M365Cutover\M365Exception;

/**
 * Dependency-free HTTP client on PHP streams, so the package works on shared hosting
 * without curl or Guzzle. Non-2xx responses are returned, not thrown.
 */
final class StreamHttpClient implements HttpClient
{
    public function __construct(private readonly float $timeout = 30.0)
    {
    }

    public function request(string $method, string $url, array $headers = [], string $body = ''): HttpResponse
    {
        $lines = [];
        foreach ($headers as $k => $v) {
            if (preg_match('/[\r\n]/', $k.$v)) {
                throw new M365Exception('Header values must not contain line breaks.');
            }
            $lines[] = $k.': '.$v;
        }
        if ('' !== $body || \in_array($method, ['POST', 'PUT', 'PATCH'], true)) {
            $lines[] = 'Content-Length: '.\strlen($body);
        }
        $context = stream_context_create([
            'http' => [
                'method' => $method,
                'header' => implode("\r\n", $lines),
                'content' => $body,
                'ignore_errors' => true,
                'timeout' => $this->timeout,
                'protocol_version' => 1.1,
                'follow_location' => 0,
            ],
            'ssl' => ['verify_peer' => true, 'verify_peer_name' => true],
        ]);

        $error = null;
        set_error_handler(static function (int $no, string $msg) use (&$error): bool {
            $error = $msg;

            return true;
        });
        try {
            $stream = fopen($url, 'r', false, $context);
            if (false === $stream) {
                throw new M365Exception(\sprintf('HTTP %s %s failed: %s', $method, self::redact($url), $error ?? 'connection error'));
            }
            $meta = stream_get_meta_data($stream);
            $content = stream_get_contents($stream);
            fclose($stream);
        } finally {
            restore_error_handler();
        }

        /** @var list<string> $raw */
        $raw = $meta['wrapper_data'] ?? [];
        $status = 0;
        $parsed = [];
        foreach ($raw as $line) {
            if (preg_match('#^HTTP/\S+\s+(\d{3})#', $line, $m)) {
                $status = (int) $m[1];
                $parsed = []; // keep only the last response's headers
                continue;
            }
            $pos = strpos($line, ':');
            if (false !== $pos) {
                $parsed[strtolower(trim(substr($line, 0, $pos)))] = trim(substr($line, $pos + 1));
            }
        }

        return new HttpResponse($status, $parsed, false === $content ? '' : $content);
    }

    private static function redact(string $url): string
    {
        return (string) preg_replace('/\?.*$/', '?…', $url);
    }
}
