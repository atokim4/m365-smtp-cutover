<?php

declare(strict_types=1);

namespace M365Cutover\Http;

final class HttpResponse
{
    /** @param array<string, string> $headers lower-cased header names */
    public function __construct(
        public readonly int $status,
        public readonly array $headers,
        public readonly string $body,
    ) {
    }

    public function header(string $name): ?string
    {
        return $this->headers[strtolower($name)] ?? null;
    }

    /** @return array<mixed> */
    public function json(): array
    {
        if ('' === $this->body) {
            return [];
        }
        $data = json_decode($this->body, true);

        return \is_array($data) ? $data : [];
    }
}
