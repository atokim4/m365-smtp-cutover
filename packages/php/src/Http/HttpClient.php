<?php

declare(strict_types=1);

namespace M365Cutover\Http;

interface HttpClient
{
    /** @param array<string, string> $headers */
    public function request(string $method, string $url, array $headers = [], string $body = ''): HttpResponse;
}
