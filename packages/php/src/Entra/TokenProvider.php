<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

interface TokenProvider
{
    /**
     * Returns a valid access token. Pass the token the server just rejected to force a renewal;
     * if the cache already holds a newer one, that one is returned without a new request.
     */
    public function getToken(?string $rejected = null): string;

    public function scope(): string;
}
