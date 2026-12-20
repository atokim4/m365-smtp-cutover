<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

use M365Cutover\M365Exception;

/** A failed token request, with the AADSTS code and a plain-language fix for the common ones. */
final class EntraException extends M365Exception
{
    private const HINTS = [
        7000215 => 'The client secret is wrong. Use the secret VALUE (shown once when created), not the secret ID, and check it was not rotated.',
        7000222 => 'The client secret has expired. Create a new one under App registrations > Certificates & secrets and update the app config.',
        7000218 => 'No client secret was sent. Set the client secret in the mailer config.',
        700016 => 'The client ID is not found in this tenant. Check the Application (client) ID and the tenant ID belong together.',
        90002 => 'The tenant was not found. Use the Directory (tenant) ID GUID or the tenant domain.',
        900023 => 'App-only tokens need a real tenant ID; "common" and "organizations" do not work with client credentials.',
        1002012 => 'Wrong scope. Use https://outlook.office365.com/.default for SMTP and https://graph.microsoft.com/.default for Graph.',
        70003 => 'Only the client_credentials grant is supported by this provider.',
    ];

    public function __construct(
        string $message,
        public readonly int $httpStatus,
        public readonly ?string $error,
        public readonly ?int $aadstsCode,
    ) {
        parent::__construct($message, $httpStatus);
    }

    /** @param array<mixed> $body */
    public static function fromResponse(int $status, array $body): self
    {
        $error = \is_string($body['error'] ?? null) ? $body['error'] : null;
        $desc = \is_string($body['error_description'] ?? null) ? $body['error_description'] : '';
        $code = null;
        if (\is_array($body['error_codes'] ?? null) && \is_int($body['error_codes'][0] ?? null)) {
            $code = $body['error_codes'][0];
        } elseif (preg_match('/AADSTS(\d+)/', $desc, $m)) {
            $code = (int) $m[1];
        }
        // Keep the first sentence of the description; the rest is trace and correlation ids.
        $short = '' === $desc ? '' : (string) preg_replace('/\s+Trace ID:.*$/s', '', $desc);
        $hint = null !== $code ? (self::HINTS[$code] ?? null) : null;
        $msg = \sprintf('Entra token request failed (HTTP %d%s%s)%s%s', $status, null !== $error ? ', '.$error : '', null !== $code ? ', AADSTS'.$code : '', '' !== $short ? ': '.$short : '', null !== $hint ? ' Fix: '.$hint : '');

        return new self($msg, $status, $error, $code);
    }
}
