<?php

declare(strict_types=1);

namespace M365Cutover\Graph;

use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Entra\TokenProvider;
use M365Cutover\Http\HttpClient;
use M365Cutover\Http\HttpResponse;
use M365Cutover\Http\StreamHttpClient;
use M365Cutover\M365Exception;

/**
 * Sends mail through Microsoft Graph with an app-only token (Mail.Send application permission).
 * Small mail goes as MIME to /sendMail; mail with an attachment of 3 MB or more (or over the 4 MB request cap)
 * goes as a draft + attachment upload sessions + /send. 429/503/504 are retried honouring Retry-After.
 */
final class GraphClient
{
    /** Graph refuses request bodies over 4 MB; MIME is sent base64-encoded, so keep that under this. */
    public const SENDMAIL_LIMIT = 4 * 1024 * 1024 - 64 * 1024;
    /** Attachments of 3 MB or more must go through an upload session. */
    public const LARGE_ATTACHMENT = 3 * 1024 * 1024;
    private const CHUNK = 3 * 1024 * 1024;

    private readonly HttpClient $http;
    private readonly string $host;
    /** @var \Closure(int): void */
    private readonly \Closure $sleep;

    /** @param (\Closure(int): void)|null $sleep receives seconds */
    public function __construct(
        private readonly TokenProvider $tokens,
        ?HttpClient $http = null,
        string $graphHost = 'https://graph.microsoft.com',
        private readonly int $maxRetries = 4,
        private readonly int $maxRetryWaitSeconds = 120,
        ?\Closure $sleep = null,
    ) {
        if (ClientCredentialsTokenProvider::GRAPH_SCOPE !== $tokens->scope()) {
            throw new M365Exception('GraphClient needs a token provider with scope '.ClientCredentialsTokenProvider::GRAPH_SCOPE.', got '.$tokens->scope());
        }
        $this->http = $http ?? new StreamHttpClient();
        $this->host = rtrim($graphHost, '/');
        $this->sleep = $sleep ?? static function (int $s): void { sleep($s); };
    }

    /**
     * Sends a message. $mime is the full RFC 5322 message; $message is the same mail broken into parts,
     * used only when the MIME path cannot carry it. Returns which path was used: "mime" or "draft".
     */
    public function send(string $mailbox, string $mime, Message $message): string
    {
        if (!$message->hasLargeAttachment()) {
            $b64 = base64_encode($mime);
            if (\strlen($b64) <= self::SENDMAIL_LIMIT) {
                $this->call('POST', '/v1.0/users/'.rawurlencode($mailbox).'/sendMail', $b64, 'text/plain');

                return 'mime';
            }
        }
        $this->sendViaDraft($mailbox, $message);

        return 'draft';
    }

    public function sendViaDraft(string $mailbox, Message $message): void
    {
        $user = '/v1.0/users/'.rawurlencode($mailbox);
        $draft = $this->call('POST', $user.'/messages', self::json($message->toGraph()), 'application/json');
        $id = $draft['id'] ?? null;
        if (!\is_string($id) || '' === $id) {
            throw new GraphException('Graph did not return a draft id.', 0, null);
        }
        $base = $user.'/messages/'.rawurlencode($id).'/attachments';
        foreach ($message->attachments as $a) {
            $inline = null !== $a->contentId ? ['contentId' => $a->contentId, 'isInline' => true] : [];
            if ($a->size() < self::LARGE_ATTACHMENT) {
                $this->call('POST', $base, self::json(['@odata.type' => '#microsoft.graph.fileAttachment', 'name' => $a->name, 'contentType' => $a->contentType, 'contentBytes' => base64_encode($a->bytes)] + $inline), 'application/json');
                continue;
            }
            $session = $this->call('POST', $base.'/createUploadSession', self::json(['AttachmentItem' => ['attachmentType' => 'file', 'name' => $a->name, 'size' => $a->size(), 'contentType' => $a->contentType] + $inline]), 'application/json');
            $uploadUrl = $session['uploadUrl'] ?? null;
            if (!\is_string($uploadUrl)) {
                throw new GraphException('Graph did not return an uploadUrl.', 0, null);
            }
            for ($off = 0; $off < $a->size(); $off += self::CHUNK) {
                $chunk = substr($a->bytes, $off, self::CHUNK);
                // The upload URL is pre-authorised; Graph rejects a bearer token on it.
                $this->raw('PUT', $uploadUrl, $chunk, [
                    'Content-Type' => 'application/octet-stream',
                    'Content-Range' => \sprintf('bytes %d-%d/%d', $off, $off + \strlen($chunk) - 1, $a->size()),
                ]);
            }
        }
        $this->call('POST', $user.'/messages/'.rawurlencode($id).'/send', '', null);
    }

    /** @return array<mixed> */
    private function call(string $method, string $path, string $body, ?string $contentType): array
    {
        $rejected = null;
        for ($try = 0; ; ++$try) {
            $token = $this->tokens->getToken($rejected);
            $headers = ['Authorization' => 'Bearer '.$token] + (null !== $contentType ? ['Content-Type' => $contentType] : []);
            try {
                return $this->raw($method, $this->host.$path, $body, $headers)->json();
            } catch (GraphException $e) {
                if (401 === $e->status && 0 === $try) {
                    $rejected = $token;
                    continue;
                }
                throw $e;
            }
        }
    }

    /** @param array<string, string> $headers */
    private function raw(string $method, string $url, string $body, array $headers): HttpResponse
    {
        for ($attempt = 0; ; ++$attempt) {
            $res = $this->http->request($method, $url, $headers, $body);
            if ($res->status >= 200 && $res->status < 300) {
                return $res;
            }
            $json = $res->json();
            $err = \is_array($json['error'] ?? null) ? $json['error'] : [];
            $code = \is_string($err['code'] ?? null) ? $err['code'] : null;
            $msg = \is_string($err['message'] ?? null) ? $err['message'] : substr($res->body, 0, 300);
            if (\in_array($res->status, [429, 503, 504], true) && $attempt < $this->maxRetries) {
                $ra = $res->header('retry-after');
                $wait = null !== $ra && ctype_digit(trim($ra)) ? (int) trim($ra) : 2 ** $attempt;
                if ($wait > $this->maxRetryWaitSeconds) {
                    throw new GraphException(\sprintf('Graph %d %s: Retry-After %ds is over the %ds wait cap', $res->status, $code ?? '', $wait, $this->maxRetryWaitSeconds), $res->status, $code);
                }
                ($this->sleep)($wait);
                continue;
            }
            $path = (string) parse_url($url, \PHP_URL_PATH);
            throw new GraphException(trim(\sprintf('Graph %s %s failed: %d %s %s', $method, $path, $res->status, $code ?? '', $msg)).self::hint($res->status, $code), $res->status, $code);
        }
    }

    private static function hint(int $status, ?string $code): string
    {
        return match (true) {
            403 === $status => ' Fix: grant the Mail.Send APPLICATION permission with admin consent (and check any application access policy scoping the app to mailboxes).',
            404 === $status && 'ErrorInvalidUser' === $code => ' Fix: the mailbox does not exist or is not licensed for Exchange Online.',
            default => '',
        };
    }

    /** @param array<mixed> $data */
    private static function json(array $data): string
    {
        return json_encode($data, \JSON_THROW_ON_ERROR | \JSON_UNESCAPED_SLASHES | \JSON_UNESCAPED_UNICODE);
    }
}
