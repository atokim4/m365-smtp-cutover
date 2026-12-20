<?php

declare(strict_types=1);

namespace M365Cutover\Graph;

/** The parts of a mail Graph needs for the draft + upload-session path. */
final class Message
{
    /**
     * @param list<array{0: string, 1?: string}> $to         [address, name?]
     * @param list<array{0: string, 1?: string}> $cc
     * @param list<array{0: string, 1?: string}> $bcc
     * @param list<array{0: string, 1?: string}> $replyTo
     * @param array{0: string, 1?: string}|null  $from
     * @param list<Attachment>                   $attachments
     */
    public function __construct(
        public readonly string $subject,
        public readonly string $body,
        public readonly bool $isHtml,
        public readonly array $to,
        public readonly array $cc = [],
        public readonly array $bcc = [],
        public readonly array $replyTo = [],
        public readonly ?array $from = null,
        public readonly array $attachments = [],
        public readonly ?string $internetMessageId = null,
    ) {
    }

    public function hasLargeAttachment(): bool
    {
        foreach ($this->attachments as $a) {
            if ($a->size() >= GraphClient::LARGE_ATTACHMENT) {
                return true;
            }
        }

        return false;
    }

    /** @return array<string, mixed> Graph message resource without attachments */
    public function toGraph(): array
    {
        $r = self::recipients(...);
        $m = [
            'subject' => $this->subject,
            'body' => ['contentType' => $this->isHtml ? 'HTML' : 'Text', 'content' => $this->body],
            'toRecipients' => $r($this->to),
            'ccRecipients' => $r($this->cc),
            'bccRecipients' => $r($this->bcc),
            'replyTo' => $r($this->replyTo),
        ];
        if (null !== $this->from) {
            $m['from'] = $r([$this->from])[0];
        }
        if (null !== $this->internetMessageId) {
            $m['internetMessageId'] = '<'.trim($this->internetMessageId, '<>').'>';
        }

        return $m;
    }

    /**
     * @param list<array{0: string, 1?: string}> $list
     *
     * @return list<array{emailAddress: array{name?: string, address: string}}>
     */
    private static function recipients(array $list): array
    {
        $out = [];
        foreach ($list as $a) {
            $out[] = ['emailAddress' => isset($a[1]) && '' !== $a[1] ? ['name' => $a[1], 'address' => $a[0]] : ['address' => $a[0]]];
        }

        return $out;
    }
}
