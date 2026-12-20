<?php

declare(strict_types=1);

namespace M365Cutover\Symfony;

use M365Cutover\Graph\Attachment;
use M365Cutover\Graph\GraphClient;
use M365Cutover\Graph\Message;
use M365Cutover\M365Exception;
use Psr\EventDispatcher\EventDispatcherInterface;
use Psr\Log\LoggerInterface;
use Symfony\Component\Mailer\Exception\TransportException;
use Symfony\Component\Mailer\SentMessage;
use Symfony\Component\Mailer\Transport\AbstractTransport;
use Symfony\Component\Mime\Address;
use Symfony\Component\Mime\Email;

/** Symfony Mailer transport that sends through Microsoft Graph (DSN scheme m365+graph). */
final class GraphTransport extends AbstractTransport
{
    private ?string $lastPath = null;

    public function __construct(
        private readonly GraphClient $graph,
        private readonly ?string $mailbox = null,
        ?EventDispatcherInterface $dispatcher = null,
        ?LoggerInterface $logger = null,
    ) {
        parent::__construct($dispatcher, $logger);
    }

    public function __toString(): string
    {
        return 'm365+graph://'.($this->mailbox ?? 'sender');
    }

    /** "mime" or "draft" for the last message (for logs and tests). */
    public function lastPath(): ?string
    {
        return $this->lastPath;
    }

    protected function doSend(SentMessage $message): void
    {
        $original = $message->getOriginalMessage();
        $mailbox = $this->mailbox ?? $message->getEnvelope()->getSender()->getAddress();
        try {
            if ($original instanceof Email) {
                $this->lastPath = $this->graph->send($mailbox, $message->toString(), self::toMessage($original, $message->getMessageId()));
            } else {
                // A raw message has no structure to rebuild a draft from, so only the MIME path is possible.
                $this->lastPath = $this->graph->send($mailbox, $message->toString(), new Message('', '', false, []));
            }
        } catch (M365Exception $e) {
            throw new TransportException($e->getMessage(), $e->getCode(), $e);
        }
    }

    public static function toMessage(Email $email, ?string $messageId = null): Message
    {
        $addr = self::addresses(...);
        $html = $email->getHtmlBody();
        $text = $email->getTextBody();
        $atts = [];
        foreach ($email->getAttachments() as $part) {
            $atts[] = new Attachment(
                $part->getFilename() ?? 'attachment',
                $part->getMediaType().'/'.$part->getMediaSubtype(),
                $part->getBody(),
                'inline' === $part->getDisposition() ? $part->getContentId() : null,
            );
        }
        $from = $email->getFrom()[0] ?? null;

        return new Message(
            subject: (string) $email->getSubject(),
            body: null !== $html ? self::str($html) : self::str($text ?? ''),
            isHtml: null !== $html,
            to: $addr($email->getTo()),
            cc: $addr($email->getCc()),
            bcc: $addr($email->getBcc()),
            replyTo: $addr($email->getReplyTo()),
            from: null !== $from ? [$from->getAddress(), $from->getName()] : null,
            attachments: $atts,
            internetMessageId: $messageId,
        );
    }

    /**
     * @param Address[] $list
     *
     * @return list<array{0: string, 1: string}>
     */
    private static function addresses(array $list): array
    {
        $out = [];
        foreach ($list as $a) {
            $out[] = [$a->getAddress(), $a->getName()];
        }

        return $out;
    }

    /** @param resource|string $body */
    private static function str(mixed $body): string
    {
        if (\is_string($body)) {
            return $body;
        }
        rewind($body);

        return (string) stream_get_contents($body);
    }
}
