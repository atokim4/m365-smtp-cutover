<?php

declare(strict_types=1);

namespace M365Cutover\PHPMailer;

use M365Cutover\Graph\Attachment;
use M365Cutover\Graph\GraphClient;
use M365Cutover\Graph\Message;
use M365Cutover\M365Exception;
use PHPMailer\PHPMailer\PHPMailer;

/**
 * Sends a composed PHPMailer message through Microsoft Graph instead of SMTP.
 * Use it where SMTP AUTH stays off for good, or as a fallback when SMTP fails.
 */
final class GraphMailer
{
    public function __construct(private readonly GraphClient $graph, private readonly ?string $mailbox = null)
    {
    }

    /** @return string "mime" or "draft" */
    public function send(PHPMailer $mail): string
    {
        if (!$mail->preSend()) {
            throw new M365Exception('PHPMailer could not build the message: '.$mail->ErrorInfo);
        }
        $mailbox = $this->mailbox ?? $mail->From;

        return $this->graph->send($mailbox, $mail->getSentMIMEMessage(), self::toMessage($mail));
    }

    public static function toMessage(PHPMailer $mail): Message
    {
        $list = self::addresses(...);
        $atts = [];
        foreach ($mail->getAttachments() as $a) {
            if (!\is_array($a)) {
                continue;
            }
            $source = self::s($a[0] ?? null);
            if (true === ($a[5] ?? false)) {
                $bytes = $source;
            } else {
                $read = @file_get_contents($source);
                if (false === $read) {
                    throw new M365Exception("Cannot read attachment {$source}");
                }
                $bytes = $read;
            }
            $atts[] = new Attachment(self::s($a[2] ?? null), self::s($a[4] ?? null), $bytes, 'inline' === ($a[6] ?? null) ? self::s($a[7] ?? null) : null);
        }

        return new Message(
            subject: $mail->Subject,
            body: $mail->Body,
            isHtml: PHPMailer::CONTENT_TYPE_TEXT_HTML === $mail->ContentType || '' !== $mail->AltBody,
            to: $list($mail->getToAddresses()),
            cc: $list($mail->getCcAddresses()),
            bcc: $list($mail->getBccAddresses()),
            replyTo: $list($mail->getReplyToAddresses()),
            from: [$mail->From, $mail->FromName],
            attachments: $atts,
            internetMessageId: $mail->getLastMessageID(),
        );
    }

    /**
     * @param array<mixed> $list PHPMailer's [address, name] pairs
     *
     * @return list<array{0: string, 1: string}>
     */
    private static function addresses(array $list): array
    {
        $out = [];
        foreach ($list as $x) {
            if (\is_array($x)) {
                $out[] = [self::s($x[0] ?? null), self::s($x[1] ?? null)];
            }
        }

        return $out;
    }

    private static function s(mixed $v): string
    {
        return \is_scalar($v) ? (string) $v : '';
    }
}
