<?php

declare(strict_types=1);

namespace M365Cutover\PHPMailer;

use M365Cutover\Entra\ClientCredentialsTokenProvider;
use M365Cutover\Entra\TokenProvider;
use M365Cutover\M365Exception;
use PHPMailer\PHPMailer\OAuthTokenProvider;
use PHPMailer\PHPMailer\PHPMailer;

/**
 * PHPMailer XOAUTH2 token source for Microsoft 365 using app-only (client credentials) tokens:
 * no user sign-in, no refresh token to store, no league/oauth2-client.
 *
 *     $mail = new PHPMailer(true);
 *     ClientCredentialsOAuth::configure($mail, $provider, 'contact@yourdomain.com');
 */
final class ClientCredentialsOAuth implements OAuthTokenProvider
{
    private ?string $lastToken = null;

    public function __construct(private readonly TokenProvider $tokens, private readonly string $mailbox)
    {
        if (ClientCredentialsTokenProvider::SMTP_SCOPE !== $tokens->scope()) {
            throw new M365Exception('SMTP XOAUTH2 needs scope '.ClientCredentialsTokenProvider::SMTP_SCOPE.', got '.$tokens->scope());
        }
    }

    public function getOauth64(): string
    {
        $this->lastToken = $this->tokens->getToken();

        return base64_encode('user='.$this->mailbox."\x01auth=Bearer ".$this->lastToken."\x01\x01");
    }

    /**
     * Call after a send failed with 535 so the next attempt gets a new token
     * (PHPMailer itself does not retry XOAUTH2).
     */
    public function rejectLastToken(): void
    {
        if (null !== $this->lastToken) {
            $this->tokens->getToken($this->lastToken);
        }
    }

    /**
     * Points an existing PHPMailer at smtp.office365.com:587 with STARTTLS and XOAUTH2.
     * AuthType must be set explicitly: when it is left empty PHPMailer picks LOGIN before XOAUTH2.
     */
    public static function configure(PHPMailer $mail, TokenProvider $tokens, string $mailbox, string $host = 'smtp.office365.com', int $port = 587): self
    {
        $oauth = new self($tokens, $mailbox);
        $mail->isSMTP();
        $mail->Host = $host;
        $mail->Port = $port;
        $mail->SMTPSecure = PHPMailer::ENCRYPTION_STARTTLS;
        $mail->SMTPAuth = true;
        $mail->AuthType = 'XOAUTH2';
        $mail->Username = $mailbox;
        $mail->Password = '';
        $mail->setOAuth($oauth);

        return $oauth;
    }
}
