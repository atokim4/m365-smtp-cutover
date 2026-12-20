<?php

declare(strict_types=1);

namespace M365Cutover\Entra;

use M365Cutover\M365Exception;

/**
 * Token cache shared by every PHP process on the host: JSON file per key, written atomically,
 * plus an flock()ed lock file so N workers that see an expired token make 1 token request.
 * Files are created 0600 inside a 0700 directory because they hold bearer tokens.
 */
final class FileTokenCache implements TokenCache
{
    private readonly string $dir;

    public function __construct(?string $dir = null)
    {
        $this->dir = rtrim($dir ?? sys_get_temp_dir().\DIRECTORY_SEPARATOR.'m365-token-cache-'.self::owner(), \DIRECTORY_SEPARATOR);
    }

    public function get(string $key): ?AccessToken
    {
        $raw = @file_get_contents($this->path($key, 'json'));
        if (false === $raw || '' === $raw) {
            return null;
        }
        $data = json_decode($raw, true);

        return \is_array($data) ? AccessToken::fromArray($data) : null;
    }

    public function set(string $key, AccessToken $token): void
    {
        $this->ensureDir();
        $file = $this->path($key, 'json');
        $tmp = $file.'.'.bin2hex(random_bytes(6)).'.tmp';
        $old = umask(0077);
        try {
            if (false === file_put_contents($tmp, json_encode($token->toArray(), \JSON_THROW_ON_ERROR))) {
                throw new M365Exception("Cannot write token cache file in {$this->dir}");
            }
        } finally {
            umask($old);
        }
        if (!rename($tmp, $file)) {
            @unlink($tmp);
            throw new M365Exception("Cannot move token cache file into place in {$this->dir}");
        }
    }

    public function delete(string $key): void
    {
        @unlink($this->path($key, 'json'));
    }

    public function synchronized(string $key, \Closure $fn): mixed
    {
        $this->ensureDir();
        $old = umask(0077);
        $lock = fopen($this->path($key, 'lock'), 'c');
        umask($old);
        if (false === $lock) {
            throw new M365Exception("Cannot open token cache lock in {$this->dir}");
        }
        try {
            if (!flock($lock, \LOCK_EX)) {
                throw new M365Exception("Cannot lock token cache in {$this->dir}");
            }

            return $fn();
        } finally {
            flock($lock, \LOCK_UN);
            fclose($lock);
        }
    }

    private function path(string $key, string $ext): string
    {
        return $this->dir.\DIRECTORY_SEPARATOR.hash('sha256', $key).'.'.$ext;
    }

    private function ensureDir(): void
    {
        if (is_dir($this->dir)) {
            return;
        }
        if (!@mkdir($this->dir, 0700, true) && !is_dir($this->dir)) {
            throw new M365Exception("Cannot create token cache directory {$this->dir}");
        }
    }

    private static function owner(): string
    {
        return \function_exists('posix_geteuid') ? (string) posix_geteuid() : substr(hash('sha256', (string) get_current_user()), 0, 8);
    }
}
