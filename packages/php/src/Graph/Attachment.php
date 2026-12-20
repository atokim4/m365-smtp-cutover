<?php

declare(strict_types=1);

namespace M365Cutover\Graph;

final class Attachment
{
    public function __construct(
        public readonly string $name,
        public readonly string $contentType,
        public readonly string $bytes,
        public readonly ?string $contentId = null,
    ) {
    }

    public function size(): int
    {
        return \strlen($this->bytes);
    }
}
