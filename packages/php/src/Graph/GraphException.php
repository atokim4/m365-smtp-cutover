<?php

declare(strict_types=1);

namespace M365Cutover\Graph;

use M365Cutover\M365Exception;

final class GraphException extends M365Exception
{
    public function __construct(string $message, public readonly int $status, public readonly ?string $graphCode)
    {
        parent::__construct($message, $status);
    }
}
