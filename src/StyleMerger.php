<?php

namespace Rap2hpoutre\FastExcel;

use OpenSpout\Common\Entity\Style\Style;
use WeakMap;

/**
 * @internal
 */
final class StyleMerger
{
    /** @var array<string, mixed> */
    private array $defaults;

    private WeakMap $merged;

    public function __construct(private ?Style $fallback_style)
    {
        $this->defaults = $this->properties(new Style());
        $this->merged = new WeakMap();
    }

    public function merge(?Style $cell_style, ?Style $row_style): ?Style
    {
        $style = $cell_style ?? $row_style;
        if ($style === null) {
            return null;
        }

        $base = $cell_style === null ? null : $row_style;
        $base_key = $base ?? $this;
        $this->merged[$style] ??= new WeakMap();

        return $this->merged[$style][$base_key] ??= $this->mergeProperties($style, $base, $this->fallback_style);
    }

    private function mergeProperties(Style $style, ?Style ...$bases): Style
    {
        $properties = $this->properties($style);

        foreach (array_filter($bases) as $base) {
            foreach ($this->properties($base) as $name => $value) {
                if ($properties[$name] === $this->defaults[$name]) {
                    $properties[$name] = $value;
                }
            }
        }

        return new Style(...$properties);
    }

    /**
     * @return array<string, mixed>
     */
    private function properties(Style $style): array
    {
        $properties = get_object_vars($style);
        unset($properties['shouldApplyFont']);

        return $properties;
    }
}
