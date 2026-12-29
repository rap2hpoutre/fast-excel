<?php

namespace Rap2hpoutre\FastExcel\Tests;

use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Row;
use OpenSpout\Common\Entity\Style\Style;
use PHPUnit\Framework\TestCase as BaseTestCase;
use Rap2hpoutre\FastExcel\OpenSpoutCompat;

/**
 * Class TestCase.
 */
class TestCase extends BaseTestCase
{
    /**
     * Temporary files created during a test; removed in tearDown().
     *
     * @var string[]
     */
    private $tempFiles = [];

    protected function tearDown(): void
    {
        foreach ($this->tempFiles as $file) {
            if (is_file($file)) {
                @unlink($file);
            }
        }
        $this->tempFiles = [];

        parent::tearDown();
    }

    /**
     * @return \Illuminate\Support\Collection
     */
    protected function collection()
    {
        return collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2'],
            ['col1' => 'row2 col1', 'col2' => ''],
            ['col1' => 'row3 col1', 'col2' => 'row3 col2'],
        ]);
    }

    /**
     * Path under the system temp dir, tracked for automatic cleanup.
     *
     * @param string $prefix
     *
     * @return string
     */
    protected function tempXlsx(string $prefix = 'test'): string
    {
        $path = sys_get_temp_dir().'/fastexcel-'.$prefix.'-'.uniqid('', true).'.xlsx';
        $this->tempFiles[] = $path;

        return $path;
    }

    /**
     * @param array<string, mixed> $properties
     */
    protected function style(array $properties): Style
    {
        if (OpenSpoutCompat::hasImmutableEntities()) {
            return new Style(...$properties);
        }

        $style = new Style();
        foreach ($properties as $name => $value) {
            $style->{'set'.ucfirst($name)}($value);
        }

        return $style;
    }

    /**
     * @param array<int, mixed> $values
     * @param array<int, Style> $styles
     */
    protected function styledRow(array $values, array $styles): Row
    {
        return new Row(array_map(
            fn ($value, $key) => Cell::fromValue($value, $styles[$key] ?? null),
            $values,
            array_keys($values)
        ));
    }
}
