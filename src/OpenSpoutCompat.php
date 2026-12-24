<?php

namespace Rap2hpoutre\FastExcel;

use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Row;
use OpenSpout\Common\Entity\Style\Style;
use OpenSpout\Reader\CSV\Options as CsvReaderOptions;
use OpenSpout\Writer\CSV\Options as CsvWriterOptions;
use OpenSpout\Writer\XLSX\Entity\SheetView;
use OpenSpout\Writer\XLSX\Options as XlsxOptions;

/**
 * @internal
 */
final class OpenSpoutCompat
{
    public static function hasImmutableEntities(): bool
    {
        return !method_exists(Row::class, 'getCells');
    }

    /**
     * @param array{delimiter: string, enclosure: string, encoding: string, bom: bool} $configuration
     */
    public static function csvReaderOptions(CsvReaderOptions $options, array $configuration): CsvReaderOptions
    {
        if (self::hasImmutableEntities()) {
            return new CsvReaderOptions(
                FIELD_DELIMITER: $configuration['delimiter'],
                FIELD_ENCLOSURE: $configuration['enclosure'],
                ENCODING: $configuration['encoding'],
            );
        }

        $options->FIELD_DELIMITER = $configuration['delimiter'];
        $options->FIELD_ENCLOSURE = $configuration['enclosure'];
        $options->ENCODING = $configuration['encoding'];

        return $options;
    }

    /**
     * @param array{delimiter: string, enclosure: string, encoding: string, bom: bool} $configuration
     */
    public static function csvWriterOptions(CsvWriterOptions $options, array $configuration): CsvWriterOptions
    {
        if (self::hasImmutableEntities()) {
            return new CsvWriterOptions(
                FIELD_DELIMITER: $configuration['delimiter'],
                FIELD_ENCLOSURE: $configuration['enclosure'],
                SHOULD_ADD_BOM: $configuration['bom'],
            );
        }

        $options->FIELD_DELIMITER = $configuration['delimiter'];
        $options->FIELD_ENCLOSURE = $configuration['enclosure'];
        $options->SHOULD_ADD_BOM = $configuration['bom'];

        return $options;
    }

    public static function rightToLeftSheetView(): SheetView
    {
        if (self::hasImmutableEntities()) {
            return new SheetView(rightToLeft: true);
        }

        return (new SheetView())->setRightToLeft(true);
    }

    /**
     * @return Cell[]
     */
    public static function cells(Row $row): array
    {
        return self::hasImmutableEntities() ? $row->cells : $row->getCells();
    }

    public static function rowStyle(Row $row): ?Style
    {
        return self::hasImmutableEntities() ? null : $row->getStyle();
    }

    public static function cellStyle(Cell $cell): ?Style
    {
        return self::hasImmutableEntities() ? $cell->style : $cell->getStyle();
    }

    public static function wrapsText(?Style $style): bool
    {
        if ($style === null) {
            return false;
        }

        return self::hasImmutableEntities() ? (bool) $style->shouldWrapText : $style->shouldWrapText();
    }

    public static function appliesFont(?Style $style): bool
    {
        if ($style === null) {
            return false;
        }

        return self::hasImmutableEntities() ? $style->shouldApplyFont : $style->shouldApplyFont();
    }

    public static function isFontBold(Style $style): bool
    {
        return self::hasImmutableEntities() ? $style->fontBold : $style->isFontBold();
    }

    public static function fontSize(Style $style): int
    {
        if (self::hasImmutableEntities()) {
            return $style->fontSize;
        }

        return $style->hasSetFontSize() ? $style->getFontSize() : XlsxOptions::DEFAULT_FONT_SIZE;
    }
}
