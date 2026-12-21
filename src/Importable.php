<?php

namespace Rap2hpoutre\FastExcel;

use Illuminate\Support\Collection;
use Illuminate\Support\LazyCollection;
use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Row;
use OpenSpout\Reader\SheetInterface;
use OpenSpout\Writer\Common\AbstractOptions;

/**
 * Trait Importable.
 *
 * @property int        $start_row
 * @property ?int       $header_row
 * @property ?int       $end_row
 * @property ?int       $end_column
 * @property int[]|null $only_columns
 * @property bool       $transpose
 * @property bool       $with_header
 */
trait Importable
{
    /**
     * @var int|string
     */
    private $sheet_number = 1;

    /**
     * @var bool
     */
    private $with_sheet_context = false;

    /**
     * @param AbstractOptions $options
     *
     * @return mixed
     */
    abstract protected function setOptions(&$options);

    /**
     * @param string|\Symfony\Component\HttpFoundation\File\UploadedFile $path
     * @param callable|null                                              $callback
     *
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\IOException
     *
     * @return Collection
     */
    public function import($path, ?callable $callback = null)
    {
        $reader = $this->reader($path);

        try {
            foreach ($reader->getSheetIterator() as $key => $sheet) {
                if ($this->sheetMatches($key, $sheet)) {
                    $collection = $this->importSheet($sheet, $callback);
                    break;
                }
            }
        } finally {
            $reader->close();
        }

        return collect($collection ?? []);
    }

    /**
     * Import file lazily using LazyCollection for memory efficiency.
     *
     * @param string|\Symfony\Component\HttpFoundation\File\UploadedFile $path
     * @param callable|null                                              $callback
     *
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\IOException
     *
     * @return LazyCollection
     */
    public function importLazy($path, ?callable $callback = null)
    {
        return new LazyCollection(function () use ($path, $callback) {
            $reader = $this->reader($path);

            try {
                foreach ($reader->getSheetIterator() as $key => $sheet) {
                    if (!$this->sheetMatches($key, $sheet)) {
                        continue;
                    }
                    if ($this->transpose) {
                        // Fallback to non-lazy processing when transposing
                        throw new \Exception('Transposing is not supported with lazy import.');
                    }

                    yield from $this->importSheetGenerator($sheet, $callback);
                    break;
                }
            } finally {
                $reader->close();
            }
        });
    }

    /**
     * Whether the given sheet is the one selected via sheet().
     * Selection accepts a 1-based index (int) or a sheet name (string).
     *
     * @param int            $key
     * @param SheetInterface $sheet
     *
     * @return bool
     */
    private function sheetMatches(int $key, SheetInterface $sheet): bool
    {
        if (is_string($this->sheet_number)) {
            return $this->sheet_number === $sheet->getName();
        }

        return (int) $this->sheet_number === $key;
    }

    /**
     * @param string|\Symfony\Component\HttpFoundation\File\UploadedFile $path
     * @param callable|null                                              $callback
     *
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\IOException
     *
     * @return Collection
     */
    public function importSheets($path, ?callable $callback = null)
    {
        $reader = $this->reader($path);

        $collections = [];

        try {
            foreach ($reader->getSheetIterator() as $sheet) {
                if ($this->with_sheets_names) {
                    $collections[$sheet->getName()] = $this->importSheet($sheet, $callback);
                } else {
                    $collections[] = $this->importSheet($sheet, $callback);
                }
            }
        } finally {
            $reader->close();
        }

        return new SheetCollection($collections);
    }

    /**
     * @param string|object $path
     *
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Common\Exception\IOException
     *
     * @return \OpenSpout\Reader\ReaderInterface
     */
    private function reader($path)
    {
        $type = $this->readerType($path);

        $options = match ($type) {
            'csv'   => new \OpenSpout\Reader\CSV\Options(),
            'ods'   => new \OpenSpout\Reader\ODS\Options(),
            default => new \OpenSpout\Reader\XLSX\Options(),
        };

        $this->setOptions($options);

        $reader = match ($type) {
            'csv'   => new \OpenSpout\Reader\CSV\Reader($options),
            'ods'   => new \OpenSpout\Reader\ODS\Reader($options),
            default => new \OpenSpout\Reader\XLSX\Reader($options),
        };

        $reader->open($this->readerPath($path));

        return $reader;
    }

    /**
     * Resolve the reader type (csv|ods|xlsx) for the given path or uploaded file.
     *
     * Files uploaded through a form are stored under an extension-less temporary
     * path (e.g. /tmp/phpXXXX), so the type cannot be guessed from the path alone.
     * In that case we rely on the uploaded file's original extension / mime type,
     * falling back to sniffing the file contents.
     *
     * @param string|object $path
     *
     * @return string
     */
    private function readerType($path): string
    {
        // Illuminate/Symfony UploadedFile (duck-typed to avoid a hard dependency).
        if (is_object($path) && method_exists($path, 'getClientOriginalExtension')) {
            $extension = strtolower((string) $path->getClientOriginalExtension());
            if (in_array($extension, ['csv', 'ods', 'xlsx'], true)) {
                return $extension;
            }

            $mime = method_exists($path, 'getClientMimeType') ? (string) $path->getClientMimeType() : '';

            return $this->readerTypeFromMime($mime, $this->readerPath($path));
        }

        $path = (string) $path;

        if (str_ends_with($path, 'csv')) {
            return 'csv';
        }
        if (str_ends_with($path, 'ods')) {
            return 'ods';
        }
        if (str_ends_with($path, 'xlsx')) {
            return 'xlsx';
        }

        // No recognizable extension (e.g. an uploaded temp file): sniff the contents.
        return $this->readerTypeFromMime($this->guessMimeType($path), $path);
    }

    /**
     * Map a mime type to a reader type, sniffing the file as a last resort.
     *
     * @param string $mime
     * @param string $path
     *
     * @return string
     */
    private function readerTypeFromMime(string $mime, string $path): string
    {
        $mime = strtolower($mime);

        if (str_contains($mime, 'csv')) {
            return 'csv';
        }
        if (str_contains($mime, 'opendocument.spreadsheet')) {
            return 'ods';
        }
        if (str_contains($mime, 'spreadsheetml') || str_contains($mime, 'officedocument')) {
            return 'xlsx';
        }

        return $this->sniffReaderType($mime, $path);
    }

    /**
     * Determine the reader type when the mime type is inconclusive by inspecting
     * the file contents.
     *
     * @param string $mime
     * @param string $path
     *
     * @return string
     */
    private function sniffReaderType(string $mime, string $path): string
    {
        // XLSX and ODS are zip archives; distinguish them by peeking inside.
        if (is_file($path) && $this->isZipArchive($path)) {
            return $this->zipContains($path, 'mimetype', 'opendocument.spreadsheet') ? 'ods' : 'xlsx';
        }

        // Plain delimited text with no zip signature: treat as CSV.
        if ($mime === '' || str_starts_with($mime, 'text/')) {
            return 'csv';
        }

        return 'xlsx';
    }

    /**
     * @param string|object $path
     *
     * @return string
     */
    private function readerPath($path): string
    {
        if (is_object($path) && method_exists($path, 'getPathname')) {
            return (string) $path->getPathname();
        }

        return (string) $path;
    }

    /**
     * @param string $path
     *
     * @return string
     */
    private function guessMimeType($path): string
    {
        if (is_file($path) && function_exists('mime_content_type')) {
            $mime = @mime_content_type($path);
            if ($mime !== false) {
                return $mime;
            }
        }

        return '';
    }

    /**
     * @param string $path
     *
     * @return bool
     */
    private function isZipArchive($path): bool
    {
        $handle = @fopen($path, 'rb');
        if ($handle === false) {
            return false;
        }
        $signature = fread($handle, 2);
        fclose($handle);

        return $signature === 'PK';
    }

    /**
     * Check whether a zip entry's content contains a given needle.
     *
     * @param string $path
     * @param string $entry
     * @param string $needle
     *
     * @return bool
     */
    private function zipContains($path, $entry, $needle): bool
    {
        if (!class_exists(\ZipArchive::class)) {
            return false;
        }

        $zip = new \ZipArchive();
        if ($zip->open($path) !== true) {
            return false;
        }
        $content = $zip->getFromName($entry);
        $zip->close();

        return is_string($content) && str_contains($content, $needle);
    }

    /**
     * @param array $array
     *
     * @return array
     */
    private function transposeCollection(array $array)
    {
        $collection = [];

        foreach ($array as $row => $columns) {
            foreach ($columns as $column => $value) {
                $collection[$column][$row] = $value;
            }
        }

        return $collection;
    }

    /**
     * Read the values of a row, optionally filtered by only_columns or end_column.
     *
     * only_columns picks specific positions (and can skip a middle gap).
     * end_column truncates after a given column. Filtering happens before values
     * are read so trailing formatted-empty cells are not materialised.
     *
     * @param Row $rowAsObject
     *
     * @return array
     */
    private function rowValues(Row $rowAsObject): array
    {
        $cells = $rowAsObject->getCells();

        if ($this->only_columns !== null) {
            return array_map(function (int $column) use ($cells) {
                $cell = $cells[$column - 1] ?? null;
                if ($cell === null) {
                    return null;
                }

                return match (true) {
                    $cell instanceof Cell\FormulaCell => $cell->getComputedValue(),
                    default                           => $cell->getValue(),
                };
            }, $this->only_columns);
        }

        if ($this->end_column !== null) {
            $cells = array_slice($cells, 0, $this->end_column);
        }

        return array_map(function (Cell $cell) {
            return match (true) {
                $cell instanceof Cell\FormulaCell => $cell->getComputedValue(),
                default                           => $cell->getValue(),
            };
        }, $cells);
    }

    /**
     * The 1-based index of the row holding the headers.
     *
     * Defaults to start_row, which is the historical behaviour: starting at row
     * N also takes the headers from row N. headerRow() decouples the two so the
     * headers can be read from their real position while data starts further
     * down the file.
     *
     * @return int
     */
    private function headerRowIndex(): int
    {
        return $this->header_row ?? $this->start_row;
    }

    /**
     * The 1-based index of the first row treated as data.
     *
     * The header row is never data, so when headers are enabled the first data
     * row is at least the row after them — even if start_row points at or above
     * the header row.
     *
     * @return int
     */
    private function firstDataRowIndex(): int
    {
        if (!$this->with_header) {
            return $this->start_row;
        }

        return max($this->start_row, $this->headerRowIndex() + 1);
    }

    /**
     * Normalize a row according to start_row and headers.
     * - Updates $headers and $count_header when encountering header row.
     * - Pads/truncates rows to header size when headers exist.
     * - Returns combined associative row when headers exist, or the raw row when not.
     * - Returns null to skip processing (header row itself, or any row that is not data).
     *
     * @param int   $key
     * @param array $row
     * @param array $headers
     * @param int   $count_header
     *
     * @return array|null
     */
    private function normalizeRow(int $key, array $row, array &$headers, int &$count_header): ?array
    {
        // Capture the header row before the data-range check: with headerRow()
        // it can sit above start_row, so it must not be skipped as "too early".
        if ($this->with_header && $key === $this->headerRowIndex()) {
            $headers = $this->uniqueHeaders($this->toStrings($row));
            $count_header = count($headers);

            return null; // skip header row
        }

        if ($key < $this->firstDataRowIndex()) {
            return null;
        }

        if ($this->with_header) {
            if ($count_header > $count_row = count($row)) {
                $row = array_merge($row, array_fill(0, $count_header - $count_row, null));
            } elseif ($count_header < $count_row = count($row)) {
                $row = array_slice($row, 0, $count_header);
            }
        }

        return empty($headers) ? $row : array_combine($headers, $row);
    }

    /**
     * @param SheetInterface $sheet
     * @param callable|null  $callback
     *
     * @return array
     */
    private function importSheet(SheetInterface $sheet, ?callable $callback = null)
    {
        if ($this->end_row === 0) {
            return [];
        }

        $headers = [];
        $collection = [];
        $count_header = 0;
        $sheetName = $sheet->getName();
        $count_rows = 0;

        foreach ($sheet->getRowIterator() as $key => $rowAsObject) {
            $current = $this->normalizeRow($key, $this->rowValues($rowAsObject), $headers, $count_header);
            if ($current === null) {
                continue;
            }

            if ($callback) {
                $result = $this->with_sheet_context ? $callback($sheetName, $current) : $callback($current);
                if ($result) {
                    $collection[] = $result;
                }
            } else {
                $collection[] = $current;
            }

            if ($this->end_row !== null && ++$count_rows >= $this->end_row) {
                break;
            }
        }

        if ($this->transpose) {
            return $this->transposeCollection($collection);
        }

        return $collection;
    }

    /**
     * Create a generator that lazily yields imported rows from a sheet.
     *
     * @param SheetInterface $sheet
     * @param callable|null  $callback
     *
     * @return \Generator
     */
    private function importSheetGenerator(SheetInterface $sheet, ?callable $callback = null): \Generator
    {
        if ($this->end_row === 0) {
            return;
        }

        $headers = [];
        $count_header = 0;
        $count_rows = 0;

        foreach ($sheet->getRowIterator() as $key => $rowAsObject) {
            $current = $this->normalizeRow($key, $this->rowValues($rowAsObject), $headers, $count_header);
            if ($current === null) {
                continue;
            }

            if ($callback) {
                $result = $callback($current);
                if ($result) {
                    yield $result;
                }
            } else {
                yield $current;
            }

            if ($this->end_row !== null && ++$count_rows >= $this->end_row) {
                break;
            }
        }
    }

    /**
     * @param array $values
     *
     * @return array
     */
    private function toStrings($values)
    {
        foreach ($values as &$value) {
            if ($value instanceof \DateTimeInterface) {
                $value = $value->format('Y-m-d H:i:s');
            } elseif ($value) {
                $value = (string) $value;
            }
        }

        return $values;
    }

    /**
     * Make header names usable as array keys. Empty headers get a positional
     * name (`column_N`, using the sheet column number) and duplicated headers
     * are de-duplicated: the first occurrence is kept and later ones get a
     * numeric suffix (`Name`, `Name_2`). Without this, columns that share a
     * name collide in array_combine() and their values are silently lost.
     *
     * @param array $headers
     *
     * @return array
     */
    private function uniqueHeaders(array $headers)
    {
        $used = [];
        foreach ($headers as $index => $header) {
            $header = (string) $header;
            if ($header === '') {
                // Prefer the original sheet column (1-based) when an allowlist
                // remapped positions, so onlyColumns(['B']) yields column_2.
                $columnNumber = $this->only_columns[$index] ?? ($index + 1);
                $header = 'column_'.$columnNumber;
            }

            $base = $header;
            $suffix = 1;
            while (isset($used[$header])) {
                $suffix++;
                $header = $base.'_'.$suffix;
            }

            $used[$header] = true;
            $headers[$index] = $header;
        }

        return $headers;
    }
}
