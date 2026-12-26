<?php

namespace Rap2hpoutre\FastExcel\Tests;

use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Style\Color;
use OpenSpout\Common\Entity\Style\Style;
use OpenSpout\Common\Exception\IOException;
use OpenSpout\Reader\XLSX\Options;
use Rap2hpoutre\FastExcel\FastExcel;
use Rap2hpoutre\FastExcel\SheetCollection;

/**
 * Class FastExcelTest.
 */
class FastExcelTest extends TestCase
{
    /**
     * @throws IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     */
    public function testExportXlsxWithDates()
    {
        $collection = collect([
            ['col1' => new \DateTimeImmutable('1980-09-18 00:00:00.000000')],
            ['col1' => new \DateTimeImmutable('2018-07-02 00:00:00.000000')],
        ]);

        $file = __DIR__.'/test-dates-export.xlsx';
        (new FastExcel(clone $collection))
            ->setColumnStyles([
                0 => (new Style())->setFormat('mm/dd/yyyy'),
            ])
            ->export($file);

        $this->assertEquals($collection, (new FastExcel())->import($file));
        unlink($file);
    }

    /**
     * A row value may be an OpenSpout Cell instance; it must be written
     * through as-is instead of being dropped or stringified.
     *
     * @throws IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     */
    public function testExportWithCellInstances()
    {
        $collection = collect([
            ['col1' => Cell::fromValue('hello'), 'col2' => 'world'],
            ['col1' => 'foo', 'col2' => Cell::fromValue('bar')],
        ]);

        $file = __DIR__.'/test-cell-instances.xlsx';
        (new FastExcel(clone $collection))->export($file);

        $this->assertEquals([
            ['col1' => 'hello', 'col2' => 'world'],
            ['col1' => 'foo', 'col2' => 'bar'],
        ], (new FastExcel())->import($file)->toArray());
        unlink($file);
    }

    /**
     * Cell instances must also survive the styled export path (setColumnStyles).
     *
     * @throws IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     */
    public function testExportWithCellInstancesAndColumnStyles()
    {
        $collection = collect([
            ['col1' => Cell::fromValue('hello'), 'col2' => 'world'],
        ]);

        $file = __DIR__.'/test-cell-instances-styled.xlsx';
        (new FastExcel(clone $collection))
            ->setColumnStyles([
                1 => (new Style())->setFontBold(),
            ])
            ->export($file);

        $this->assertEquals([
            ['col1' => 'hello', 'col2' => 'world'],
        ], (new FastExcel())->import($file)->toArray());
        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testTransposeImport()
    {
        $collection = (new FastExcel())->transpose()->import(__DIR__.'/test1.xlsx');

        $this->assertEquals([
            'col1' => ['row1 col1', 'row2 col1', 'row3 col1'],
            'col2' => ['row1 col2', '', 'row3 col2'],
        ], $collection->toArray());
    }

    /**
     * @throws IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     */
    public function testTransposeExport()
    {
        $file = __DIR__.'/test-transpose-export.xlsx';
        (new FastExcel($this->collection()))->transpose()->export($file);

        // Each original column becomes a row; the header holds the original row indexes.
        $this->assertEquals([
            [0 => 'row1 col1', 1 => 'row2 col1', 2 => 'row3 col1'],
            [0 => 'row1 col2', 1 => '', 2 => 'row3 col2'],
        ], (new FastExcel())->import($file)->toArray());
        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportXlsx()
    {
        $collection = (new FastExcel())->import(__DIR__.'/test1.xlsx');
        $this->assertEquals($this->collection(), $collection);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportCsv()
    {
        $original_collection = $this->collection();

        $collection = (new FastExcel())->import(__DIR__.'/test2.csv');
        $this->assertEquals($original_collection, $collection);

        $collection = (new FastExcel())->configureCsv(';')->import(__DIR__.'/test1.csv');
        $this->assertEquals($original_collection, $collection);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    private function export($file)
    {
        $original_collection = $this->collection();

        (new FastExcel(clone $original_collection))->export($file);
        $this->assertEquals($original_collection, (new FastExcel())->import($file));
        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testExportXlsx()
    {
        $this->export(__DIR__.'/test2.xlsx');
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testExportCsv()
    {
        $this->export(__DIR__.'/test3.csv');
    }

    /**
     * Export data given as any Traversable (e.g. an Iterator), not only a
     * Collection, Generator or array.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testExportFromTraversable()
    {
        // ArrayIterator is a Traversable that is neither a Generator nor a Collection.
        $data = new \ArrayIterator($this->collection()->toArray());

        $file = (new FastExcel($data))->export(__DIR__.'/test2.xlsx');
        $this->assertEquals($this->collection(), (new FastExcel())->import(__DIR__.'/test2.xlsx'));

        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testExcelImportWithCallback()
    {
        $collection = (new FastExcel())->import(__DIR__.'/test1.xlsx', function ($value) {
            return [
                'test' => $value['col1'],
            ];
        });
        $this->assertEquals(
            collect([['test' => 'row1 col1'], ['test' => 'row2 col1'], ['test' => 'row3 col1']]),
            $collection
        );

        $collection = (new FastExcel())->import(__DIR__.'/test1.xlsx', function ($value) {
            return new Dumb($value['col1']);
        });
        $this->assertEquals(
            collect([new Dumb('row1 col1'), new Dumb('row2 col1'), new Dumb('row3 col1')]),
            $collection
        );
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testExcelExportWithCallback()
    {
        (new FastExcel(clone $this->collection()))->export(__DIR__.'/test2.xlsx', function ($value) {
            return [
                'test' => $value['col1'],
            ];
        });
        $this->assertEquals(
            collect([['test' => 'row1 col1'], ['test' => 'row2 col1'], ['test' => 'row3 col1']]),
            (new FastExcel())->import(__DIR__.'/test2.xlsx')
        );
        unlink(__DIR__.'/test2.xlsx');
    }

    /**
     * Columns whose key starts with an underscore are excluded from the file
     * (both header and data), so they can be used for callback-only logic.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testExportExcludesUnderscorePrefixedColumns()
    {
        $file = __DIR__.'/test_underscore.xlsx';
        $collection = collect([
            ['name' => 'Alice', '_secret' => 'hidden1', 'age' => '30'],
            ['name' => 'Bob', '_secret' => 'hidden2', 'age' => '25'],
        ]);

        (new FastExcel(clone $collection))->hideColumnsPrefixedWith()->export($file);

        $imported = (new FastExcel())->import($file);

        $this->assertEquals(
            collect([
                ['name' => 'Alice', 'age' => '30'],
                ['name' => 'Bob', 'age' => '25'],
            ]),
            $imported
        );

        foreach ($imported as $row) {
            $this->assertArrayNotHasKey('_secret', $row);
            $this->assertArrayHasKey('name', $row);
            $this->assertArrayHasKey('age', $row);
        }

        unlink($file);
    }

    /**
     * Hiding is opt-in: without hideColumnsPrefixedWith(), a legitimate column
     * whose name starts with an underscore (e.g. Mongo's _id) is still exported.
     */
    public function testExportKeepsUnderscorePrefixedColumnsByDefault()
    {
        $file = __DIR__.'/test_underscore_default.xlsx';
        $collection = collect([
            ['_id' => '507f1f77', 'name' => 'Alice'],
            ['_id' => '507f191e', 'name' => 'Bob'],
        ]);

        (new FastExcel(clone $collection))->export($file);

        $this->assertEquals($collection, (new FastExcel())->import($file));

        unlink($file);
    }

    public function testExportHidesColumnsWithCustomPrefix()
    {
        $file = __DIR__.'/test_underscore_custom.xlsx';
        $collection = collect([
            ['name' => 'Alice', 'tmp_score' => '9', '_id' => '1'],
            ['name' => 'Bob', 'tmp_score' => '7', '_id' => '2'],
        ]);

        (new FastExcel(clone $collection))->hideColumnsPrefixedWith('tmp_')->export($file);

        // Only the tmp_ column is dropped; _id is untouched by a custom prefix.
        $this->assertEquals(
            collect([
                ['name' => 'Alice', '_id' => '1'],
                ['name' => 'Bob', '_id' => '2'],
            ]),
            (new FastExcel())->import($file)
        );

        unlink($file);
    }

    public function testHiddenColumnsLeavePositionalRowsUntouched()
    {
        $file = __DIR__.'/test_underscore_positional.csv';
        $collection = collect([
            ['Alice', '30'],
            ['Bob', '25'],
        ]);

        (new FastExcel(clone $collection))->hideColumnsPrefixedWith()->export($file);

        // Numeric keys are never hidden, so every value survives the export.
        $this->assertStringContainsString('Alice', file_get_contents($file));
        $this->assertStringContainsString('25', file_get_contents($file));

        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testExportMultiSheetXLSX()
    {
        $file = __DIR__.'/test_multi_sheets.xlsx';
        $sheets = new SheetCollection([clone $this->collection(), clone $this->collection()]);
        (new FastExcel($sheets))->export($file);
        $this->assertEquals($this->collection(), (new FastExcel())->import($file));
        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testImportMultiSheetXLSX()
    {
        $collections = [
            collect([['test' => 'row1 col1'], ['test' => 'row2 col1'], ['test' => 'row3 col1']]),
            $this->collection(),
        ];
        $file = __DIR__.'/test_multi_sheets.xlsx';
        $sheets = new SheetCollection($collections);
        (new FastExcel($sheets))->export($file);

        $sheets = (new FastExcel())->importSheets($file);
        $this->assertInstanceOf(SheetCollection::class, $sheets);

        $this->assertEquals($collections[0], collect($sheets->first()));
        $this->assertEquals($collections[1], collect($sheets->all()[1]));

        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testImportMultiSheetWithSheetNamesXLSX()
    {
        $collections = [
            'Sheet with name A' => collect([['test' => 'row1 col1'], ['test' => 'row2 col1'], ['test' => 'row3 col1']]),
            'Sheet with name B' => $this->collection(),
        ];
        $file = __DIR__.'/test_multi_sheets_with_sheets_names.xlsx';
        $sheets = new SheetCollection($collections);
        (new FastExcel($sheets))->export($file);

        $sheets = (new FastExcel())->withSheetsNames()->importSheets($file);
        $this->assertInstanceOf(SheetCollection::class, $sheets);

        $this->assertEquals($collections['Sheet with name A'], collect($sheets->get('Sheet with name A')));
        $this->assertEquals($collections['Sheet with name B'], collect($sheets->get('Sheet with name B')));

        unlink($file);
    }

    /**
     * A sheet can be selected for import by its name, not only by its 1-based index.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testImportSheetByName()
    {
        $first = collect([['test' => 'row1 col1'], ['test' => 'row2 col1'], ['test' => 'row3 col1']]);
        $second = $this->collection();

        $file = __DIR__.'/test_import_sheet_by_name.xlsx';
        $sheets = new SheetCollection([
            'First sheet'  => $first,
            'Second sheet' => $second,
        ]);
        (new FastExcel($sheets))->export($file);

        // Select the second sheet by its NAME (proves name selection, not index).
        $this->assertEquals($second, (new FastExcel())->sheet('Second sheet')->import($file));

        // Selecting the first sheet by name returns the first sheet's data.
        $this->assertEquals($first, (new FastExcel())->sheet('First sheet')->import($file));

        // Index selection still works: sheet 2 is the second sheet.
        $this->assertEquals($second, (new FastExcel())->sheet(2)->import($file));

        unlink($file);
    }

    /**
     * Issue #366: withSheetContext() makes the importSheets callback receive the
     * current sheet name as its first argument, so the same field names can be
     * handled differently per sheet.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testImportSheetsWithSheetContext()
    {
        $collections = [
            'Users'    => collect([['name' => 'Jane'], ['name' => 'John']]),
            'Projects' => collect([['name' => 'Alpha']]),
        ];
        $file = __DIR__.'/test_sheet_context.xlsx';
        (new FastExcel(new SheetCollection($collections)))->export($file);

        $seenSheets = [];
        $sheets = (new FastExcel())
            ->withSheetsNames()
            ->withSheetContext()
            ->importSheets($file, function ($sheetName, $row) use (&$seenSheets) {
                $seenSheets[] = $sheetName;

                // Tag each row with the sheet it came from.
                return $row + ['_sheet' => $sheetName];
            });

        // The callback received the sheet name for every row.
        $this->assertSame(['Users', 'Users', 'Projects'], $seenSheets);
        $this->assertSame('Users', $sheets->get('Users')[0]['_sheet']);
        $this->assertSame('Jane', $sheets->get('Users')[0]['name']);
        $this->assertSame('Projects', $sheets->get('Projects')[0]['_sheet']);

        unlink($file);
    }

    /**
     * withSheetContext() passes the sheet name to the importLazy callback too,
     * like it does for import and importSheets.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testImportLazyWithSheetContext()
    {
        $collections = [
            'Users'    => collect([['name' => 'Jane'], ['name' => 'John']]),
            'Projects' => collect([['name' => 'Alpha']]),
        ];
        $file = __DIR__.'/test_lazy_sheet_context.xlsx';
        (new FastExcel(new SheetCollection($collections)))->export($file);

        $tagRow = function ($sheetName, $row) {
            return $row + ['_sheet' => $sheetName];
        };

        $lazy = (new FastExcel())->withSheetContext()->sheet('Projects')->importLazy($file, $tagRow)->all();
        $eager = (new FastExcel())->withSheetContext()->sheet('Projects')->import($file, $tagRow)->all();

        $this->assertSame([['name' => 'Alpha', '_sheet' => 'Projects']], $lazy);
        $this->assertSame($eager, $lazy);

        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testExportWithHeaderStyle()
    {
        $original_collection = $this->collection();

        $style = new Style();
        $style->setFontBold();
        $style->setFontSize(15);
        $style->setFontColor(Color::BLUE);
        $style->setShouldWrapText();
        $style->setBackgroundColor(Color::YELLOW);
        $file = __DIR__.'/test-header-style.xlsx';
        (new FastExcel(clone $original_collection))
            ->headerStyle($style)
            ->export($file);
        $this->assertEquals($original_collection, (new FastExcel())->import($file));

        unlink($file);
    }

    /**
     * Issue #367: each header column can be styled individually via
     * setHeaderColumnStyles(), the header-row counterpart of setColumnStyles().
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testExportWithHeaderColumnStyles()
    {
        $original_collection = $this->collection();

        $file = __DIR__.'/test-header-column-styles.xlsx';
        (new FastExcel(clone $original_collection))
            ->setHeaderColumnStyles([
                0 => (new Style())->setBackgroundColor(Color::YELLOW),
                1 => (new Style())->setFontColor(Color::BLUE),
            ])
            ->export($file);

        // The reader does not expose cell styles, so assert the styled export
        // still round-trips the data (same approach as the other style tests).
        $this->assertEquals($original_collection, (new FastExcel())->import($file));

        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testConfigureWriterUsingWithCustomCsvWriter()
    {
        $usedCustomWriter = false;
        $original_collection = $this->collection();
        $file = __DIR__.'/test-custom-writer.csv';

        (new FastExcel(clone $original_collection))
            ->configureWriterUsing(function ($options, $extension) use (&$usedCustomWriter) {
                $this->assertEquals('csv', $extension);
                $this->assertInstanceOf(\OpenSpout\Writer\CSV\Options::class, $options);
                $usedCustomWriter = true;

                return new \OpenSpout\Writer\CSV\Writer($options);
            })
            ->export($file);

        $this->assertTrue($usedCustomWriter);
        $this->assertEquals($original_collection, (new FastExcel())->import($file));
        unlink($file);
    }

    /**
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\InvalidArgumentException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     */
    public function testConfigureWriterUsingFallbackToDefaultWriter()
    {
        $original_collection = $this->collection();
        $file = __DIR__.'/test-writer-fallback.csv';

        (new FastExcel(clone $original_collection))
            ->configureWriterUsing(function ($options, $extension) {
                return null;
            })
            ->export($file);

        $this->assertEquals($original_collection, (new FastExcel())->import($file));
        unlink($file);
    }

    public function testImportXlsxWithCustomDateOption()
    {
        // Default options, dates will end parsed
        $collection = (new FastExcel())->import(__DIR__.'/test-dates.xlsx');

        $this->assertEquals(collect([
            ['col1' => new \DateTimeImmutable('2022-01-02 00:00:00.000000')],
            ['col1' => new \DateTimeImmutable('2022-01-03 00:00:00.000000')],
        ]), $collection);

        $collection = (new FastExcel())
            ->configureOptionsUsing(function ($options) {
                if ($options instanceof Options) {
                    $options->SHOULD_FORMAT_DATES = true;
                }
            })
            ->import(__DIR__.'/test-dates.xlsx');

        $this->assertEquals(collect([
            ['col1' => '1/2/2022'],
            ['col1' => '1/3/2022'],
        ]), $collection);
    }

    /**
     * limitRows() stops the eager import after N data rows (headers excluded).
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithLimitRows()
    {
        $collection = (new FastExcel())->limitRows(2)->import(__DIR__.'/test1.xlsx');

        // Only the first two data rows are returned, still keyed by their headers.
        $this->assertEquals(collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2'],
            ['col1' => 'row2 col1', 'col2' => ''],
        ]), $collection);
    }

    /**
     * limitRows(null) removes the limit and imports every data row.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithoutLimitRows()
    {
        $collection = (new FastExcel())->limitRows(null)->import(__DIR__.'/test1.xlsx');

        $this->assertEquals($this->collection(), $collection);
    }

    /**
     * limitRows() counts data rows, not raw iterator keys, so it composes with startRow().
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithLimitRowsAndStartRow()
    {
        $collection = (new FastExcel())
            ->startRow(2)
            ->withoutHeaders()
            ->limitRows(1)
            ->import(__DIR__.'/test1.xlsx');

        $this->assertCount(1, $collection);
        $this->assertEquals(['row1 col1', 'row1 col2'], $collection->first());
    }

    /**
     * The lazy import path honors limitRows() identically to the eager path.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportLazyWithLimitRows()
    {
        $collection = (new FastExcel())->limitRows(2)->importLazy(__DIR__.'/test1.xlsx')->collect();

        $this->assertEquals(collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2'],
            ['col1' => 'row2 col1', 'col2' => ''],
        ]), $collection);
    }

    /**
     * Formatting applied past the data makes the reader report trailing columns
     * that hold nothing, and they end up as positional headers on every row.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithoutLimitColumnsKeepsFormattedEmptyColumns()
    {
        $collection = (new FastExcel())->import($this->createFileWithFormattedEmptyColumns());

        $this->assertEquals(
            ['col1', 'col2', 'column_3', 'column_4', 'column_5'],
            array_keys($collection->first())
        );
    }

    /**
     * limitColumns() drops those columns, whether given as a reference or a count.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithLimitColumns()
    {
        $file = $this->createFileWithFormattedEmptyColumns();

        $expected = collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2'],
            ['col1' => 'row2 col1', 'col2' => 'row2 col2'],
        ]);

        $this->assertEquals($expected, (new FastExcel())->limitColumns('B')->import($file));
        $this->assertEquals($expected, (new FastExcel())->limitColumns(2)->import($file));
    }

    /**
     * A limit wider than the sheet, and limitColumns(null), leave the row untouched.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithLimitColumnsWiderThanSheet()
    {
        $this->assertEquals($this->collection(), (new FastExcel())->limitColumns('Z')->import(__DIR__.'/test1.xlsx'));
        $this->assertEquals($this->collection(), (new FastExcel())->limitColumns(null)->import(__DIR__.'/test1.xlsx'));
    }

    /**
     * Column references past Z resolve to their real position: 'AA' is the 27th.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithMultiLetterLimitColumns()
    {
        $collection = (new FastExcel())->limitColumns('AA')->import(
            $this->createFileWithFormattedEmptyColumns(40)
        );

        $this->assertCount(27, $collection->first());
        $this->assertEquals('column_27', array_key_last($collection->first()));
    }

    /**
     * The lazy import path honors limitColumns() identically to the eager path.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportLazyWithLimitColumns()
    {
        $collection = (new FastExcel())
            ->limitColumns('B')
            ->importLazy($this->createFileWithFormattedEmptyColumns())
            ->collect();

        $this->assertEquals(collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2'],
            ['col1' => 'row2 col1', 'col2' => 'row2 col2'],
        ]), $collection);
    }

    /**
     * Anything that is neither a positive count nor a column reference is rejected.
     */
    public function testLimitColumnsRejectsInvalidReferences()
    {
        foreach ([0, -1, '', 'A1', '-'] as $column) {
            try {
                (new FastExcel())->limitColumns($column);
                $this->fail("Expected [$column] to be rejected.");
            } catch (\InvalidArgumentException $e) {
                $this->assertStringContainsString("[$column]", $e->getMessage());
            }
        }
    }

    /**
     * onlyColumns() keeps an allowlist and can skip a middle band of empties.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithOnlyColumnsSkipsMiddleEmpties()
    {
        $collection = (new FastExcel())
            ->onlyColumns(['A', 'B', 'H'])
            ->import($this->createFileWithMiddleEmptyColumnsAndTrailingData());

        $this->assertEquals(collect([
            ['col1' => 'row1 col1', 'col2' => 'row1 col2', 'extra' => 'h1'],
            ['col1' => 'row2 col1', 'col2' => 'row2 col2', 'extra' => 'h2'],
        ]), $collection);
    }

    /**
     * onlyColumns() preserves allowlist order and accepts 1-based indexes.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportWithOnlyColumnsPreservesOrder()
    {
        $collection = (new FastExcel())
            ->onlyColumns([8, 1])
            ->import($this->createFileWithMiddleEmptyColumnsAndTrailingData());

        $this->assertEquals(collect([
            ['extra' => 'h1', 'col1' => 'row1 col1'],
            ['extra' => 'h2', 'col1' => 'row2 col1'],
        ]), $collection);
    }

    /**
     * The lazy import path honors onlyColumns() identically to the eager path.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testImportLazyWithOnlyColumns()
    {
        $collection = (new FastExcel())
            ->onlyColumns(['A', 'H'])
            ->importLazy($this->createFileWithMiddleEmptyColumnsAndTrailingData())
            ->collect();

        $this->assertEquals(collect([
            ['col1' => 'row1 col1', 'extra' => 'h1'],
            ['col1' => 'row2 col1', 'extra' => 'h2'],
        ]), $collection);
    }

    public function testOnlyColumnsRejectsEmptyAllowlist()
    {
        $this->expectException(\InvalidArgumentException::class);

        (new FastExcel())->onlyColumns([]);
    }

    public function testOnlyColumnsRejectsDuplicates()
    {
        $this->expectException(\InvalidArgumentException::class);
        $this->expectExceptionMessage('duplicate');

        (new FastExcel())->onlyColumns(['A', 'A']);
    }

    public function testOnlyColumnsRejectsNonIntOrStringMembers()
    {
        $this->expectException(\InvalidArgumentException::class);
        $this->expectExceptionMessage('onlyColumns() accepts column letters or 1-based indexes.');

        (new FastExcel())->onlyColumns([1.7]);
    }

    public function testOnlyColumnsRejectsNullMembers()
    {
        $this->expectException(\InvalidArgumentException::class);
        $this->expectExceptionMessage('onlyColumns() accepts column letters or 1-based indexes.');

        (new FastExcel())->onlyColumns([null]);
    }

    /**
     * Empty headers keep the sheet column number after an allowlist remap.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testOnlyColumnsEmptyHeaderUsesSheetColumnNumber()
    {
        $file = $this->tempXlsx('empty-header-b');
        $writer = new \OpenSpout\Writer\XLSX\Writer();
        $writer->openToFile($file);
        $writer->addRow(\OpenSpout\Common\Entity\Row::fromValues(['name', '', 'x']));
        $writer->addRow(\OpenSpout\Common\Entity\Row::fromValues(['alice', 'ignored', '1']));
        $writer->close();

        $row = (new FastExcel())->onlyColumns(['B'])->import($file)->first();

        $this->assertSame(['column_2'], array_keys($row));
        $this->assertSame('ignored', $row['column_2']);
    }

    /**
     * onlyColumns() and limitColumns() cannot both be active — setting one clears the other.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testOnlyColumnsAndLimitColumnsLastCallWins()
    {
        $file = $this->createFileWithMiddleEmptyColumnsAndTrailingData();

        $withOnly = (new FastExcel())
            ->limitColumns('B')
            ->onlyColumns(['A', 'H'])
            ->import($file);

        $this->assertEquals(['col1', 'extra'], array_keys($withOnly->first()));

        $withLimit = (new FastExcel())
            ->onlyColumns(['A', 'H'])
            ->limitColumns('B')
            ->import($file);

        $this->assertEquals(['col1', 'col2'], array_keys($withLimit->first()));
    }

    /**
     * Clearing with null only unsets that setter — it must not wipe the other mode.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testClearingOneColumnFilterLeavesTheOther()
    {
        $file = $this->createFileWithMiddleEmptyColumnsAndTrailingData();

        $keptAllowlist = (new FastExcel())
            ->onlyColumns(['A', 'H'])
            ->limitColumns(null)
            ->import($file);

        $this->assertEquals(['col1', 'extra'], array_keys($keptAllowlist->first()));

        $keptLimit = (new FastExcel())
            ->limitColumns('B')
            ->onlyColumns(null)
            ->import($file);

        $this->assertEquals(['col1', 'col2'], array_keys($keptLimit->first()));
    }

    /**
     * onlyColumns() reindexes the allowlist so sparse input keys do not leak into rows.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Common\Exception\UnsupportedTypeException
     * @throws \OpenSpout\Reader\Exception\ReaderNotOpenedException
     */
    public function testOnlyColumnsReindexesSparseAllowlistKeys()
    {
        $row = (new FastExcel())
            ->withoutHeaders()
            ->onlyColumns([2 => 'A', 9 => 'H'])
            ->import($this->createFileWithMiddleEmptyColumnsAndTrailingData())
            ->first();

        $this->assertSame([0, 1], array_keys($row));
        $this->assertEquals(['col1', 'extra'], $row);
    }

    /**
     * Write a sheet whose two data columns are followed by empty cells that exist
     * only because a background fill was applied to them. Spreadsheet software
     * records formatting this way, and unstyled empty cells are not written at all.
     *
     * @param int $empty_columns
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     *
     * @return string
     */
    private function createFileWithFormattedEmptyColumns($empty_columns = 3)
    {
        $file = $this->tempXlsx('formatted-empty');
        $styles = array_fill(2, $empty_columns, (new Style())->setBackgroundColor(Color::YELLOW));

        $writer = new \OpenSpout\Writer\XLSX\Writer();
        $writer->openToFile($file);
        foreach ([['col1', 'col2'], ['row1 col1', 'row1 col2'], ['row2 col1', 'row2 col2']] as $values) {
            $writer->addRow(\OpenSpout\Common\Entity\Row::fromValuesWithStyles(
                array_merge($values, array_fill(2, $empty_columns, '')),
                null,
                $styles
            ));
        }
        $writer->close();

        return $file;
    }

    /**
     * A–B have data, C–G are yellow-filled empties, H has trailing data — the
     * layout onlyColumns() is meant to handle by skipping the middle gap.
     *
     * @throws \OpenSpout\Common\Exception\IOException
     * @throws \OpenSpout\Writer\Exception\WriterNotOpenedException
     *
     * @return string
     */
    private function createFileWithMiddleEmptyColumnsAndTrailingData()
    {
        $file = $this->tempXlsx('middle-empty');
        $emptyColumns = 5;
        $styles = array_fill(2, $emptyColumns, (new Style())->setBackgroundColor(Color::YELLOW));

        $writer = new \OpenSpout\Writer\XLSX\Writer();
        $writer->openToFile($file);
        $rows = [
            ['col1', 'col2', '', '', '', '', '', 'extra'],
            ['row1 col1', 'row1 col2', '', '', '', '', '', 'h1'],
            ['row2 col1', 'row2 col2', '', '', '', '', '', 'h2'],
        ];
        foreach ($rows as $values) {
            $writer->addRow(\OpenSpout\Common\Entity\Row::fromValuesWithStyles($values, null, $styles));
        }
        $writer->close();

        return $file;
    }
}
