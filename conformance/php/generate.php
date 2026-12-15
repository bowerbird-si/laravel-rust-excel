<?php

declare(strict_types=1);

date_default_timezone_set('UTC');

require __DIR__ . '/vendor/autoload.php';
require dirname(__DIR__) . '/php-common/deterministic_zip.php';

use Composer\InstalledVersions;
use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Style\Color;
use OpenSpout\Common\Entity\Style\Style;
use OpenSpout\Reader\XLSX\Reader as XlsxReader;
use Rap2hpoutre\FastExcel\FastExcel;
use Rap2hpoutre\FastExcel\SheetCollection;
use Symfony\Component\HttpFoundation\File\UploadedFile;

$root = dirname(__DIR__, 2);
$fixturesDir = $root . '/conformance/fixtures';
$xlsxOutDir = $fixturesDir . '/xlsx';
if (!is_dir($xlsxOutDir)) {
    mkdir($xlsxOutDir, 0777, true);
}

$tmpDir = sys_get_temp_dir() . '/fastexcel-conformance-' . getmypid();
if (!is_dir($tmpDir)) {
    mkdir($tmpDir, 0700, true);
}

/**
 * Normalize PHP values (including DateTimeInterface) into deterministic JSON-safe values.
 */
function normalize_value(mixed $v): mixed
{
    if ($v instanceof DateTimeInterface) {
        return ['__type' => 'datetime', 'value' => $v->format('Y-m-d\TH:i:s')];
    }
    if (is_array($v)) {
        $out = [];
        foreach ($v as $k => $item) {
            $out[$k] = normalize_value($item);
        }
        return $out;
    }
    return $v;
}

/**
 * Read back an XLSX file using OpenSpout v4 (bundled with fast-excel) for exact cell types/values.
 *
 * @return list<array<string, mixed>>
 */
function fe_read_xlsx_cells(string $path): array
{
    $reader = new XlsxReader();
    $reader->open($path);
    $sheets = [];
    foreach ($reader->getSheetIterator() as $sheet) {
        $rows = [];
        foreach ($sheet->getRowIterator() as $rowNum => $row) {
            $cells = [];
            foreach ($row->getCells() as $cell) {
                if ($cell instanceof Cell\EmptyCell) {
                    $cells[] = ['type' => 'empty', 'value' => null];
                } elseif ($cell instanceof Cell\BooleanCell) {
                    $cells[] = ['type' => 'bool', 'value' => $cell->getValue()];
                } elseif ($cell instanceof Cell\NumericCell) {
                    $v = $cell->getValue();
                    $cells[] = ['type' => is_int($v) ? 'int' : 'float', 'value' => $v];
                } elseif ($cell instanceof Cell\DateTimeCell) {
                    $cells[] = ['type' => 'datetime', 'value' => $cell->getValue()->format('Y-m-d\TH:i:s')];
                } elseif ($cell instanceof Cell\FormulaCell) {
                    $cells[] = [
                        'type' => 'formula',
                        'formula' => $cell->getValue(),
                        'computed' => normalize_value($cell->getComputedValue()),
                    ];
                } elseif ($cell instanceof Cell\ErrorCell) {
                    $cells[] = ['type' => 'error', 'value' => $cell->getRawValue()];
                } else {
                    $cells[] = ['type' => 'string', 'value' => (string) $cell->getValue()];
                }
            }
            $rows[] = ['row_num' => $rowNum, 'cells' => $cells];
        }
        $sheets[] = [
            'index' => $sheet->getIndex(),
            'name' => $sheet->getName(),
            'rows' => $rows,
        ];
    }
    $reader->close();
    return $sheets;
}

$exportCases = [];
$importCases = [];

try {
    // =======================================================================
    // EXPORT CASES
    // =======================================================================

    // 1. Basic XLSX export
    $inputBasic = [
        ['id' => 1, 'name' => 'Jane', 'score' => 98.5],
        ['id' => 2, 'name' => 'John', 'score' => 87.0],
    ];
    $p = $tmpDir . '/fe-export-basic.xlsx';
    (new FastExcel(collect($inputBasic)))->export($p);
    $canon = $xlsxOutDir . '/fe-export-basic.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-basic-xlsx',
        'input' => $inputBasic,
        'file' => 'xlsx/fe-export-basic.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 2. Basic CSV export (default BOM=true, delimiter=',', enclosure='"')
    $p = $tmpDir . '/fe-export-basic.csv';
    (new FastExcel(collect($inputBasic)))->export($p);
    $exportCases[] = [
        'id' => 'fe-export-basic-csv',
        'input' => $inputBasic,
        'csv_base64' => base64_encode(file_get_contents($p)),
    ];

    // 3. Configure CSV export (';', '#', 'UTF-8', bom=false)
    $p = $tmpDir . '/fe-export-configure-csv.csv';
    (new FastExcel(collect([
        ['name' => 'A;B', 'note' => 'Hi #there#'],
    ])))->configureCsv(';', '#', 'UTF-8', false)->export($p);
    $exportCases[] = [
        'id' => 'fe-export-configure-csv',
        'csv_base64' => base64_encode(file_get_contents($p)),
    ];

    // 4. Callback + skip null/false rows
    $callbackInput = [
        ['id' => 1, 'name' => 'alice', 'active' => true],
        ['id' => 2, 'name' => 'bob', 'active' => false],
        ['id' => 3, 'name' => 'carol', 'active' => true],
    ];
    $p = $tmpDir . '/fe-export-callback-skip.xlsx';
    (new FastExcel(collect($callbackInput)))->export($p, function (array $row) {
        if (!$row['active']) {
            return null;
        }
        return [
            'ID' => $row['id'],
            'UPPER' => strtoupper($row['name']),
        ];
    });
    $canon = $xlsxOutDir . '/fe-export-callback-skip.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-callback-and-skip',
        'file' => 'xlsx/fe-export-callback-skip.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 5. Generator streaming export + limitRows
    $gen = static function (): Generator {
        yield ['k' => 'a', 'v' => 10];
        yield ['k' => 'b', 'v' => 20];
        yield ['k' => 'c', 'v' => 30];
    };
    $p = $tmpDir . '/fe-export-generator-limit.xlsx';
    (new FastExcel($gen()))->limitRows(2)->export($p);
    $canon = $xlsxOutDir . '/fe-export-generator-limit.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-generator-and-limit',
        'file' => 'xlsx/fe-export-generator-limit.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 6. Without headers
    $p = $tmpDir . '/fe-export-without-headers.xlsx';
    (new FastExcel(collect($inputBasic)))->withoutHeaders()->export($p);
    $canon = $xlsxOutDir . '/fe-export-without-headers.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-without-headers',
        'file' => 'xlsx/fe-export-without-headers.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 7. Multi-sheet named SheetCollection + empty sheet placeholder + multi-sheet CSV rejection
    $sheetsInput = new SheetCollection([
        'Users' => collect([['id' => 1, 'name' => 'Jane']]),
        'Empty' => collect([]),
        'Orders' => collect([['order_id' => 101, 'total' => 50]]),
    ]);
    $p = $tmpDir . '/fe-export-multi-sheet.xlsx';
    (new FastExcel($sheetsInput))->export($p);
    $canon = $xlsxOutDir . '/fe-export-multi-sheet.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $multiSheetCsvRejected = false;
    try {
        (new FastExcel($sheetsInput))->export($tmpDir . '/multi.csv');
    } catch (InvalidArgumentException) {
        $multiSheetCsvRejected = true;
    }
    $exportCases[] = [
        'id' => 'fe-export-multi-sheet',
        'file' => 'xlsx/fe-export-multi-sheet.xlsx',
        'multi_sheet_csv_rejected' => $multiSheetCsvRejected,
        'sheets' => fe_read_xlsx_cells($canon),
        'metadata' => inspect_xlsx_metadata($canon),
    ];

    // 8. Transpose export
    $transposeInput = [
        ['col1' => 'a1', 'col2' => 'b1'],
        ['col1' => 'a2', 'col2' => 'b2'],
    ];
    $p = $tmpDir . '/fe-export-transpose.xlsx';
    (new FastExcel(collect($transposeInput)))->transpose()->export($p);
    $canon = $xlsxOutDir . '/fe-export-transpose.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-transpose',
        'input' => $transposeInput,
        'file' => 'xlsx/fe-export-transpose.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 9. Hide columns prefixed with
    $hideInput = [
        ['Name' => 'Jane', '_role' => 'admin', 'City' => 'Ghent', 'tmp_flag' => 1],
        ['Name' => 'John', '_role' => 'user', 'City' => 'Antwerp', 'tmp_flag' => 0],
    ];
    $pDefault = $tmpDir . '/fe-export-hide-default.xlsx';
    (new FastExcel(collect($hideInput)))->hideColumnsPrefixedWith()->export($pDefault);
    $canonDefault = $xlsxOutDir . '/fe-export-hide-default.xlsx';
    canonicalize_xlsx_to_store_zip($pDefault, $canonDefault);

    $pCustom = $tmpDir . '/fe-export-hide-custom.xlsx';
    (new FastExcel(collect($hideInput)))->hideColumnsPrefixedWith('tmp_')->export($pCustom);
    $canonCustom = $xlsxOutDir . '/fe-export-hide-custom.xlsx';
    canonicalize_xlsx_to_store_zip($pCustom, $canonCustom);

    $exportCases[] = [
        'id' => 'fe-export-hide-columns',
        'default_prefix_sheets' => fe_read_xlsx_cells($canonDefault),
        'custom_prefix_sheets' => fe_read_xlsx_cells($canonCustom),
    ];

    // 10. stringValues() and setColumnFormat() precedence
    $fmtInput = [
        ['id' => '0042', 'code' => 12345, 'price' => '19.95', 'tag' => 'abc'],
    ];
    $p = $tmpDir . '/fe-export-string-and-column-format.xlsx';
    (new FastExcel(collect($fmtInput)))
        ->stringValues()
        ->setColumnFormat(['id' => 'number', 'price' => 'number', 'code' => 'string'])
        ->export($p);
    $canon = $xlsxOutDir . '/fe-export-string-and-column-format.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-string-values-and-column-format',
        'input' => $fmtInput,
        'file' => 'xlsx/fe-export-string-and-column-format.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
    ];

    // 11. escapeFormulas(false) vs escapeFormulas(true)
    $formulaInput = [
        ['label' => 'safe', 'expr' => '=SUM(A1:A2)'],
    ];
    $pRaw = $tmpDir . '/fe-export-formulas-raw.xlsx';
    (new FastExcel(collect($formulaInput)))->escapeFormulas(false)->export($pRaw);
    $canonRaw = $xlsxOutDir . '/fe-export-formulas-raw.xlsx';
    canonicalize_xlsx_to_store_zip($pRaw, $canonRaw);

    $pEsc = $tmpDir . '/fe-export-formulas-escaped.xlsx';
    (new FastExcel(collect($formulaInput)))->escapeFormulas(true)->export($pEsc);
    $canonEsc = $xlsxOutDir . '/fe-export-formulas-escaped.xlsx';
    canonicalize_xlsx_to_store_zip($pEsc, $canonEsc);

    $exportCases[] = [
        'id' => 'fe-export-escape-formulas',
        'raw_file' => 'xlsx/fe-export-formulas-raw.xlsx',
        'escaped_file' => 'xlsx/fe-export-formulas-escaped.xlsx',
        'raw_sheets' => fe_read_xlsx_cells($canonRaw),
        'escaped_sheets' => fe_read_xlsx_cells($canonEsc),
    ];

    // 12. Styles, per-column styles, raw Cell instances, rightToLeft, configureOptionsUsing
    $p = $tmpDir . '/fe-export-styles-rtl-options.xlsx';
    $hdrStyle = (new Style())->setFontBold();
    $rowStyle = (new Style())->setFontSize(13)->setBackgroundColor('EDEDED');
    $hdrColStyles = [0 => (new Style())->setBackgroundColor(Color::YELLOW)];
    $colStyles = [1 => (new Style())->setFontColor(Color::BLUE)];
    (new FastExcel(collect([
        ['name' => 'Jane', 'note' => Cell::fromValue('paid', (new Style())->setFontBold())],
        ['name' => 'John', 'note' => 'pending'],
    ])))
        ->headerStyle($hdrStyle)
        ->rowsStyle($rowStyle)
        ->setHeaderColumnStyles($hdrColStyles)
        ->setColumnStyles($colStyles)
        ->rightToLeft(true)
        ->configureOptionsUsing(static function ($options): void {
            if (method_exists($options, 'setColumnWidth')) {
                $options->setColumnWidth(32.0, 1);
            }
        })
        ->export($p);
    $canon = $xlsxOutDir . '/fe-export-styles-rtl-options.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-styles-rtl-options',
        'file' => 'xlsx/fe-export-styles-rtl-options.xlsx',
        'sheets' => fe_read_xlsx_cells($canon),
        'metadata' => inspect_xlsx_metadata($canon),
    ];

    // 13. autoSizeColumns() heuristic widths
    $p = $tmpDir . '/fe-export-autosize.xlsx';
    $boldHeader = (new Style())->setFontBold()->setFontSize(14);
    $wrapCol = [2 => (new Style())->setShouldWrapText(true)];
    (new FastExcel(collect([
        ['Short' => 'Hi', 'LongText' => "Short line\nThis is a much longer second line for width", 'Wrapped' => str_repeat('W', 50), 'Empty' => ''],
        ['Short' => 'OK', 'LongText' => 'Tiny', 'Wrapped' => str_repeat('X', 50), 'Empty' => ''],
    ])))
        ->headerStyle($boldHeader)
        ->setColumnStyles($wrapCol)
        ->autoSizeColumns(true, 30.0, 10.0)
        ->export($p);
    $canon = $xlsxOutDir . '/fe-export-autosize.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $exportCases[] = [
        'id' => 'fe-export-auto-size-columns',
        'file' => 'xlsx/fe-export-autosize.xlsx',
        'metadata' => inspect_xlsx_metadata($canon),
    ];

    // =======================================================================
    // IMPORT CASES
    // =======================================================================

    // 14. Basic XLSX import
    $basicImportPath = $xlsxOutDir . '/fe-export-basic.xlsx';
    $importCases[] = [
        'id' => 'fe-import-basic-xlsx',
        'file' => 'xlsx/fe-export-basic.xlsx',
        'rows' => normalize_value((new FastExcel())->import($basicImportPath)->all()),
    ];

    // 15. Without headers import
    $importCases[] = [
        'id' => 'fe-import-without-headers',
        'file' => 'xlsx/fe-export-basic.xlsx',
        'rows' => normalize_value((new FastExcel())->withoutHeaders()->import($basicImportPath)->all()),
    ];

    // 16. Header deduplication, empty header naming, DateTime header, short/long row padding & truncation
    $p = $tmpDir . '/fe-import-headers-edge.xlsx';
    $hdrDate = new DateTimeImmutable('2026-05-01 08:15:00');
    $hdrDateStyle = (new Style())->setFormat('yyyy-mm-dd hh:mm:ss');
    $w = new \OpenSpout\Writer\XLSX\Writer();
    $w->openToFile($p);
    $w->addRow(new \OpenSpout\Common\Entity\Row([
        Cell::fromValue('Name'),
        Cell::fromValue(''),
        Cell::fromValue('Name'),
        Cell::fromValue($hdrDate, $hdrDateStyle),
        Cell::fromValue('Name'),
    ]));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues(['A', 'B', 'C'])); // short row -> padded with null
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues(['1', '2', '3', '4', '5', '6', '7'])); // long row -> truncated
    $w->close();
    $canon = $xlsxOutDir . '/fe-import-headers-edge.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $importCases[] = [
        'id' => 'fe-import-headers-normalization',
        'file' => 'xlsx/fe-import-headers-edge.xlsx',
        'rows' => normalize_value((new FastExcel())->import($canon)->all()),
    ];

    // 17. startRow + headerRow + limitRows (chunked import)
    $p = $tmpDir . '/fe-import-chunked.xlsx';
    $w = new \OpenSpout\Writer\XLSX\Writer();
    $w->openToFile($p);
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues(['Title Banner']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues(['ID', 'Label']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([1, 'r1']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([2, 'r2']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([3, 'r3']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([4, 'r4']));
    $w->close();
    $canon = $xlsxOutDir . '/fe-import-chunked.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $importCases[] = [
        'id' => 'fe-import-start-header-limit-rows',
        'file' => 'xlsx/fe-import-chunked.xlsx',
        'start_row_2' => normalize_value((new FastExcel())->startRow(2)->import($canon)->all()),
        'header_2_start_4_limit_2' => normalize_value((new FastExcel())->headerRow(2)->startRow(4)->limitRows(2)->import($canon)->all()),
        'lazy_header_2_start_4_limit_2' => normalize_value((new FastExcel())->headerRow(2)->startRow(4)->limitRows(2)->importLazy($canon)->all()),
    ];

    // 18. limitColumns & onlyColumns (including empty header original column index)
    $p = $tmpDir . '/fe-import-columns.xlsx';
    $w = new \OpenSpout\Writer\XLSX\Writer();
    $w->openToFile($p);
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues(['A_col', '', 'C_col', 'D_col', 'E_col']));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([10, 20, 30, 40, 50]));
    $w->addRow(\OpenSpout\Common\Entity\Row::fromValues([11, 21, 31, 41, 51]));
    $w->close();
    $canon = $xlsxOutDir . '/fe-import-columns.xlsx';
    canonicalize_xlsx_to_store_zip($p, $canon);
    $onlyColsErrors = [];
    foreach ([
        'empty' => [],
        'duplicate_letter_and_num' => ['B', 2],
        'zero' => [0],
        'invalid_ref' => ['A1'],
    ] as $label => $arg) {
        $threw = false;
        try {
            (new FastExcel())->onlyColumns($arg);
        } catch (InvalidArgumentException) {
            $threw = true;
        }
        $onlyColsErrors[$label] = $threw;
    }
    $importCases[] = [
        'id' => 'fe-import-limit-and-only-columns',
        'file' => 'xlsx/fe-import-columns.xlsx',
        'limit_columns_c' => normalize_value((new FastExcel())->limitColumns('C')->import($canon)->all()),
        'limit_columns_2' => normalize_value((new FastExcel())->limitColumns(2)->import($canon)->all()),
        'only_columns_d_b_a' => normalize_value((new FastExcel())->onlyColumns(['D', 2, 'A'])->import($canon)->all()),
        'only_columns_overrides_limit' => normalize_value((new FastExcel())->limitColumns(2)->onlyColumns(['E', 'A'])->import($canon)->all()),
        'limit_overrides_only' => normalize_value((new FastExcel())->onlyColumns(['E'])->limitColumns(2)->import($canon)->all()),
        'only_columns_validation_errors' => $onlyColsErrors,
    ];

    // 19. Callback + skip null/false + importLazy + lazy transpose error
    $cbRows = (new FastExcel())->import($basicImportPath, static function (array $row) {
        if ($row['id'] === 1) {
            return null;
        }
        return ['upper_name' => strtoupper($row['name'])];
    })->all();
    $lazyCbRows = (new FastExcel())->importLazy($basicImportPath, static function (array $row) {
        if ($row['id'] === 1) {
            return false;
        }
        return ['upper_name' => strtoupper($row['name'])];
    })->all();
    $lazyTransposeRejected = false;
    try {
        (new FastExcel())->transpose()->importLazy($basicImportPath)->all();
    } catch (Throwable) {
        $lazyTransposeRejected = true;
    }
    $importCases[] = [
        'id' => 'fe-import-callback-and-lazy',
        'file' => 'xlsx/fe-export-basic.xlsx',
        'callback_rows' => normalize_value($cbRows),
        'lazy_callback_rows' => normalize_value($lazyCbRows),
        'lazy_transpose_rejected' => $lazyTransposeRejected,
    ];

    // 20. Sheet selection (by 1-based index and by name) + importSheets + withSheetsNames + withSheetContext
    $multiPath = $xlsxOutDir . '/fe-export-multi-sheet.xlsx';
    $importCases[] = [
        'id' => 'fe-import-sheets-and-context',
        'file' => 'xlsx/fe-export-multi-sheet.xlsx',
        'sheet_by_index_3' => normalize_value((new FastExcel())->sheet(3)->import($multiPath)->all()),
        'sheet_by_name_orders' => normalize_value((new FastExcel())->sheet('Orders')->import($multiPath)->all()),
        'import_sheets_positional' => normalize_value((new FastExcel())->importSheets($multiPath)->all()),
        'import_sheets_named' => normalize_value((new FastExcel())->withSheetsNames()->importSheets($multiPath)->all()),
        'import_sheets_with_context' => normalize_value(
            (new FastExcel())
                ->withSheetsNames()
                ->withSheetContext()
                ->importSheets($multiPath, static function (string $sheetName, array $row) {
                    return $row + ['_sheet' => $sheetName];
                })
                ->all()
        ),
    ];

    // 21. Transpose import
    $importCases[] = [
        'id' => 'fe-import-transpose',
        'file' => 'xlsx/fe-export-basic.xlsx',
        'rows' => normalize_value((new FastExcel())->transpose()->import($basicImportPath)->all()),
    ];

    // 22. CSV import with custom delimiter, enclosure, GBK encoding + extensionless sniffing
    $gbkCsv = mb_convert_encoding("Name;City\n#测试#;#北京#\n", 'GBK', 'UTF-8');
    $gbkPath = $tmpDir . '/gbk.csv';
    file_put_contents($gbkPath, $gbkCsv);
    $gbkRows = (new FastExcel())->configureCsv(';', '#', 'GBK')->import($gbkPath)->all();

    // Extensionless temp file sniffing (XLSX and CSV)
    $noExtXlsx = $tmpDir . '/uploaded_xlsx_noext';
    copy($basicImportPath, $noExtXlsx);
    $uploadedXlsx = new UploadedFile($noExtXlsx, 'report', 'application/octet-stream', null, true);
    $sniffXlsxRows = (new FastExcel())->import($uploadedXlsx)->all();

    $noExtCsv = $tmpDir . '/uploaded_csv_noext';
    file_put_contents($noExtCsv, "a,b\n1,2\n");
    $uploadedCsv = new UploadedFile($noExtCsv, 'data', 'text/plain', null, true);
    $sniffCsvRows = (new FastExcel())->import($uploadedCsv)->all();

    $importCases[] = [
        'id' => 'fe-import-csv-and-sniffing',
        'gbk_csv_base64' => base64_encode($gbkCsv),
        'gbk_rows' => normalize_value($gbkRows),
        'sniff_xlsx_file' => 'xlsx/fe-export-basic.xlsx',
        'sniff_xlsx_rows' => normalize_value($sniffXlsxRows),
        'sniff_csv_raw' => "a,b\n1,2\n",
        'sniff_csv_rows' => normalize_value($sniffCsvRows),
    ];

    write_json_fixture($fixturesDir . '/fastexcel-export.json', [
        'schema' => 1,
        'cases' => $exportCases,
    ]);
    write_json_fixture($fixturesDir . '/fastexcel-import.json', [
        'schema' => 1,
        'cases' => $importCases,
    ]);

    // -----------------------------------------------------------------------
    // Provenance manifest covering all generated fixture files
    // -----------------------------------------------------------------------
    $osXlsx = json_decode(file_get_contents($fixturesDir . '/openspout-xlsx.json'), true, 512, JSON_THROW_ON_ERROR);
    $osCsv = json_decode(file_get_contents($fixturesDir . '/openspout-csv.json'), true, 512, JSON_THROW_ON_ERROR);
    $osLock = json_decode(file_get_contents(dirname(__DIR__) . '/php-openspout/composer.lock'), true, 512, JSON_THROW_ON_ERROR);
    $osV5Version = '5.16.0';
    foreach ($osLock['packages'] ?? [] as $pkg) {
        if (($pkg['name'] ?? '') === 'openspout/openspout') {
            $osV5Version = (string) $pkg['version'];
        }
    }

    $filesCounts = [
        'fastexcel-export.json' => count($exportCases),
        'fastexcel-import.json' => count($importCases),
        'openspout-csv.json' => count($osCsv['cases']),
        'openspout-xlsx.json' => count($osXlsx['cases']),
    ];

    $packages = [
        'illuminate/support' => InstalledVersions::getPrettyVersion('illuminate/support'),
        'openspout/openspout' => $osV5Version,
        'openspout/openspout (fast-excel dep)' => InstalledVersions::getPrettyVersion('openspout/openspout'),
        'rap2hpoutre/fast-excel' => InstalledVersions::getPrettyVersion('rap2hpoutre/fast-excel'),
        'symfony/http-foundation' => InstalledVersions::getPrettyVersion('symfony/http-foundation'),
    ];
    ksort($packages);

    write_json_fixture($fixturesDir . '/manifest.json', [
        'format_version' => 1,
        'generator' => 'conformance/generate.sh',
        'php' => PHP_VERSION,
        'extensions' => [
            'mbstring' => phpversion('mbstring'),
            'xmlreader' => phpversion('xmlreader'),
            'xmlwriter' => phpversion('xmlwriter'),
            'zip' => phpversion('zip'),
        ],
        'packages' => $packages,
        'files' => $filesCounts,
        'total_cases' => array_sum($filesCounts),
    ]);
} finally {
    if (is_dir($tmpDir)) {
        foreach (glob($tmpDir . '/*') ?: [] as $f) {
            @unlink($f);
        }
        @rmdir($tmpDir);
    }
}
