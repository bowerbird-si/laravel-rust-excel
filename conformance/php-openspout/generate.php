<?php

declare(strict_types=1);

date_default_timezone_set('UTC');

require __DIR__ . '/vendor/autoload.php';
require dirname(__DIR__) . '/php-common/deterministic_zip.php';

use OpenSpout\Common\Entity\Cell;
use OpenSpout\Common\Entity\Cell\BooleanCell;
use OpenSpout\Common\Entity\Cell\DateIntervalCell;
use OpenSpout\Common\Entity\Cell\DateTimeCell;
use OpenSpout\Common\Entity\Cell\EmptyCell;
use OpenSpout\Common\Entity\Cell\ErrorCell;
use OpenSpout\Common\Entity\Cell\FormulaCell;
use OpenSpout\Common\Entity\Cell\NumericCell;
use OpenSpout\Common\Entity\Cell\StringCell;
use OpenSpout\Common\Entity\Row;
use OpenSpout\Common\Entity\Style\Border;
use OpenSpout\Common\Entity\Style\BorderName;
use OpenSpout\Common\Entity\Style\BorderPart;
use OpenSpout\Common\Entity\Style\BorderStyle;
use OpenSpout\Common\Entity\Style\BorderWidth;
use OpenSpout\Common\Entity\Style\CellAlignment;
use OpenSpout\Common\Entity\Style\CellVerticalAlignment;
use OpenSpout\Common\Entity\Style\Color;
use OpenSpout\Common\Entity\Style\Style;
use OpenSpout\Reader\CSV\Options as CsvReaderOptions;
use OpenSpout\Reader\CSV\Reader as CsvReader;
use OpenSpout\Reader\XLSX\Options as XlsxReaderOptions;
use OpenSpout\Reader\XLSX\Reader as XlsxReader;
use OpenSpout\Writer\AutoFilter;
use OpenSpout\Writer\CSV\Options as CsvWriterOptions;
use OpenSpout\Writer\CSV\Writer as CsvWriter;
use OpenSpout\Writer\Exception\InvalidSheetNameException;
use OpenSpout\Writer\XLSX\Entity\SheetView;
use OpenSpout\Writer\XLSX\Options as XlsxWriterOptions;
use OpenSpout\Writer\XLSX\Properties;
use OpenSpout\Writer\XLSX\Writer as XlsxWriter;

$root = dirname(__DIR__, 2);
$fixturesDir = $root . '/conformance/fixtures';
$xlsxOutDir = $fixturesDir . '/xlsx';
if (!is_dir($xlsxOutDir)) {
    mkdir($xlsxOutDir, 0777, true);
}

$tmpDir = sys_get_temp_dir() . '/openspout-conformance-' . getmypid();
if (!is_dir($tmpDir)) {
    mkdir($tmpDir, 0700, true);
}

/**
 * Serialize an OpenSpout Cell to a language-neutral JSON representation.
 *
 * @return array<string, mixed>
 */
function serialize_cell(Cell $cell): array
{
    if ($cell instanceof EmptyCell) {
        return ['type' => 'empty', 'value' => null];
    }
    if ($cell instanceof BooleanCell) {
        return ['type' => 'bool', 'value' => $cell->getValue()];
    }
    if ($cell instanceof NumericCell) {
        $v = $cell->getValue();
        return ['type' => is_int($v) ? 'int' : 'float', 'value' => $v];
    }
    if ($cell instanceof DateTimeCell) {
        return ['type' => 'datetime', 'value' => $cell->getValue()->format('Y-m-d\TH:i:s')];
    }
    if ($cell instanceof DateIntervalCell) {
        $di = $cell->getValue();
        $iso = sprintf('P%dY%dM%dDT%dH%dM%dS', $di->y, $di->m, $di->d, $di->h, $di->i, $di->s);
        return ['type' => 'dateinterval', 'value' => $iso];
    }
    if ($cell instanceof FormulaCell) {
        $computed = $cell->getComputedValue();
        $computedSerialized = null;
        if ($computed instanceof DateTimeInterface) {
            $computedSerialized = $computed->format('Y-m-d\TH:i:s');
        } elseif ($computed instanceof DateInterval) {
            $computedSerialized = sprintf('P%dY%dM%dDT%dH%dM%dS', $computed->y, $computed->m, $computed->d, $computed->h, $computed->i, $computed->s);
        } else {
            $computedSerialized = $computed;
        }
        return [
            'type' => 'formula',
            'formula' => $cell->getValue(),
            'computed' => $computedSerialized,
        ];
    }
    if ($cell instanceof ErrorCell) {
        return ['type' => 'error', 'value' => $cell->getRawValue()];
    }
    if ($cell instanceof StringCell) {
        return ['type' => 'string', 'value' => $cell->getValue()];
    }
    return ['type' => 'string', 'value' => (string) $cell->getValue()];
}

/**
 * Read an XLSX file with OpenSpout v5.16.0 and return normalized sheet/row/cell data.
 *
 * @return list<array<string, mixed>>
 */
function read_xlsx_data(string $path, ?XlsxReaderOptions $options = null): array
{
    $reader = new XlsxReader($options ?? new XlsxReaderOptions());
    $reader->open($path);
    $sheets = [];
    foreach ($reader->getSheetIterator() as $sheet) {
        $rows = [];
        foreach ($sheet->getRowIterator() as $rowNum => $row) {
            $cells = [];
            foreach ($row->cells as $cell) {
                $cells[] = serialize_cell($cell);
            }
            $rows[] = [
                'row_num' => $rowNum,
                'cells' => $cells,
            ];
        }
        $merges = [];
        foreach ($sheet->getMergeCells() as $mc) {
            $merges[] = $mc;
        }
        $sheets[] = [
            'index' => $sheet->getIndex(),
            'name' => $sheet->getName(),
            'is_active' => $sheet->isActive(),
            'is_visible' => $sheet->isVisible(),
            'merge_cells' => $merges,
            'rows' => $rows,
        ];
    }
    $reader->close();
    return $sheets;
}

/**
 * Read a CSV file with OpenSpout v5.16.0 and return normalized rows.
 *
 * @return list<array<string, mixed>>
 */
function read_csv_data(string $path, ?CsvReaderOptions $options = null): array
{
    $reader = new CsvReader($options ?? new CsvReaderOptions());
    $reader->open($path);
    $rows = [];
    foreach ($reader->getSheetIterator() as $sheet) {
        foreach ($sheet->getRowIterator() as $rowNum => $row) {
            $cells = [];
            foreach ($row->cells as $cell) {
                $cells[] = serialize_cell($cell);
            }
            $rows[] = [
                'row_num' => $rowNum,
                'cells' => $cells,
            ];
        }
    }
    $reader->close();
    return $rows;
}

$xlsxCases = [];
$csvCases = [];

try {
    // -----------------------------------------------------------------------
    // XLSX Case 1: Basic cell types, special XML chars, Unicode, formulas
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-cell-types-basic.xlsx';
    $writer = new XlsxWriter();
    $writer->openToFile($rawPath);
    $writer->addRow(Row::fromValues(['string', 'int', 'neg_int', 'float', 'bool_t', 'bool_f', 'empty', 'formula']));
    $writer->addRow(Row::fromValues([
        "Hello <World> & \"Quotes\" 'Single'\nLine2 — 日本語",
        42,
        -1024,
        3.14159,
        true,
        false,
        '',
        '=SUM(B2:D2)',
    ]));
    $writer->addRow(new Row([
        Cell::fromValue('=1+1', detectFormulas: false),
        Cell::fromValue(0),
        Cell::fromValue(-0.5),
        Cell::fromValue(null),
        Cell::fromValue('_x0000_literal'),
    ]));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-cell-types-basic.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-cell-types-basic',
        'file' => 'xlsx/xlsx-cell-types-basic.xlsx',
        'sheets' => read_xlsx_data($canonical),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 2: Shared strings table (SHOULD_USE_INLINE_STRINGS = false)
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-shared-strings.xlsx';
    $writer = new XlsxWriter(new XlsxWriterOptions(SHOULD_USE_INLINE_STRINGS: false));
    $writer->openToFile($rawPath);
    $writer->addRow(Row::fromValues(['Department', 'Status']));
    $writer->addRow(Row::fromValues(['Engineering', 'Active']));
    $writer->addRow(Row::fromValues(['Engineering', 'Active']));
    $writer->addRow(Row::fromValues(['Design', 'Pending']));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-shared-strings.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-shared-strings',
        'file' => 'xlsx/xlsx-shared-strings.xlsx',
        'sheets' => read_xlsx_data($canonical),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 3: Dates (1900 date system, leap-year bug boundary, formatted vs raw)
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-dates-1900.xlsx';
    $writer = new XlsxWriter();
    $writer->openToFile($rawPath);
    $dateStyle = (new Style())->withFormat('yyyy-mm-dd');
    $dateTimeStyle = (new Style())->withFormat('yyyy-mm-dd hh:mm:ss');
    $writer->addRow(Row::fromValues(['Label', 'Value']));
    $writer->addRow(new Row([
        Cell::fromValue('date-only'),
        Cell::fromValue(new DateTimeImmutable('2026-03-15 00:00:00'), $dateStyle),
    ]));
    $writer->addRow(new Row([
        Cell::fromValue('date-time'),
        Cell::fromValue(new DateTimeImmutable('2026-03-15 14:30:45'), $dateTimeStyle),
    ]));
    $writer->addRow(new Row([
        Cell::fromValue('pre-leap-1900'),
        Cell::fromValue(new DateTimeImmutable('1900-02-28 00:00:00'), $dateStyle),
    ]));
    $writer->addRow(new Row([
        Cell::fromValue('post-leap-1900'),
        Cell::fromValue(new DateTimeImmutable('1900-03-01 00:00:00'), $dateStyle),
    ]));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-dates-1900.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-dates-1900',
        'file' => 'xlsx/xlsx-dates-1900.xlsx',
        'sheets' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_FORMAT_DATES: false)),
        'sheets_formatted' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_FORMAT_DATES: true)),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 4: 1904 date system workbook
    // -----------------------------------------------------------------------
    // Build a minimal valid XLSX with date1904="1" in workbook.xml and serial 1 (1904-01-02) + 44634 (2026-03-15)
    $entries1904 = [
        '[Content_Types].xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            . '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            . '<Default Extension="xml" ContentType="application/xml"/>'
            . '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            . '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            . '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            . '</Types>',
        '_rels/.rels' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            . '</Relationships>',
        'xl/_rels/workbook.xml.rels' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            . '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            . '</Relationships>',
        'xl/workbook.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            . '<workbookPr date1904="1"/>'
            . '<sheets><sheet name="Dates1904" sheetId="1" r:id="rId1"/></sheets>'
            . '</workbook>',
        'xl/styles.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            . '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            . '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
            . '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            . '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            . '<cellXfs count="2">'
            . '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            . '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
            . '</cellXfs>'
            . '</styleSheet>',
        'xl/worksheets/sheet1.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            . '<sheetData>'
            . '<row r="1"><c r="A1" t="inlineStr"><is><t>Label</t></is></c><c r="B1" t="inlineStr"><is><t>Date</t></is></c></row>'
            . '<row r="2"><c r="A2" t="inlineStr"><is><t>epoch-plus-one</t></is></c><c r="B2" s="1"><v>1</v></c></row>'
            . '<row r="3"><c r="A3" t="inlineStr"><is><t>modern-date</t></is></c><c r="B3" s="1"><v>44634</v></c></row>'
            . '</sheetData>'
            . '</worksheet>',
    ];
    ksort($entries1904, SORT_STRING);
    $canonical = $xlsxOutDir . '/xlsx-dates-1904.xlsx';
    file_put_contents($canonical, build_deterministic_store_zip($entries1904));
    $xlsxCases[] = [
        'id' => 'xlsx-dates-1904',
        'file' => 'xlsx/xlsx-dates-1904.xlsx',
        'sheets' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_FORMAT_DATES: false)),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 5: DateInterval durations
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-date-intervals.xlsx';
    $writer = new XlsxWriter();
    $writer->openToFile($rawPath);
    $durStyle = (new Style())->withFormat('[h]:mm:ss');
    $writer->addRow(Row::fromValues(['Task', 'Duration']));
    $writer->addRow(new Row([
        Cell::fromValue('Short'),
        Cell::fromValue(new DateInterval('PT2H30M15S'), $durStyle),
    ]));
    $writer->addRow(new Row([
        Cell::fromValue('Long'),
        Cell::fromValue(new DateInterval('P1DT4H0M0S'), $durStyle),
    ]));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-date-intervals.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-date-intervals',
        'file' => 'xlsx/xlsx-date-intervals.xlsx',
        'sheets' => read_xlsx_data($canonical),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 6: Full styles (fonts, colors, borders, alignments, wrap, rotation, format)
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-styles-full.xlsx';
    $writer = new XlsxWriter();
    $writer->openToFile($rawPath);
    $border = new Border(
        new BorderPart(BorderName::BOTTOM, Color::DARK_BLUE, BorderWidth::THICK, BorderStyle::SOLID),
        new BorderPart(BorderName::TOP, Color::BLACK, BorderWidth::THIN, BorderStyle::DASHED),
    );
    $headerStyle = (new Style())
        ->withFontBold(true)
        ->withFontItalic(true)
        ->withFontUnderline(true)
        ->withFontSize(14)
        ->withFontName('Georgia')
        ->withFontColor(Color::rgb(0x1E, 0x40, 0xAF))
        ->withBackgroundColor(Color::YELLOW)
        ->withCellAlignment(CellAlignment::CENTER)
        ->withCellVerticalAlignment(CellVerticalAlignment::CENTER)
        ->withShouldWrapText(true)
        ->withBorder($border);
    $numStyle = (new Style())
        ->withFontStrikethrough(true)
        ->withTextRotation(45)
        ->withShouldShrinkToFit(true)
        ->withFormat('#,##0.00');
    $writer->addRow(Row::fromValuesWithStyle(['Item', 'Amount'], $headerStyle));
    $writer->addRow(new Row([
        Cell::fromValue('Widget'),
        Cell::fromValue(1234.5, $numStyle),
    ]));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-styles-full.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-styles-full',
        'file' => 'xlsx/xlsx-styles-full.xlsx',
        'color_helpers' => [
            'rgb_1e40af' => Color::rgb(0x1E, 0x40, 0xAF),
            'argb_yellow' => Color::toARGB(Color::YELLOW),
        ],
        'sheets' => read_xlsx_data($canonical),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 7: Multi-sheet, visibility, and sheet name validation rules
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-multi-sheet.xlsx';
    $writer = new XlsxWriter();
    $writer->openToFile($rawPath);
    $writer->getCurrentSheet()->setName('Summary');
    $writer->addRow(Row::fromValues(['Key', 'Val']));
    $writer->addRow(Row::fromValues(['total', 2]));

    $sheet2 = $writer->addNewSheetAndMakeItCurrent();
    $sheet2->setName('HiddenData');
    $sheet2->setIsVisible(false);
    $writer->addRow(Row::fromValues(['Secret', '1']));

    $sheet3 = $writer->addNewSheetAndMakeItCurrent();
    $sheet3->setName('Orders');
    $writer->addRow(Row::fromValues(['Order', 'Amount']));
    $writer->addRow(Row::fromValues(['ORD-1', 99]));

    $invalidSheetNames = [
        '',
        str_repeat('A', 32),
        'Bad\\Name',
        'Bad/Name',
        'Bad?Name',
        'Bad*Name',
        'Bad:Name',
        'Bad[Name',
        'Bad]Name',
        "'LeadingQuote",
        "TrailingQuote'",
        'History',
        'Summary', // duplicate
    ];
    $invalidNameResults = [];
    foreach ($invalidSheetNames as $candidate) {
        $rejected = false;
        try {
            $sheet3->setName($candidate);
        } catch (InvalidSheetNameException) {
            $rejected = true;
        }
        $invalidNameResults[] = ['name' => $candidate, 'rejected' => $rejected];
    }
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-multi-sheet.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-multi-sheet',
        'file' => 'xlsx/xlsx-multi-sheet.xlsx',
        'invalid_sheet_names' => $invalidNameResults,
        'sheets' => read_xlsx_data($canonical),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 8: Layout (widths, hidden/outline/collapsed cols, SheetView,
    // AutoFilter, mergeCells, workbook Properties)
    // -----------------------------------------------------------------------
    $rawPath = $tmpDir . '/xlsx-layout-and-metadata.xlsx';
    $props = new Properties(
        title: 'Quarterly Report',
        subject: 'Finance',
        creator: 'Bowerbird SI',
        keywords: 'excel,report',
        description: 'Synthetic conformance workbook',
        category: 'Reports',
    );
    $opts = new XlsxWriterOptions(properties: $props);
    $opts->mergeCells(0, 1, 2, 1, 0); // A1:C1
    $writer = new XlsxWriter($opts);
    $writer->openToFile($rawPath);
    $sheet = $writer->getCurrentSheet();
    $sheet->setName('Layout');
    $sheet->setColumnWidth(25.5, 1);
    $sheet->setColumnWidthForRange(15.0, 2, 3);
    $sheet->setColumnHidden(true, 4);
    $sheet->setColumnOutlineLevel(1, 5);
    $sheet->setColumnCollapsed(true, 5);
    $sheet->setAutoFilter(new AutoFilter(0, 2, 2, 4));
    $sheet->setSheetView(
        new SheetView(
            showGridLines: false,
            rightToLeft: true,
            freezeRow: 2,
            freezeColumn: 'B',
        )
    );
    $writer->addRow(Row::fromValues(['Merged Banner', '', '']));
    $writer->addRow(Row::fromValues(['ColA', 'ColB', 'ColC']));
    $writer->addRow(Row::fromValues(['v1', 10, 20]));
    $writer->addRow(Row::fromValues(['v2', 30, 40]));
    $writer->close();

    $canonical = $xlsxOutDir . '/xlsx-layout-and-metadata.xlsx';
    canonicalize_xlsx_to_store_zip($rawPath, $canonical);
    $xlsxCases[] = [
        'id' => 'xlsx-layout-and-metadata',
        'file' => 'xlsx/xlsx-layout-and-metadata.xlsx',
        'sheets_with_merges' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_LOAD_MERGE_CELLS: true)),
        'metadata' => inspect_xlsx_metadata($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 9: Preserve empty rows vs skip empty rows
    // -----------------------------------------------------------------------
    $entriesSparse = [
        '[Content_Types].xml' => $entries1904['[Content_Types].xml'],
        '_rels/.rels' => $entries1904['_rels/.rels'],
        'xl/_rels/workbook.xml.rels' => $entries1904['xl/_rels/workbook.xml.rels'],
        'xl/styles.xml' => $entries1904['xl/styles.xml'],
        'xl/workbook.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            . '<sheets><sheet name="Sparse" sheetId="1" r:id="rId1"/></sheets>'
            . '</workbook>',
        'xl/worksheets/sheet1.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            . '<sheetData>'
            . '<row r="1"><c r="A1" t="inlineStr"><is><t>First</t></is></c></row>'
            . '<row r="4"><c r="A4" t="inlineStr"><is><t>Fourth</t></is></c><c r="C4"><v>99</v></c></row>'
            . '</sheetData>'
            . '</worksheet>',
    ];
    ksort($entriesSparse, SORT_STRING);
    $canonical = $xlsxOutDir . '/xlsx-sparse-empty-rows.xlsx';
    file_put_contents($canonical, build_deterministic_store_zip($entriesSparse));
    $xlsxCases[] = [
        'id' => 'xlsx-sparse-empty-rows',
        'file' => 'xlsx/xlsx-sparse-empty-rows.xlsx',
        'sheets_skip_empty' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_PRESERVE_EMPTY_ROWS: false)),
        'sheets_preserve_empty' => read_xlsx_data($canonical, new XlsxReaderOptions(SHOULD_PRESERVE_EMPTY_ROWS: true)),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 10: Phonetic <rPh> runs skipped in shared strings & inline strings
    // -----------------------------------------------------------------------
    $entriesPhonetic = [
        '[Content_Types].xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            . '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            . '<Default Extension="xml" ContentType="application/xml"/>'
            . '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            . '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            . '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            . '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            . '</Types>',
        '_rels/.rels' => $entries1904['_rels/.rels'],
        'xl/_rels/workbook.xml.rels' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            . '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            . '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
            . '</Relationships>',
        'xl/styles.xml' => $entries1904['xl/styles.xml'],
        'xl/workbook.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            . '<sheets><sheet name="Phonetic" sheetId="1" r:id="rId1"/></sheets>'
            . '</workbook>',
        'xl/sharedStrings.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">'
            . '<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si>'
            . '</sst>',
        'xl/worksheets/sheet1.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            . '<sheetData>'
            . '<row r="1">'
            . '<c r="A1" t="s"><v>0</v></c>'
            . '<c r="B1" t="inlineStr"><is><t>大阪</t><rPh sb="0" eb="2"><t>オオサカ</t></rPh></is></c>'
            . '<c r="C1" t="e"><v>#DIV/0!</v></c>'
            . '<c r="D1" t="d"><v>2026-06-15T09:15:00</v></c>'
            . '</row>'
            . '</sheetData>'
            . '</worksheet>',
    ];
    ksort($entriesPhonetic, SORT_STRING);
    $canonical = $xlsxOutDir . '/xlsx-phonetic-error-isodate.xlsx';
    file_put_contents($canonical, build_deterministic_store_zip($entriesPhonetic));
    $xlsxCases[] = [
        'id' => 'xlsx-phonetic-error-isodate',
        'file' => 'xlsx/xlsx-phonetic-error-isodate.xlsx',
        'sheets' => read_xlsx_data($canonical),
    ];

    // -----------------------------------------------------------------------
    // XLSX Case 11: Package-root relationship targets (/xl/worksheets/sheet1.xml)
    // -----------------------------------------------------------------------
    $entriesPkgRoot = [
        '[Content_Types].xml' => $entries1904['[Content_Types].xml'],
        '_rels/.rels' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml"/>'
            . '</Relationships>',
        'xl/_rels/workbook.xml.rels' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>'
            . '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/xl/styles.xml"/>'
            . '</Relationships>',
        'xl/styles.xml' => $entries1904['xl/styles.xml'],
        'xl/workbook.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            . '<sheets><sheet name="PkgRoot" sheetId="1" r:id="rId1"/></sheets>'
            . '</workbook>',
        'xl/worksheets/sheet1.xml' => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            . '<sheetData>'
            . '<row r="1"><c r="A1" t="inlineStr"><is><t>Header</t></is></c></row>'
            . '<row r="2"><c r="A2" t="inlineStr"><is><t>PackageRootOK</t></is></c></row>'
            . '</sheetData>'
            . '</worksheet>',
    ];
    ksort($entriesPkgRoot, SORT_STRING);
    $canonical = $xlsxOutDir . '/xlsx-package-root-rels.xlsx';
    file_put_contents($canonical, build_deterministic_store_zip($entriesPkgRoot));
    $xlsxCases[] = [
        'id' => 'xlsx-package-root-rels',
        'file' => 'xlsx/xlsx-package-root-rels.xlsx',
        'sheets' => read_xlsx_data($canonical),
    ];

    // -----------------------------------------------------------------------
    // CSV Case 1: Basic BOM, quoting, embedded commas/quotes/newlines
    // -----------------------------------------------------------------------
    $csvPath = $tmpDir . '/csv-basic.csv';
    $csvWriter = new CsvWriter(new CsvWriterOptions(FIELD_DELIMITER: ',', FIELD_ENCLOSURE: '"', SHOULD_ADD_BOM: true, EOL: "\n"));
    $csvWriter->openToFile($csvPath);
    $csvWriter->addRow(Row::fromValues(['Name', 'Note', 'Amount']));
    $csvWriter->addRow(Row::fromValues(['Alice, Jr.', 'Says "hi"', 42]));
    $csvWriter->addRow(Row::fromValues(['Bob', "Line 1\nLine 2", -3.5]));
    $csvWriter->close();
    $csvRaw = file_get_contents($csvPath);
    $csvCases[] = [
        'id' => 'csv-basic-bom-quoting',
        'raw_base64' => base64_encode($csvRaw),
        'rows' => read_csv_data($csvPath),
    ];

    // -----------------------------------------------------------------------
    // CSV Case 2: Custom delimiter & enclosure, no BOM, CRLF
    // -----------------------------------------------------------------------
    $csvPath = $tmpDir . '/csv-custom.csv';
    $csvWriter = new CsvWriter(new CsvWriterOptions(FIELD_DELIMITER: ';', FIELD_ENCLOSURE: '#', SHOULD_ADD_BOM: false, EOL: "\r\n"));
    $csvWriter->openToFile($csvPath);
    $csvWriter->addRow(Row::fromValues(['Code', 'Desc']));
    $csvWriter->addRow(Row::fromValues(['A;1', 'Has #hash# inside']));
    $csvWriter->close();
    $csvRaw = file_get_contents($csvPath);
    $csvCases[] = [
        'id' => 'csv-custom-delimiter-enclosure',
        'delimiter' => ';',
        'enclosure' => '#',
        'bom' => false,
        'eol' => "\r\n",
        'raw_base64' => base64_encode($csvRaw),
        'rows' => read_csv_data($csvPath, new CsvReaderOptions(FIELD_DELIMITER: ';', FIELD_ENCLOSURE: '#')),
    ];

    // -----------------------------------------------------------------------
    // CSV Case 3: Encodings (UTF-16LE with BOM, Windows-1252 / ISO-8859-1, GBK)
    // -----------------------------------------------------------------------
    $utf8Sample = "Name,City\nCafé,München\n";
    $encSamples = [
        'UTF-16LE' => "\xFF\xFE" . mb_convert_encoding($utf8Sample, 'UTF-16LE', 'UTF-8'),
        'ISO-8859-1' => mb_convert_encoding($utf8Sample, 'ISO-8859-1', 'UTF-8'),
        'GBK' => mb_convert_encoding("Name,City\n测试,北京\n", 'GBK', 'UTF-8'),
    ];
    $encResults = [];
    foreach ($encSamples as $enc => $bytes) {
        $p = $tmpDir . "/csv-enc-{$enc}.csv";
        file_put_contents($p, $bytes);
        $encResults[$enc] = [
            'raw_base64' => base64_encode($bytes),
            'rows' => read_csv_data($p, new CsvReaderOptions(ENCODING: $enc)),
        ];
    }
    $csvCases[] = [
        'id' => 'csv-encodings',
        'samples' => $encResults,
    ];

    // -----------------------------------------------------------------------
    // CSV Case 4: Preserve empty rows vs skip empty rows
    // -----------------------------------------------------------------------
    $csvEmptyPath = $tmpDir . '/csv-empty-rows.csv';
    $csvEmptyRaw = "A,B\n1,2\n\n3,4\n";
    file_put_contents($csvEmptyPath, $csvEmptyRaw);
    $csvCases[] = [
        'id' => 'csv-preserve-empty-rows',
        'raw_base64' => base64_encode($csvEmptyRaw),
        'rows_skip_empty' => read_csv_data($csvEmptyPath, new CsvReaderOptions(SHOULD_PRESERVE_EMPTY_ROWS: false)),
        'rows_preserve_empty' => read_csv_data($csvEmptyPath, new CsvReaderOptions(SHOULD_PRESERVE_EMPTY_ROWS: true)),
    ];

    // -----------------------------------------------------------------------
    // CSV Case 5: Typed cells (bool true/false, DateTime, DateInterval)
    // -----------------------------------------------------------------------
    $csvTypedPath = $tmpDir . '/csv-typed.csv';
    $csvTypedWriter = new CsvWriter(new CsvWriterOptions(SHOULD_ADD_BOM: false, EOL: "\n"));
    $csvTypedWriter->openToFile($csvTypedPath);
    $csvTypedWriter->addRow(Row::fromValues(['BoolT', 'BoolF', 'DateTime', 'Duration']));
    $csvTypedWriter->addRow(Row::fromValues([
        true,
        false,
        new DateTimeImmutable('2026-03-15 14:30:45'),
        new DateInterval('PT2H30M15S'),
    ]));
    $csvTypedWriter->close();
    $csvTypedRaw = file_get_contents($csvTypedPath);
    $csvCases[] = [
        'id' => 'csv-typed-cells',
        'raw_base64' => base64_encode($csvTypedRaw),
        'rows' => read_csv_data($csvTypedPath),
    ];

    write_json_fixture($fixturesDir . '/openspout-xlsx.json', [
        'schema' => 1,
        'cases' => $xlsxCases,
    ]);
    write_json_fixture($fixturesDir . '/openspout-csv.json', [
        'schema' => 1,
        'cases' => $csvCases,
    ]);
} finally {
    // Cleanup tmp dir
    if (is_dir($tmpDir)) {
        foreach (glob($tmpDir . '/*') ?: [] as $f) {
            @unlink($f);
        }
        @rmdir($tmpDir);
    }
}
