# Migrating from PHP

Map `rap2hpoutre/fast-excel` and `openspout/openspout` PHP code to `laravel-rust-excel`, and review every deliberate difference before moving workloads to Rust.

## Side-by-side example

PHP (`rap2hpoutre/fast-excel`):

```php
use OpenSpout\Common\Entity\Style\Style;
use Rap2hpoutre\FastExcel\FastExcel;

(new FastExcel($rows))
    ->headerStyle((new Style())->setFontBold())
    ->autoSizeColumns(true, 30.0, 12.0)
    ->escapeFormulas()
    ->export('orders.xlsx');

$chunk = (new FastExcel())
    ->headerRow(1)
    ->startRow(102)
    ->limitRows(100)
    ->onlyColumns(['A', 'B', 'E'])
    ->import('orders.xlsx');
```

Rust (`laravel-rust-excel`):

```rust
use std::path::Path;
use laravel_rust_excel::{FastExcel, NamedRow, Result, RowInput, style::Style};

fn export_and_import(path: &Path, rows: Vec<RowInput>) -> Result<Vec<NamedRow>> {
    FastExcel::new()
        .header_style(Style::default().with_font_bold(true))
        .auto_size_columns(true, 30.0, 12.0)
        .export(path, rows)?;

    FastExcel::new()
        .header_row(Some(1))
        .start_row(102)
        .limit_rows(Some(100))
        .only_columns(Some(&["A", "B", "E"]))?
        .import(path)
}
```

## API mapping

| PHP (`fast-excel` / `openspout`) | Rust (`laravel-rust-excel`) |
| --- | --- |
| `new FastExcel($data)` / `FastExcel::data($data)` | `FastExcel::new()` (pass rows to `export`, `export_with`, `download`) |
| `fastexcel()` | `fastexcel()` |
| `FastExcelServiceProvider` | `FastExcelServiceProvider` (binds `ExcelFactory` and `ExcelConfig`) |
| `new SheetCollection([...])` | `SheetCollection::new()` / `push_named(...)` |
| `->export($path, $cb)` | `.export(path, rows)` / `.export_with(path, items, cb)` |
| `->download($filename, $cb)` | `.download(filename, rows)` / `.download_with(filename, items, cb)` |
| `->import($path, $cb)` | `.import(path)` / `.import_with(path, cb)` / `.import_uploaded(&file)` |
| `->importLazy($path, $cb)` | `.import_lazy(path)` / `.import_lazy_uploaded(&file)` (apply Rust iterator `.map()` / `.filter_map()` for callbacks) |
| `->importSheets($path, $cb)` | `.import_sheets(path)` / `.import_sheets_with(path, \|sheet, row\| ...)` |
| `->sheet(2)` / `->sheet('Orders')` | `.sheet(2usize)` / `.sheet("Orders")` |
| `->withoutHeaders()` | `.without_headers()` |
| `->withSheetsNames()` / `->withSheetContext()` | `.with_sheets_names()` / `.with_sheet_context()` |
| `->startRow(2)` / `->headerRow(1)` | `.start_row(2)` / `.header_row(Some(1))` |
| `->limitRows(100)` | `.limit_rows(Some(100))` |
| `->limitColumns('H')` / `->onlyColumns(['A', 'B'])` | `.limit_columns(Some("H"))?` / `.only_columns(Some(&["A", "B"]))?` |
| `->transpose()` | `.transpose()` |
| `->configureCsv(';', '#', 'GBK', false)` | `.configure_csv(b';', b'#', "GBK", false)` |
| `->hideColumnsPrefixedWith('_')` | `.hide_columns_prefixed_with("_")` |
| `->stringValues()` / `->setColumnFormat([...])` | `.string_values(true)` / `.set_column_format([...])` |
| `->escapeFormulas()` | Enabled by default; call `.escape_formulas(false)` to disable |
| `->headerStyle(...)` / `->rowsStyle(...)` | `.header_style(...)` / `.rows_style(...)` |
| `->setHeaderColumnStyles(...)` / `->setColumnStyles(...)` | `.set_header_column_styles(...)` / `.set_column_styles(...)` |
| `->autoSizeColumns(true, 30.0, 12.0)` | `.auto_size_columns(true, 30.0, 12.0)` |
| `->rightToLeft(true)` | `.right_to_left(true)` |
| `->configureOptionsUsing(...)` | `.configure_xlsx_write_options(...)` |

## Deliberate differences from PHP

Every `diverged` ability in [`parity.toml`](../parity.toml) is listed below:

- **`export.escape_formulas_default`:** `escape_formulas` defaults to `true` in Rust instead of PHP's `false`. Plain string values starting with `=` are written as literal text cells in XLSX, and CSV strings starting with `=`, `+`, `-`, `@`, `\t`, or `\r` (including after leading UTF-8 BOM or ASCII whitespace) are prefixed with `'`. Imported formula cells also unwrap to their cached values on FastExcel import so re-exporting an upload never emits active formulas. Call `.escape_formulas(false)` or construct `Cell::formula(...)` explicitly when exporting trusted formulas.
- **`export.configure_options_and_writer`:** Exposes `configure_xlsx_write_options()` for XLSX writer options; replacing the writer implementation via `configureWriterUsing()` and mutating reader options via `configureOptionsUsing()` are not mirrored (configure reader limits and CSV options directly on `FastExcel`).
- **`export.ods` and `import.ods`:** v0.1.0 supports XLSX and CSV. OpenDocument Spreadsheet (`.ods`) inputs and outputs fail closed with `ExcelError::UnsupportedFeature` and are tracked for a future release.
- **`fastexcel.facade`:** Laravel for Rust uses typed `FastExcel`, `fastexcel()`, and container-injected `ExcelFactory` registered by `FastExcelServiceProvider` instead of PHP static facades.
- **`import.configure_reader_deprecated`:** `configureReaderUsing()` is a deprecated no-op in upstream v5 and is omitted. Configure reader limits and CSV options directly on `FastExcel` or `ExcelConfig`.
- **`engine.xlsx_encryption`:** Password-encrypted OOXML/CFB containers (`D0 CF 11 E0 A1 B1 1A E1`) are not implemented in v0.1.0 and return `ExcelError::UnsupportedFeature`.
- **`engine.xlsx_data_validation_and_comments`:** XLSX data validation rules, cell comments, and `ImageCell` are not implemented in v0.1.0 and are tracked for a future release.
- **`engine.xlsx_auto_sheet_rollover`:** Automatic sheet rollover at 1,048,576 rows is not implemented in v0.1.0; create additional sheets explicitly with `SheetCollection` or `start_sheet()`.
- **`engine.xlsx_print_layout`:** XLSX print setup (`PageSetup`, `PageMargin`, `HeaderFooter`, `printTitleRows`) is not implemented in v0.1.0; tracked for a future release.
- **`engine.xlsx_sheet_and_workbook_protection`:** XLSX worksheet and workbook protection XML elements are not implemented in v0.1.0; tracked for a future release.

## Migration traps

- **CSV formulas on round-trip:** If your tests export CSV strings that start with `-` or `+` (such as phone numbers) and re-import them expecting the exact original string, either set `.escape_formulas(false)` for trusted internal data or strip the leading `'` when appropriate. Numeric `CellValue::Int` and `CellValue::Float` values are never prefixed.
- **Typed cells instead of loose scalars:** `NamedRow` holds `CellValue` variants (`Int`, `Float`, `String`, `Bool`, `DateTime`, `DateInterval`, `Formula`, `Error`, `Empty`) rather than untyped PHP arrays. Match on `CellValue` directly or format with `ToString`.
- **No implicit `UploadedFile` string path coercion:** `import_uploaded` takes `&laravel::http::UploadedFile` and opens it with `O_NOFOLLOW` on Unix; call `import(path)` explicitly for trusted filesystem paths.
