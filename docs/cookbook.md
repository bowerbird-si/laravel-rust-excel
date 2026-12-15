# Cookbook

End-to-end recipes for exporting downloads, importing uploaded files, streaming large spreadsheets in chunks, styling multi-sheet workbooks, and working with custom CSV encodings.

## Stream an XLSX download from a handler

**Goal:** Export rows directly to a browser download with sanitized attachment headers and formula protection enabled by default.

**Setup:** Register `FastExcelServiceProvider` on your `Application`.

```rust
use laravel::http::Download;
use laravel_rust_excel::{Cell, CellValue, ExcelFactory, RowInput};

pub async fn export_orders(factory: ExcelFactory) -> laravel::Result<Download> {
    let rows = [
        RowInput::named([
            ("Order", Cell::from_string("ORD-1001", false)),
            ("Customer", Cell::from_string("Jane Van Placeholder", false)),
            ("Total", Cell::new(CellValue::Float(149.50))),
        ]),
        RowInput::named([
            ("Order", Cell::from_string("ORD-1002", false)),
            ("Customer", Cell::from_string("=SUM(A1:A2)", false)),
            ("Total", Cell::new(CellValue::Float(89.00))),
        ]),
    ];

    factory
        .make()
        .download("orders-2026.xlsx", rows)
        .map_err(|err| laravel::abort_with(500, err.to_string()))
}
```

**How it works and pitfalls:**
- `download` writes to a bounded temporary file and streams chunks via `laravel::http::Download::try_stream`, so large XLSX responses do not buffer the whole archive in memory.
- Filenames are sanitized to strip CR, LF, NUL, and path separators.
- With default `escape_formulas = true`, `"=SUM(A1:A2)"` is written as a literal text cell, not an executable formula.

## Import an uploaded spreadsheet

**Goal:** Accept an uploaded `.xlsx` or `.csv` file from a multipart form, including extensionless temporary upload paths, and handle typed errors.

```rust
use laravel::http::UploadedFile;
use laravel_rust_excel::{ExcelError, ExcelFactory, NamedRow};

pub fn parse_upload(factory: &ExcelFactory, upload: &UploadedFile) -> Result<Vec<NamedRow>, String> {
    factory.make().import_uploaded(upload).map_err(|err| match err {
        ExcelError::LimitExceeded { kind, limit } => {
            format!("Spreadsheet exceeded {kind:?} limit ({limit})")
        }
        ExcelError::ZipBomb | ExcelError::UnsafeXml | ExcelError::PathTraversal(_) => {
            "Rejected unsafe spreadsheet archive".into()
        }
        ExcelError::UnsupportedFeature(msg) => format!("Unsupported format: {msg}"),
        other => format!("Could not read spreadsheet: {other}"),
    })
}
```

**How it works and pitfalls:**
- `import_uploaded` opens the temporary upload file with `O_NONBLOCK` and `O_NOFOLLOW` on Unix and verifies `metadata.is_file()` before reading.
- When `client_extension()` is absent, the importer inspects MIME hints and magic bytes (`PK` for XLSX, plain text for CSV, rejecting ODS archives with `ExcelError::UnsupportedFeature`).

## Stream a large file in chunks with custom headers

**Goal:** Read a 100,000-row report with a banner on row 1, headers on row 2, and process data starting at row 1,003 without loading the entire sheet into RAM.

```rust
use std::path::Path;
use laravel_rust_excel::{FastExcel, Result};

pub fn import_page(path: &Path, page: usize, page_size: usize) -> Result<Vec<String>> {
    let start = 3 + page * page_size;
    let iter = FastExcel::new()
        .header_row(Some(2))
        .start_row(start)
        .limit_rows(Some(page_size))
        .only_columns(Some(&["A", "C"]))?
        .import_lazy(path)?;

    let mut names = Vec::new();
    for row in iter {
        let row = row?;
        if let Some(name) = row.get("Name") {
            names.push(name.to_string());
        }
    }
    Ok(names)
}
```

**How it works and pitfalls:**
- `import_lazy` yields one `Result<NamedRow>` at a time from the streaming XML or CSV reader.
- `only_columns` and `limit_columns` are mutually exclusive; setting one clears the other.
- `import_lazy` rejects `.transpose()` with `ExcelError::UnsupportedFeature` because transposing requires buffering every row.

## Export a styled multi-sheet workbook

**Goal:** Create a multi-sheet XLSX file with named sheets, header and column styles, automatic column widths, and right-to-left sheet view.

```rust
use std::path::{Path, PathBuf};
use laravel_rust_excel::{
    Cell, CellValue, FastExcel, Result, RowInput, SheetCollection,
    style::{CellAlignment, Color, Style},
};

pub fn export_report(path: &Path) -> Result<PathBuf> {
    let header_style = Style::default()
        .with_font_bold(true)
        .with_font_size(13)
        .with_background_color(Color::YELLOW);
    let amount_style = Style::default()
        .with_alignment(CellAlignment::Right)
        .with_format("#,##0.00");

    let mut sheets = SheetCollection::new();
    sheets.push_named(
        "Summary",
        vec![RowInput::named([
            ("Metric", Cell::from_string("Revenue", false)),
            ("Amount", Cell::new(CellValue::Float(12500.75))),
        ])],
    );
    sheets.push_named("Notes", vec![]);

    FastExcel::new()
        .header_style(header_style)
        .set_column_styles([(1, amount_style)])
        .auto_size_columns(true, 40.0, 12.0)
        .export_sheets(path, sheets)
}
```

**How it works and pitfalls:**
- Empty sheets in a multi-sheet XLSX export receive a single-space placeholder row so spreadsheet readers open the workbook cleanly, matching PHP FastExcel.
- Multi-sheet exports to `.csv` return `ExcelError::UnsupportedFeature` because CSV holds only one sheet.

## Import and export CSV with custom delimiter and encoding

**Goal:** Read a semicolon-delimited GBK CSV file and write a UTF-8 CSV without a BOM.

```rust
use std::path::Path;
use laravel_rust_excel::{FastExcel, Result, RowInput};

pub fn convert_gbk_csv(input: &Path, output: &Path) -> Result<()> {
    let rows = FastExcel::new()
        .configure_csv(b';', b'"', "GBK", false)
        .import(input)?;

    let export_rows = rows.into_iter().map(|row| {
        RowInput::named(
            row.into_vec()
                .into_iter()
                .map(|(k, v)| (k, laravel_rust_excel::Cell::new(v))),
        )
    });

    FastExcel::new()
        .configure_csv(b',', b'"', "UTF-8", false)
        .export(output, export_rows)?;
    Ok(())
}
```

**How it works and pitfalls:**
- CSV imports support `UTF-8`, `UTF-16LE`, `UTF-16BE`, `ISO-8859-1`, `Windows-1252`, `GBK`, and other WHATWG encoding labels via `encoding_rs`.
- Malformed byte sequences or NUL bytes fail closed with `ExcelError::Encoding` or `ExcelError::InvalidFormat`.

## Use `laravel-rust-excel-core` without Laravel

**Goal:** Write an XLSX workbook with merged cells, frozen panes, auto-filter, and workbook properties from a CLI binary.

```rust
use std::fs::File;
use laravel_rust_excel_core::{
    Cell, CellValue, Result, Row,
    xlsx::{AutoFilter, MergeCell, SheetMetadata, WorkbookProperties, XlsxWriteOptions, XlsxWriter},
};

pub fn write_cli_report(path: &std::path::Path) -> Result<()> {
    let mut opts = XlsxWriteOptions::default();
    opts.properties = WorkbookProperties::empty();
    opts.properties.title = Some("Quarterly Report".into());
    opts.properties.creator = Some("Bowerbird SI".into());

    let mut writer = XlsxWriter::new(File::create(path)?, opts);
    let mut sheet = SheetMetadata::new("Report");
    sheet.merge_cells.push(MergeCell("A1:B1".into()));
    sheet.auto_filter = Some(AutoFilter("A2:B3".into()));
    sheet.view.freeze_row = Some(2);
    writer.start_sheet(sheet)?;
    writer.write_row(&Row::from_values([
        CellValue::String("Quarterly Report".into()),
        CellValue::Empty,
    ]))?;
    writer.write_row(&Row::from_values([
        CellValue::String("Item".into()),
        CellValue::String("Total".into()),
    ]))?;
    writer.write_row(&Row::from_values([
        CellValue::String("Widgets".into()),
        CellValue::Int(42),
    ]))?;
    writer.finish()?;
    Ok(())
}
```
