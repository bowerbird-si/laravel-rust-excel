//! Compiles and exercises the non-trivial code snippets shown in `docs/` and `docs/home.toml`.

use std::fs::File;
use std::path::{Path, PathBuf};

use laravel::http::{Download, UploadedFile};
use laravel_rust_excel::{
    Cell, CellValue, ExcelError, ExcelFactory, FastExcel, NamedRow, ReaderLimits, Result, Row, RowInput,
    SheetCollection, fastexcel,
    style::{CellAlignment, Color, Style},
    xlsx::{AutoFilter, MergeCell, SheetMetadata, WorkbookProperties, XlsxWriteOptions, XlsxWriter},
};

#[allow(dead_code)]
async fn export_orders_snippet(factory: ExcelFactory) -> laravel::Result<Download> {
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

#[allow(dead_code)]
fn parse_upload_snippet(
    factory: &ExcelFactory,
    upload: &UploadedFile,
) -> std::result::Result<Vec<NamedRow>, String> {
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

fn export_report_snippet(path: &Path) -> Result<PathBuf> {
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

fn write_cli_report_snippet(path: &Path) -> Result<()> {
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

#[test]
fn docs_cookbook_and_guide_snippets_run() {
    let dir = tempfile::tempdir().unwrap();

    // Standalone getting-started roundtrip
    let simple = dir.path().join("simple.xlsx");
    let excel = fastexcel();
    excel
        .export(
            &simple,
            [RowInput::named([("Name", Cell::from_string("Jane", false))])],
        )
        .unwrap();
    assert_eq!(excel.import(&simple).unwrap().len(), 1);

    // Configuration per-operation limits
    let limits = ReaderLimits::default()
        .with_max_archive_bytes(10 * 1024 * 1024)
        .with_max_rows(50_000)
        .with_max_columns(64)
        .with_max_compression_ratio(50);
    let _strict = FastExcel::new()
        .configure_csv(b';', b'"', "UTF-8", false)
        .limits(limits);

    // Multi-sheet styled report recipe
    let report = dir.path().join("report.xlsx");
    export_report_snippet(&report).unwrap();
    let sheets = FastExcel::new()
        .with_sheets_names()
        .import_sheets(&report)
        .unwrap();
    assert_eq!(sheets.len(), 2);
    assert_eq!(sheets[0].name.as_deref(), Some("Summary"));
    assert_eq!(sheets[1].name.as_deref(), Some("Notes"));

    // Chunked lazy import recipe
    let chunk_path = dir.path().join("chunked.xlsx");
    let mut rows = Vec::new();
    for i in 1..=10 {
        rows.push(RowInput::named([
            ("Name", Cell::from_string(format!("Item {i}"), false)),
            ("Code", Cell::from_string(format!("C{i}"), false)),
            ("Extra", Cell::new(CellValue::Int(i))),
        ]));
    }
    FastExcel::new().export(&chunk_path, rows).unwrap();
    let chunk: Vec<NamedRow> = FastExcel::new()
        .header_row(Some(1))
        .start_row(4)
        .limit_rows(Some(3))
        .only_columns(Some(&["A", "C"]))
        .unwrap()
        .import_lazy(&chunk_path)
        .unwrap()
        .collect::<Result<Vec<_>>>()
        .unwrap();
    assert_eq!(chunk.len(), 3);
    assert_eq!(chunk[0].get("Name"), Some(&CellValue::String("Item 3".into())));
    assert_eq!(chunk[0].get("Extra"), Some(&CellValue::Int(3)));

    // Core CLI report recipe
    let cli_path = dir.path().join("cli.xlsx");
    write_cli_report_snippet(&cli_path).unwrap();
    let cli_rows = FastExcel::new()
        .header_row(Some(2))
        .start_row(3)
        .import(&cli_path)
        .unwrap();
    assert_eq!(cli_rows.len(), 1);
    assert_eq!(
        cli_rows[0].get("Item"),
        Some(&CellValue::String("Widgets".into()))
    );
    assert_eq!(cli_rows[0].get("Total"), Some(&CellValue::Int(42)));
}
