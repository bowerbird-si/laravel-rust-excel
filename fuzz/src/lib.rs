//! Parser entry points shared by libFuzzer and the core corpus regression test.

use std::io::{Cursor, Read};

use laravel_rust_excel_core::{
    FastExcelEngine, ReaderLimits, SpreadsheetFormat,
    csv::{CsvReadOptions, CsvReader},
    format::{column_ref_to_index, detect_format_from_hints},
    formula::escape_csv_formula,
    fs_guard::sanitize_download_filename,
    xlsx::{XlsxReadOptions, XlsxReader, date::parse_iso_date},
};

fn limits() -> ReaderLimits {
    ReaderLimits::default()
        .with_max_archive_bytes(256 * 1024)
        .with_max_zip_entries(32)
        .with_max_uncompressed_entry_bytes(2 * 1024 * 1024)
        .with_max_total_uncompressed_bytes(3 * 1024 * 1024)
        .with_max_compression_ratio(40)
        .with_max_rows(128)
        .with_max_columns(32)
        .with_max_cell_bytes(4 * 1024)
        .with_max_row_bytes(16 * 1024)
        .with_max_shared_strings(256)
        .with_max_shared_strings_bytes(64 * 1024)
        .with_max_styles(128)
        .with_max_sheets(8)
        .with_max_xml_depth(32)
        .with_max_materialized_bytes(256 * 1024)
        .with_max_materialized_cells(4096)
}

/// Drains every worksheet accepted by the bounded OpenSpout XLSX reader.
pub fn parse_xlsx(data: &[u8]) {
    for load_layout in [false, true] {
        let mut options = XlsxReadOptions::default();
        options.limits = limits();
        options.should_load_merge_cells = load_layout;
        options.should_format_dates = load_layout;
        options.should_preserve_empty_rows = load_layout;
        if let Ok(mut workbook) = XlsxReader::new(Cursor::new(data), options) {
            for index in 0..workbook.sheets().len() {
                if let Ok(rows) = workbook.sheet(index) {
                    for _ in rows {}
                }
            }
        }
    }

    let engine = FastExcelEngine::new().limits(limits()).without_headers();
    if let Ok(rows) = engine.import_reader(Cursor::new(data), Some("xlsx"), None)
        && let Ok(workbook) = engine.export_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Xlsx, rows)
    {
        let mut archive =
            zip::ZipArchive::new(workbook).unwrap_or_else(|error| panic!("generated XLSX archive: {error}"));
        let mut sheet = archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap_or_else(|error| panic!("generated worksheet: {error}"));
        let mut xml = String::new();
        sheet
            .read_to_string(&mut xml)
            .unwrap_or_else(|error| panic!("generated worksheet XML: {error}"));
        assert!(!xml.contains("<f>"));
    }
}

/// Drains the bounded OpenSpout CSV reader under several FastExcel configurations.
pub fn parse_csv(data: &[u8]) {
    for (delimiter, enclosure, encoding) in [
        (b',', b'"', "UTF-8"),
        (b';', b'#', "GBK"),
        (b'\t', b'"', "UTF-16LE"),
    ] {
        let mut options = CsvReadOptions::default();
        options.limits = limits();
        options.delimiter = delimiter;
        options.enclosure = enclosure;
        options.encoding = encoding.into();
        if let Ok(rows) = CsvReader::new(data, options) {
            for _ in rows {}
        }
    }
}

/// Exercises format detection, filenames, column references, formulas, and ISO dates.
pub fn parse_helpers(data: &[u8]) {
    let _ = detect_format_from_hints(&mut Cursor::new(data), None, None);
    if let Ok(input) = std::str::from_utf8(data) {
        let _ = detect_format_from_hints(&mut Cursor::new(data), Some(input), Some(input));
        let _ = column_ref_to_index(input, 16_384);
        let _ = sanitize_download_filename(input);
        let _ = escape_csv_formula(input);
        let _ = parse_iso_date(input);
    }
}
