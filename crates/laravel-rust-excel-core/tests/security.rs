//! Regression tests for spreadsheet input limits and safe export defaults.

use std::{
    io::{Cursor, Read, Write},
    path::Path,
};

use laravel_rust_excel_core::{
    Cell, CellValue, ExcelError, ExportSheet, FastExcelEngine, LimitKind, ReaderLimits, Result, Row,
    RowInput, SpreadsheetFormat,
    csv::{CsvReadOptions, CsvReader, CsvWriteOptions, CsvWriter},
    format::{
        column_index_to_letters, column_ref_to_index, detect_format_from_hints, detect_format_from_path,
    },
    formula::is_formula_trigger,
    fs_guard::open_regular_file,
    xlsx::{SheetMetadata, XlsxReadOptions, XlsxReader, XlsxWriteOptions, XlsxWriter},
};
use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

const WORKBOOK: &str = r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" r:id="w1"/></sheets></workbook>"#;
const RELS: &str = r#"<Relationships><Relationship Id="w1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="ss" Type="sharedStrings" Target="sharedStrings.xml"/><Relationship Id="st" Type="styles" Target="styles.xml"/></Relationships>"#;
const SHEET: &str =
    r#"<worksheet><sheetData><row r="1"><c r="A1"><v>8</v></c></row></sheetData></worksheet>"#;
const STYLE: &str = r#"<styleSheet><cellXfs><xf/></cellXfs></styleSheet>"#;
const STRINGS: &str = "<sst><si><t>abcdefghi</t></si></sst>";
const VALID: [(&str, &str); 5] = [
    ("xl/workbook.xml", WORKBOOK),
    ("xl/_rels/workbook.xml.rels", RELS),
    ("xl/worksheets/sheet1.xml", SHEET),
    ("xl/styles.xml", STYLE),
    ("xl/sharedStrings.xml", STRINGS),
];

fn ok<T, E: std::fmt::Debug>(value: std::result::Result<T, E>) -> T {
    value.unwrap_or_else(|error| panic!("unexpected failure: {error:?}"))
}

fn make_zip<'a>(
    entries: impl IntoIterator<Item = (&'a str, &'a [u8])>,
    method: CompressionMethod,
) -> Vec<u8> {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, value) in entries {
        ok(zip.start_file(name, SimpleFileOptions::default().compression_method(method)));
        ok(zip.write_all(value));
    }
    ok(zip.finish()).into_inner()
}

fn workbook(override_part: Option<(&str, &str)>) -> Vec<u8> {
    let entries = VALID.into_iter().map(|(name, value)| {
        (
            name,
            override_part
                .filter(|(part, _)| *part == name)
                .map_or(value, |(_, xml)| xml)
                .as_bytes(),
        )
    });
    make_zip(entries, CompressionMethod::Stored)
}

fn read_book(bytes: Vec<u8>, limits: ReaderLimits) -> Result<Vec<Row>> {
    let mut options = XlsxReadOptions::default();
    options.limits = limits;
    let mut book = XlsxReader::new(Cursor::new(bytes), options)?;
    book.sheet(0)?.collect()
}

fn read_csv(input: &[u8], limits: ReaderLimits) -> Result<Vec<Row>> {
    let mut options = CsvReadOptions::default();
    options.limits = limits;
    CsvReader::new(input, options)?.collect()
}

fn check_limit<T: std::fmt::Debug>(result: Result<T>, expected: LimitKind, cap: u64) {
    match result {
        Err(ExcelError::LimitExceeded { kind, limit }) => assert_eq!((kind, limit), (expected, cap)),
        other => panic!("expected {expected:?} limit {cap}, got {other:?}"),
    }
}

#[test]
fn exact_reader_limit_defaults() {
    let limits = ReaderLimits::default();
    assert_eq!(limits.max_archive_bytes(), 50 * 1024 * 1024);
    assert_eq!(limits.max_zip_entries(), 1_000);
    assert_eq!(limits.max_uncompressed_entry_bytes(), 100 * 1024 * 1024);
    assert_eq!(limits.max_total_uncompressed_bytes(), 250 * 1024 * 1024);
    assert_eq!(limits.max_compression_ratio(), 100);
    assert_eq!(limits.max_rows(), 1_048_576);
    assert_eq!(limits.max_columns(), 16_384);
    assert_eq!(limits.max_cell_bytes(), 1024 * 1024);
    assert_eq!(limits.max_row_bytes(), 4 * 1024 * 1024);
    assert_eq!(limits.max_shared_strings(), 2_000_000);
    assert_eq!(limits.max_shared_strings_bytes(), 64 * 1024 * 1024);
    assert_eq!(limits.max_styles(), 65_536);
    assert_eq!(limits.max_sheets(), 256);
    assert_eq!(limits.max_xml_depth(), 64);
    assert_eq!(limits.max_materialized_bytes(), 64 * 1024 * 1024);
    assert_eq!(limits.max_materialized_cells(), 5_000_000);
}

#[test]
fn zip_archive_size_and_entry_count_are_bounded() {
    let valid = workbook(None);
    check_limit(
        read_book(
            valid.clone(),
            ReaderLimits::default().with_max_archive_bytes(valid.len() as u64 - 1),
        ),
        LimitKind::ArchiveBytes,
        valid.len() as u64 - 1,
    );
    check_limit(
        read_book(valid, ReaderLimits::default().with_max_zip_entries(4)),
        LimitKind::ZipEntries,
        4,
    );
}

#[test]
fn zip_actual_entry_and_total_bytes_are_bounded() {
    let valid = workbook(None);
    let largest = VALID.iter().map(|(_, text)| text.len()).max().unwrap_or_default() as u64;
    let total = VALID.iter().map(|(_, text)| text.len()).sum::<usize>() as u64;
    check_limit(
        read_book(
            valid.clone(),
            ReaderLimits::default().with_max_uncompressed_entry_bytes(largest - 1),
        ),
        LimitKind::UncompressedEntryBytes,
        largest - 1,
    );
    check_limit(
        read_book(
            valid.clone(),
            ReaderLimits::default().with_max_total_uncompressed_bytes(total - 1),
        ),
        LimitKind::TotalUncompressedBytes,
        total - 1,
    );
    assert_eq!(
        ok(read_book(
            valid,
            ReaderLimits::default().with_max_total_uncompressed_bytes(total)
        ))
        .len(),
        1
    );
}

#[test]
fn zip_ratio_guard_ignores_small_parts_and_stops_large_bombs() {
    let include_extra = |size| {
        let repeated = vec![b'X'; size];
        let parts = VALID
            .into_iter()
            .map(|(name, xml)| (name, xml.as_bytes()))
            .chain(std::iter::once(("extra.bin", repeated.as_slice())));
        make_zip(parts, CompressionMethod::Deflated)
    };
    assert_eq!(
        ok(read_book(include_extra(1024 * 1024), ReaderLimits::default())).len(),
        1
    );
    assert!(matches!(
        read_book(include_extra(1024 * 1024 + 1), ReaderLimits::default()),
        Err(ExcelError::ZipBomb)
    ));
}

fn set_header_size(bytes: &mut [u8], signature: &[u8], offset: usize, value: u32) {
    let position = bytes
        .windows(signature.len())
        .position(|window| window == signature)
        .unwrap_or_else(|| panic!("missing ZIP signature {signature:?}"));
    bytes[position + offset..position + offset + 4].copy_from_slice(&value.to_le_bytes());
}

#[test]
fn zip_mismatched_and_jointly_forged_lengths_fail() {
    let mut bytes = make_zip(
        VALID.into_iter().map(|(name, xml)| (name, xml.as_bytes())),
        CompressionMethod::Deflated,
    );
    set_header_size(&mut bytes, b"PK\x01\x02", 24, 1);
    assert!(matches!(
        read_book(bytes.clone(), ReaderLimits::default()),
        Err(ExcelError::Zip(_))
    ));
    set_header_size(&mut bytes, b"PK\x03\x04", 22, 1);
    assert!(read_book(bytes, ReaderLimits::default()).is_err());
}

#[test]
fn zip_entry_paths_are_checked_even_when_unused() {
    for name in [
        "../evil.xml",
        "/etc/passwd",
        "a\\b.xml",
        "D:drive.xml",
        "a/../outside.xml",
        "embedded\0name.xml",
    ] {
        let entries = VALID
            .into_iter()
            .map(|(path, xml)| (path, xml.as_bytes()))
            .chain(std::iter::once((name, b"data".as_slice())));
        let bytes = make_zip(entries, CompressionMethod::Stored);
        assert!(
            matches!(
                read_book(bytes, ReaderLimits::default()),
                Err(ExcelError::PathTraversal(_))
            ),
            "{name:?}"
        );
    }
}

#[test]
fn relationships_reject_external_and_invalid_targets() {
    for (kind, part) in [
        ("worksheet", "xl/_rels/workbook.xml.rels"),
        ("styles", "xl/_rels/workbook.xml.rels"),
        ("sharedStrings", "xl/_rels/workbook.xml.rels"),
        ("officeDocument", "_rels/.rels"),
    ] {
        for (target, mode) in [
            ("https://example.invalid/sheet.xml", r#" TargetMode="External""#),
            ("relative.xml", r#" TargetMode="External""#),
            ("../sheet.xml", ""),
            ("//evil.xml", ""),
            ("xl//worksheets/sheet1.xml", ""),
            ("/../etc/passwd", ""),
            ("/C:/sheet.xml", ""),
            ("x\\sheet.xml", ""),
            ("C:/sheet.xml", ""),
            ("%2e%2e/x.xml", ""),
            ("", ""),
        ] {
            let xml = format!(
                r#"<Relationships><Relationship Id="w1" Type="{kind}" Target="{target}"{mode}/></Relationships>"#
            );
            let bytes = if part == "_rels/.rels" {
                make_zip(
                    VALID
                        .into_iter()
                        .map(|(p, data)| (p, data.as_bytes()))
                        .chain(std::iter::once((part, xml.as_bytes()))),
                    CompressionMethod::Stored,
                )
            } else {
                workbook(Some((part, &xml)))
            };
            assert!(
                matches!(
                    read_book(bytes, ReaderLimits::default()),
                    Err(ExcelError::PathTraversal(_))
                ),
                "{kind}: {target:?}{mode}"
            );
        }
    }
}

#[test]
fn xml_dtd_and_entity_declarations_fail_for_all_workbook_parts() {
    let declarations = [
        r#"<!DOCTYPE workbook SYSTEM "file:///unavailable.xml">"#,
        r#"<!DOCTYPE workbook [<!ENTITY a "data"><!ENTITY b "&a;&a;"><!ENTITY c "&b;&b;">]>"#,
        r#"<!ENTITY unrelated "text">"#,
    ];
    for (part, xml) in VALID {
        for declaration in declarations {
            let xml = format!("{declaration}{xml}");
            let result = read_book(workbook(Some((part, &xml))), ReaderLimits::default());
            assert!(matches!(result, Err(ExcelError::UnsafeXml)), "{part}: {result:?}");
        }
    }
}

#[test]
fn xml_depth_and_individual_token_bytes_are_bounded() {
    let xml = format!("{}{}", "<n>".repeat(65), "</n>".repeat(65));
    check_limit(
        read_book(
            workbook(Some(("xl/worksheets/sheet1.xml", &xml))),
            ReaderLimits::default(),
        ),
        LimitKind::XmlDepth,
        64,
    );
    let xml = format!("<sst><si><t>{}</t></si></sst>", "x".repeat(4096));
    let limits = ReaderLimits::default().with_max_cell_bytes(512);
    check_limit(
        read_book(workbook(Some(("xl/sharedStrings.xml", &xml))), limits),
        LimitKind::CellBytes,
        512,
    );
}

#[test]
fn xml_accumulated_cell_and_row_bytes_are_bounded() {
    let xml = format!(
        "<sst><si><r><t>{}</t></r><r><t>{}</t></r></si></sst>",
        "a".repeat(350),
        "b".repeat(350)
    );
    check_limit(
        read_book(
            workbook(Some(("xl/sharedStrings.xml", &xml))),
            ReaderLimits::default().with_max_cell_bytes(512),
        ),
        LimitKind::CellBytes,
        512,
    );
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>"#;
    check_limit(
        read_book(
            workbook(Some(("xl/worksheets/sheet1.xml", xml))),
            ReaderLimits::default().with_max_row_bytes(17),
        ),
        LimitKind::RowBytes,
        17,
    );
}

#[test]
fn worksheet_sparse_coordinates_checked_before_padding() {
    let xml =
        r#"<worksheet><sheetData><row r="1"><c r="XFD1048576"><v>8</v></c></row></sheetData></worksheet>"#;
    let bytes = workbook(Some(("xl/worksheets/sheet1.xml", xml)));
    assert!(matches!(
        read_book(bytes.clone(), ReaderLimits::default()),
        Err(ExcelError::InvalidFormat(_))
    ));
    check_limit(
        read_book(bytes.clone(), ReaderLimits::default().with_max_rows(5)),
        LimitKind::Rows,
        5,
    );
    check_limit(
        read_book(bytes, ReaderLimits::default().with_max_columns(32)),
        LimitKind::Columns,
        32,
    );
    let xml = r#"<worksheet><sheetData><row r="1048576"><c r="XFD1048576"><v>8</v></c></row></sheetData></worksheet>"#;
    check_limit(
        read_book(
            workbook(Some(("xl/worksheets/sheet1.xml", xml))),
            ReaderLimits::default().with_max_rows(1_048_575),
        ),
        LimitKind::Rows,
        1_048_575,
    );
    let xml = r#"<worksheet><sheetData><row><c r="XFE1"><v>8</v></c></row></sheetData></worksheet>"#;
    check_limit(
        read_book(
            workbook(Some(("xl/worksheets/sheet1.xml", xml))),
            ReaderLimits::default(),
        ),
        LimitKind::Columns,
        16_384,
    );
}

#[test]
fn workbook_shared_strings_styles_and_sheet_counts_are_bounded() {
    let defaults = ReaderLimits::default();
    check_limit(
        read_book(workbook(None), defaults.with_max_shared_strings(0)),
        LimitKind::SharedStrings,
        0,
    );
    check_limit(
        read_book(workbook(None), defaults.with_max_shared_strings_bytes(8)),
        LimitKind::SharedStringsBytes,
        8,
    );
    check_limit(
        read_book(workbook(None), defaults.with_max_styles(0)),
        LimitKind::Styles,
        0,
    );
    check_limit(
        read_book(workbook(None), defaults.with_max_sheets(0)),
        LimitKind::Sheets,
        0,
    );
}

#[test]
fn csv_rows_columns_row_bytes_and_cell_bytes_are_bounded() {
    let defaults = ReaderLimits::default();
    check_limit(
        read_csv(b"one,two,three\n", defaults.with_max_columns(2)),
        LimitKind::Columns,
        2,
    );
    check_limit(
        read_csv(b"one\n\ntwo\n", defaults.with_max_rows(2)),
        LimitKind::Rows,
        2,
    );
    check_limit(
        read_csv(b"12345", defaults.with_max_cell_bytes(4)),
        LimitKind::CellBytes,
        4,
    );
    check_limit(
        read_csv(b"\"ab\ncd\",ef", defaults.with_max_row_bytes(8)),
        LimitKind::RowBytes,
        8,
    );
    let no_newline = b"x,".repeat(32_768);
    check_limit(
        read_csv(&no_newline, defaults.with_max_row_bytes(1024)),
        LimitKind::RowBytes,
        1024,
    );
}

#[test]
fn csv_malformed_encodings_and_nul_fail_closed() {
    for bytes in [
        b"abc\0\n".as_slice(),
        b"abc\xff\n",
        b"\xff\xfeA",
        b"\xfe\xff\xd8\x00",
    ] {
        assert!(
            matches!(
                read_csv(bytes, ReaderLimits::default()),
                Err(ExcelError::Encoding(_))
            ),
            "{bytes:?}"
        );
    }
    let bytes = [0xfe, 0xff, 0, b'A', 0, b',', 0, b'B', 0, b'\r', 0, b'\n'];
    let rows = ok(read_csv(&bytes, ReaderLimits::default()));
    assert_eq!(rows[0].cells[1].value, CellValue::String("B".into()));
}

#[test]
fn formula_csv_default_escapes_text_and_preserves_numbers() {
    let attacks = [
        "=x", "+x", "-x", "@x", "\tx", "\rx", "  =x", " \n  +x", "\n\r", " \t", "\n -x",
    ];
    for text in attacks {
        assert!(is_formula_trigger(text), "{text:?}");
    }
    for text in ["", "  ", "\n\n", "abc", "x=y", "'=x", "  A"] {
        assert!(!is_formula_trigger(text), "{text:?}");
    }
    let values = attacks
        .map(|text| CellValue::String(text.into()))
        .into_iter()
        .chain([CellValue::Int(-3), CellValue::Float(-3.5)]);
    let row = RowInput::positional(values);
    let engine = FastExcelEngine::new()
        .without_headers()
        .configure_csv(b',', b'"', "UTF-8", false);
    for escape in [true, false] {
        let bytes = ok(engine.clone().escape_formulas(escape).export_writer(
            Cursor::new(Vec::new()),
            SpreadsheetFormat::Csv,
            [row.clone()],
        ))
        .into_inner();
        let data = ok(read_csv(&bytes, ReaderLimits::default()));
        for (cell, text) in data[0].cells.iter().zip(attacks) {
            let text = if escape {
                format!("'{text}")
            } else {
                text.to_owned()
            };
            assert_eq!(cell.value, CellValue::String(text));
        }
        assert!(bytes.ends_with(b",-3,-3.5\n"));
    }
    let mut writer = ok(CsvWriter::new(Vec::new(), CsvWriteOptions::default()));
    ok(writer.write_row(&Row::from_values([CellValue::String("+x".into())])));
    assert!(ok(writer.finish()).ends_with(b"'+x\n"));
}

fn part_text(bytes: Vec<u8>, part: &str) -> String {
    let mut archive = ok(zip::ZipArchive::new(Cursor::new(bytes)));
    let mut part = ok(archive.by_name(part));
    let mut xml = String::new();
    ok(part.read_to_string(&mut xml));
    xml
}

#[test]
fn formula_xlsx_default_writes_text_and_preserves_explicit_formulas() {
    let rows = [RowInput::positional([
        Cell::from_string("=1+1", false),
        Cell::formula("2+2"),
    ])];
    let engine = FastExcelEngine::new().without_headers();
    let part = "xl/worksheets/sheet1.xml";
    for inline in [true, false] {
        let engine = engine
            .clone()
            .configure_xlsx_write_options(|options| options.should_use_inline_strings = inline);
        let bytes = ok(engine.export_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Xlsx, rows.clone()))
            .into_inner();
        let values = ok(read_book(bytes.clone(), ReaderLimits::default()));
        assert_eq!(values[0].cells[0].value, CellValue::String("=1+1".into()));
        let xml = part_text(bytes, part);
        assert_eq!(xml.matches("<f>").count(), 1);
        assert!(xml.contains("<f>2+2</f>"));
        assert!(!xml.contains("<f>1+1</f>"));
    }
    let bytes = ok(engine.escape_formulas(false).export_writer(
        Cursor::new(Vec::new()),
        SpreadsheetFormat::Xlsx,
        rows,
    ))
    .into_inner();
    assert!(part_text(bytes, part).contains("<f>1+1</f>"));
}

#[test]
fn xlsx_escaped_controls_and_cached_formula_values_roundtrip() {
    let data = Row::from_values([
        CellValue::String("_x0000_\u{0}\r\u{1}日本".into()),
        CellValue::Formula {
            formula: "=1+2".into(),
            computed: Some(Box::new(CellValue::Int(3))),
        },
    ]);
    let mut writer = XlsxWriter::new(Cursor::new(Vec::new()), XlsxWriteOptions::default());
    ok(writer.write_row(&data));
    let bytes = ok(writer.finish()).into_inner();
    let rows = ok(read_book(bytes, ReaderLimits::default()));
    assert_eq!(rows, vec![data]);
}

#[test]
fn encrypted_ole_and_ods_are_rejected() {
    let magic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
    let ods = make_zip(
        [(
            "mimetype",
            b"application/vnd.oasis.opendocument.spreadsheet".as_slice(),
        )],
        CompressionMethod::Stored,
    );
    assert!(matches!(
        read_book(magic.to_vec(), ReaderLimits::default()),
        Err(ExcelError::UnsupportedFeature(_))
    ));
    assert!(matches!(
        read_book(ods.clone(), ReaderLimits::default()),
        Err(ExcelError::UnsupportedFeature(_))
    ));
    assert!(matches!(
        detect_format_from_path(Path::new("x.ODS")),
        Err(ExcelError::UnsupportedFeature(_))
    ));
    for (bytes, extension, mime) in [
        (magic.as_slice(), Some("xlsx"), None),
        (ods.as_slice(), None, None),
        (b"csv".as_slice(), Some("ods"), None),
        (
            b"csv".as_slice(),
            None,
            Some("application/vnd.oasis.opendocument.spreadsheet"),
        ),
    ] {
        assert!(matches!(
            detect_format_from_hints(&mut Cursor::new(bytes), extension, mime),
            Err(ExcelError::UnsupportedFeature(_))
        ));
    }
}

#[test]
fn column_coordinates_are_one_based_and_overflow_checked() {
    for (reference, expected) in [("A", 1), ("H", 8), ("AA", 27), ("8", 8), ("XFD", 16_384)] {
        assert_eq!(ok(column_ref_to_index(reference, 16_384)), expected);
    }
    assert_eq!(ok(column_index_to_letters(16_384)), "XFD");
    for reference in [
        "",
        "0",
        "A1",
        "XFE",
        "999999999999999999999",
        "ZZZZZZZZZZZZZZZZZZZZ",
        "Å",
    ] {
        assert!(column_ref_to_index(reference, 16_384).is_err());
    }
}

#[cfg(unix)]
#[test]
fn regular_file_guard_rejects_fifo_directory_socket_and_symlink() {
    use std::{
        os::unix::{fs::symlink, net::UnixListener},
        process::Command,
    };

    let dir = ok(tempfile::tempdir());
    let fifo = dir.path().join("pipe");
    assert!(ok(Command::new("mkfifo").arg(&fifo).status()).success());
    let socket = dir.path().join("socket");
    let _listener = ok(UnixListener::bind(&socket));
    let normal = dir.path().join("regular");
    ok(std::fs::write(&normal, "data"));
    let link = dir.path().join("link");
    ok(symlink(&normal, &link));
    for path in [
        dir.path(),
        fifo.as_path(),
        socket.as_path(),
        Path::new("/dev/null"),
    ] {
        assert!(open_regular_file(path, true).is_err(), "{path:?}");
    }
    assert!(open_regular_file(&link, true).is_err());
    assert!(open_regular_file(&link, false).is_ok());
    assert!(open_regular_file(&normal, true).is_ok());
}

#[test]
fn download_filename_rejects_header_controls_and_path_components() {
    use laravel_rust_excel_core::fs_guard::sanitize_download_filename;

    assert_eq!(
        sanitize_download_filename("../reports/quo\"ted\r\n.xlsx"),
        "quoted.xlsx"
    );
    assert_eq!(
        sanitize_download_filename("folder\\report\u{0}.csv"),
        "report.csv"
    );
    assert_eq!(sanitize_download_filename("folder\\../"), "spreadsheet");
    assert_eq!(sanitize_download_filename(".."), "spreadsheet");
}

#[test]
fn even_unreferenced_xml_parts_cannot_declare_entities() {
    for name in [
        "docProps/core.xml",
        "unreferenced.xml",
        "unreferenced.XML",
        "unreferenced.ReLs",
        "xl/worksheets/_rels/sheet1.xml.rels",
    ] {
        let dirty = br#"<!DOCTYPE n [<!ENTITY x "data">]><n/>"#;
        let entries = VALID
            .into_iter()
            .map(|(name, xml)| (name, xml.as_bytes()))
            .chain(std::iter::once((name, dirty.as_slice())));
        let result = read_book(
            make_zip(entries, CompressionMethod::Stored),
            ReaderLimits::default(),
        );
        assert!(matches!(result, Err(ExcelError::UnsafeXml)), "{name}: {result:?}");
    }
}

#[path = "../../../fuzz/src/lib.rs"]
mod fuzz_inputs;

#[test]
fn fuzz_corpus_seeds_do_not_panic() {
    let corpus = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../fuzz/corpus");
    for target in ok(std::fs::read_dir(corpus)) {
        let target = ok(target);
        let parse = match target.file_name().to_str() {
            Some("parse_xlsx") => fuzz_inputs::parse_xlsx,
            Some("parse_csv") => fuzz_inputs::parse_csv,
            Some("parse_helpers") => fuzz_inputs::parse_helpers,
            other => panic!("missing parser for corpus {other:?}"),
        };
        let mut count = 0;
        for seed in ok(std::fs::read_dir(target.path())) {
            parse(&ok(std::fs::read(ok(seed).path())));
            count += 1;
        }
        assert!(count > 0, "empty corpus: {}", target.path().display());
    }
}

#[test]
fn materialized_budgets_include_shared_headers_padded_rows_and_all_sheets() {
    let width = 32;
    let count = 12;
    let headers: Vec<_> = (0..width)
        .map(|i| format!("column {i} {}", "x".repeat(32)))
        .collect();
    let csv = format!("{}\n{}", headers.join(","), "1\n".repeat(count));
    let rows = || {
        std::iter::once(RowInput::positional(
            headers.iter().cloned().map(CellValue::String),
        ))
        .chain(std::iter::repeat_n(
            RowInput::positional([CellValue::Int(1)]),
            count,
        ))
    };
    let engine = FastExcelEngine::new();
    let writer = FastExcelEngine::new().without_headers();
    let xlsx = ok(writer.export_sheets_writer(
        Cursor::new(Vec::new()),
        SpreadsheetFormat::Xlsx,
        [
            ExportSheet::named("First", rows()),
            ExportSheet::named("Second", rows()),
        ],
    ))
    .into_inner();

    for bytes in [csv.as_bytes(), &xlsx] {
        let import = |limits| {
            engine
                .clone()
                .limits(limits)
                .import_reader(Cursor::new(bytes), None, None)
        };
        let imported = ok(import(ReaderLimits::default()));
        assert_eq!(imported.len(), count);
        assert_eq!(imported[0].len(), width);
        assert!(!imported[0].is_empty());
        assert_eq!(imported[0].values().last(), Some(&CellValue::Empty));
        let first = imported[0].keys().next().unwrap_or_default();
        let second = imported[1].keys().next().unwrap_or_default();
        assert_eq!(first, headers[0]);
        assert!(std::ptr::eq(first, second));

        check_limit(
            import(ReaderLimits::default().with_max_materialized_bytes(5_000)),
            LimitKind::MaxMaterializedBytes,
            5_000,
        );
        check_limit(
            import(ReaderLimits::default().with_max_materialized_cells(100)),
            LimitKind::MaxMaterializedCells,
            100,
        );
    }

    let import_book = |limits| {
        engine
            .clone()
            .limits(limits)
            .import_sheets_reader(Cursor::new(&xlsx), None, None)
    };
    let cell_cap = (width * (count + 1)) as u64;
    let limits = ReaderLimits::default().with_max_materialized_cells(cell_cap);
    assert_eq!(
        ok(engine
            .clone()
            .limits(limits)
            .import_reader(Cursor::new(&xlsx), None, None))
        .len(),
        count
    );
    check_limit(import_book(limits), LimitKind::MaxMaterializedCells, cell_cap);

    let byte_cap = 28_000;
    let limits = ReaderLimits::default().with_max_materialized_bytes(byte_cap);
    let single =
        ok(writer.export_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Xlsx, rows())).into_inner();
    assert_eq!(
        ok(engine
            .clone()
            .limits(limits)
            .import_sheets_reader(Cursor::new(single), None, None))
        .len(),
        1
    );
    check_limit(import_book(limits), LimitKind::MaxMaterializedBytes, byte_cap);
}

#[test]
fn materialized_budget_covers_transpose_and_leaves_lazy_import_streaming() {
    let bytes = b"A,B,C\n1\n2\n";
    let engine = FastExcelEngine::new().limits(ReaderLimits::default().with_max_materialized_cells(9));
    assert_eq!(ok(engine.import_reader(Cursor::new(bytes), None, None)).len(), 2);
    check_limit(
        engine
            .clone()
            .transpose()
            .import_reader(Cursor::new(bytes), None, None),
        LimitKind::MaxMaterializedCells,
        9,
    );
    let engine = engine.limits(ReaderLimits::default().with_max_materialized_cells(1));
    check_limit(
        engine.import_reader_with(Cursor::new(bytes), None, None, Some),
        LimitKind::MaxMaterializedCells,
        1,
    );
    assert_eq!(
        ok(engine.import_lazy_reader(Cursor::new(bytes), None, None)).count(),
        2
    );
}

#[test]
fn zip_precheck_rejects_trailing_data_and_over_limit_directory_candidates() {
    let valid = workbook(None);
    let mut trailing = valid.clone();
    trailing.extend_from_slice(b"trailing");
    assert!(matches!(
        read_book(trailing, ReaderLimits::default()),
        Err(ExcelError::InvalidFormat(_))
    ));

    let mut ambiguous = valid.clone();
    ambiguous.extend_from_slice(&valid[valid.len() - 22..]);
    assert!(matches!(
        read_book(ambiguous, ReaderLimits::default()),
        Err(ExcelError::InvalidFormat(_))
    ));

    let mut commented = valid.clone();
    let len = commented.len();
    commented[len - 2..].copy_from_slice(&7_u16.to_le_bytes());
    commented.extend_from_slice(b"comment");
    assert_eq!(ok(read_book(commented, ReaderLimits::default())).len(), 1);

    // A second candidate ending at EOF cannot hide a prior oversized directory.
    // The broken central header also proves the quota trips before parsing that directory.
    let mut forged = valid.clone();
    set_header_size(&mut forged, b"PK\x01\x02", 24, 1);
    let footer = forged.len() - 22;
    forged[footer + 8..footer + 12].copy_from_slice(&[50, 0, 50, 0]);
    forged.extend_from_slice(&valid[footer..]);
    check_limit(
        read_book(forged.clone(), ReaderLimits::default().with_max_zip_entries(10)),
        LimitKind::ZipEntries,
        10,
    );
    let sniff = FastExcelEngine::new().limits(ReaderLimits::default().with_max_zip_entries(10));
    check_limit(
        sniff.import_reader(Cursor::new(forged), None, None),
        LimitKind::ZipEntries,
        10,
    );

    // Boundary check covering zip 9.9.0's 65,572-byte search window (> 65,558 bytes from EOF).
    let mut padded_boundary = valid.clone();
    set_header_size(&mut padded_boundary, b"PK\x01\x02", 24, 1);
    let boundary_footer = padded_boundary.len() - 22;
    padded_boundary[boundary_footer + 8..boundary_footer + 12].copy_from_slice(&[50, 0, 50, 0]);
    padded_boundary.extend(std::iter::repeat_n(0_u8, 65_542));
    padded_boundary.extend_from_slice(&valid[footer..]);
    check_limit(
        read_book(
            padded_boundary.clone(),
            ReaderLimits::default().with_max_zip_entries(10),
        ),
        LimitKind::ZipEntries,
        10,
    );
    check_limit(
        sniff.import_reader(Cursor::new(padded_boundary), None, None),
        LimitKind::ZipEntries,
        10,
    );
}

#[test]
fn zip64_precheck_checks_the_locator_entry_count() {
    let mut bytes = workbook(None);
    let footer_offset = bytes.len() - 22;
    let mut footer = bytes.split_off(footer_offset);
    let size = u32::from_le_bytes(ok(footer[12..16].try_into()));
    let start = u32::from_le_bytes(ok(footer[16..20].try_into()));
    bytes.extend_from_slice(b"PK\x06\x06");
    bytes.extend_from_slice(&44_u64.to_le_bytes());
    bytes.extend_from_slice(&[45, 0, 45, 0]);
    bytes.extend_from_slice(&[0; 8]);
    let counts = bytes.len();
    for field in [5, 5, u64::from(size), u64::from(start)] {
        bytes.extend_from_slice(&field.to_le_bytes());
    }
    bytes.extend_from_slice(b"PK\x06\x07");
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.extend_from_slice(&(footer_offset as u64).to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    footer[8..20].fill(0xff);
    bytes.extend_from_slice(&footer);
    assert_eq!(ok(read_book(bytes.clone(), ReaderLimits::default())).len(), 1);

    bytes[counts..counts + 8].copy_from_slice(&50_u64.to_le_bytes());
    bytes[counts + 8..counts + 16].copy_from_slice(&50_u64.to_le_bytes());
    check_limit(
        read_book(bytes, ReaderLimits::default().with_max_zip_entries(10)),
        LimitKind::ZipEntries,
        10,
    );
}

#[test]
fn duplicate_resolved_worksheet_targets_are_rejected_on_open() {
    let aliases = RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="alias" Type="worksheet" Target="/xl/worksheets/./sheet1.xml"/></Relationships>"#,
    );
    for id in ["w1", "alias"] {
        let xml = WORKBOOK.replace(
            "</sheets>",
            &format!(r#"<sheet name="Second" r:id="{id}"/></sheets>"#),
        );
        let entries = VALID.into_iter().map(|(name, data)| {
            let data = match name {
                "xl/workbook.xml" => &xml,
                "xl/_rels/workbook.xml.rels" => &aliases,
                _ => data,
            };
            (name, data.as_bytes())
        });
        let result = XlsxReader::new(
            Cursor::new(make_zip(entries, CompressionMethod::Stored)),
            XlsxReadOptions::default(),
        );
        assert!(
            matches!(result, Err(ExcelError::InvalidFormat(message)) if message == "duplicate worksheet target")
        );
    }
}

#[test]
fn staging_limit_is_cumulative_and_fails_during_row_writing() {
    let mut options = XlsxWriteOptions::default();
    options.max_staging_bytes = Some(100);
    let mut writer = XlsxWriter::new(Cursor::new(Vec::new()), options);
    let row = Row::from_values([CellValue::String("small".into())]);
    ok(writer.write_row(&row));
    ok(writer.start_sheet(SheetMetadata::new("Second")));
    check_limit(writer.write_row(&row), LimitKind::TotalUncompressedBytes, 100);
    check_limit(writer.write_row(&row), LimitKind::TotalUncompressedBytes, 100);
    check_limit(writer.finish(), LimitKind::TotalUncompressedBytes, 100);
}

#[test]
fn formula_csv_protects_bom_prefixed_headers_and_data_with_or_without_writer_bom() {
    let triggers = [
        "\u{FEFF}=1+1",
        " \u{FEFF} +1+1",
        "\u{FEFF}\u{FEFF}\t=1+1",
        "\u{FEFF}\r",
        "\u{FEFF}\n@x",
        "\x0C=1+1",
        "\u{FEFF}\x0C+1+1",
    ];
    for bom in [false, true] {
        let engine = FastExcelEngine::new().configure_csv(b',', b'"', "UTF-8", bom);
        for trigger in triggers {
            let escaped = CellValue::String(format!("'{trigger}"));
            let input = RowInput::named([(trigger, Cell::new(CellValue::String(trigger.into())))]);
            let rows = ok(engine.export_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Csv, [input]))
                .into_inner();
            assert_eq!(rows.starts_with(b"\xef\xbb\xbf"), bom);
            for row in ok(read_csv(&rows, ReaderLimits::default())) {
                assert_eq!(row.cells[0].value, escaped);
            }
            let input = RowInput::positional([
                Cell::new(CellValue::String(trigger.into())),
                Cell::formula("=1+1"),
            ]);
            let rows = ok(engine.clone().transpose().without_headers().export_writer(
                Cursor::new(Vec::new()),
                SpreadsheetFormat::Csv,
                [input],
            ))
            .into_inner();
            assert_eq!(rows.starts_with(b"\xef\xbb\xbf"), bom);
            let rows = ok(read_csv(&rows, ReaderLimits::default()));
            assert_eq!(rows[0].cells[0].value, escaped);
            assert_eq!(rows[1].cells[0].value, CellValue::String("'=1+1".into()));
        }
    }
    assert!(!is_formula_trigger("\u{FEFF} ordinary"));
}

#[test]
fn custom_number_format_codes_have_a_dedicated_length_cap() {
    let code = "y".repeat(1025);
    let styles = format!(
        r#"<styleSheet><numFmts><numFmt numFmtId="164" formatCode="{code}"/></numFmts><cellXfs><xf numFmtId="164"/></cellXfs></styleSheet>"#
    );
    check_limit(
        read_book(
            workbook(Some(("xl/styles.xml", &styles))),
            ReaderLimits::default(),
        ),
        LimitKind::CellBytes,
        1024,
    );
}
