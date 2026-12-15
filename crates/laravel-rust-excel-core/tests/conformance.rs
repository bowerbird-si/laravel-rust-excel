//! PHP fixture comparisons for OpenSpout and FastExcel.

use std::{fs, io::Cursor, path::PathBuf};

use base64::{Engine as _, engine::general_purpose::STANDARD};
use laravel_rust_excel_core::{
    Cell, CellValue, ColumnFormat, ExcelDateTime, ExcelDuration, ExportSheet, FastExcelEngine, NamedRow, Row,
    RowInput, SpreadsheetFormat,
    csv::{CsvReadOptions, CsvReader, CsvWriteOptions, CsvWriter},
    style::{BorderName, BorderStyle, BorderWidth, CellAlignment, CellVerticalAlignment, Color, Style},
    xlsx::{
        ColumnSpec, SheetMetadata, XlsxReadOptions, XlsxReader, XlsxWriteOptions, XlsxWriter, date,
        validate_sheet_name,
    },
};
use serde_json::{Value, json};

const XLSX: &str = include_str!("../../../conformance/fixtures/openspout-xlsx.json");
const CSV: &str = include_str!("../../../conformance/fixtures/openspout-csv.json");
const EXPORT: &str = include_str!("../../../conformance/fixtures/fastexcel-export.json");
const IMPORT: &str = include_str!("../../../conformance/fixtures/fastexcel-import.json");
const MANIFEST: &str = include_str!("../../../conformance/fixtures/manifest.json");

struct Case {
    id: &'static str,
    data: Value,
}

impl Case {
    fn new(source: &str, id: &'static str) -> Self {
        let data = serde_json::from_str::<Value>(source).unwrap_or_else(|error| panic!("{id}: {error}"));
        let data = data["cases"]
            .as_array()
            .and_then(|cases| cases.iter().find(|case| case["id"] == id))
            .unwrap_or_else(|| panic!("{id}: missing fixture"));
        Self {
            id,
            data: data.clone(),
        }
    }

    fn ok<T, E: std::fmt::Debug>(&self, result: Result<T, E>) -> T {
        result.unwrap_or_else(|error| panic!("{}: {error:?}", self.id))
    }

    fn list<'a>(&self, value: &'a Value) -> &'a [Value] {
        value
            .as_array()
            .unwrap_or_else(|| panic!("{}: expected array, got {value}", self.id))
    }

    fn text<'a>(&self, value: &'a Value) -> &'a str {
        value
            .as_str()
            .unwrap_or_else(|| panic!("{}: expected text, got {value}", self.id))
    }

    fn file(&self, key: &str) -> Vec<u8> {
        self.read_bytes(self.text(&self.data[key]))
    }

    fn read_bytes(&self, filename: &str) -> Vec<u8> {
        self.ok(fs::read(
            PathBuf::from(env!("CARGO_MANIFEST_DIR"))
                .join("../../conformance/fixtures")
                .join(filename),
        ))
    }

    fn base64(&self, value: &Value) -> Vec<u8> {
        self.ok(STANDARD.decode(self.text(value)))
    }

    fn eq<T: std::fmt::Debug + PartialEq>(&self, actual: T, expected: T) {
        assert_eq!(actual, expected, "{}", self.id);
    }
}

fn scalar(value: &CellValue) -> Value {
    match value {
        CellValue::Empty => Value::Null,
        CellValue::String(text) | CellValue::Error(text) => json!(text),
        CellValue::Int(n) => json!(n),
        CellValue::Float(n) => json!(n),
        CellValue::Bool(b) => json!(b),
        CellValue::DateTime(value) => json!(value.to_iso8601()),
        CellValue::DateInterval(value) => json!(value.to_iso8601()),
        CellValue::Formula { formula, .. } => json!(formula),
        _ => Value::Null,
    }
}

fn tagged(value: &CellValue) -> Value {
    let kind = match value {
        CellValue::Empty => "empty",
        CellValue::String(_) => "string",
        CellValue::Int(_) => "int",
        CellValue::Float(_) => "float",
        CellValue::Bool(_) => "bool",
        CellValue::DateTime(_) => "datetime",
        CellValue::DateInterval(_) => "dateinterval",
        CellValue::Error(_) => "error",
        CellValue::Formula { formula, computed } => {
            return json!({"type": "formula", "formula": formula, "computed": computed.as_deref().map(scalar)});
        }
        _ => "unknown",
    };
    json!({"type": kind, "value": scalar(value)})
}

fn rows_json(rows: &[Row]) -> Value {
    Value::Array(rows.iter().enumerate().map(|(index, row)| {
        json!({"row_num": index + 1, "cells": row.cells.iter().map(|cell| tagged(&cell.value)).collect::<Vec<_>>()})
    }).collect())
}

fn row_object(row: &NamedRow) -> Value {
    Value::Object(
        row.iter()
            .map(|(key, value)| (key.to_owned(), scalar(value)))
            .collect(),
    )
}

fn imported(rows: &[NamedRow]) -> Value {
    Value::Array(rows.iter().map(row_object).collect())
}

fn positional(rows: &[NamedRow]) -> Value {
    Value::Array(
        rows.iter()
            .map(|row| Value::Array(row.iter().map(|(_, value)| scalar(value)).collect()))
            .collect(),
    )
}

fn from_json(case: &Case, value: &Value) -> CellValue {
    if let Some(s) = value.as_str() {
        CellValue::String(s.into())
    } else if let Some(n) = value.as_i64() {
        CellValue::Int(n)
    } else if let Some(n) = value.as_f64() {
        CellValue::Float(n)
    } else if let Some(b) = value.as_bool() {
        CellValue::Bool(b)
    } else if value.is_null() {
        CellValue::Empty
    } else {
        panic!("{}: unexpected scalar {value}", case.id)
    }
}

fn input(case: &Case, columns: &[&str]) -> Vec<RowInput> {
    case.list(&case.data["input"])
        .iter()
        .map(|row| named(columns.iter().map(|&k| (k, from_json(case, &row[k])))))
        .collect()
}

fn named<'a>(fields: impl IntoIterator<Item = (&'a str, CellValue)>) -> RowInput {
    RowInput::named(fields)
}
fn s(value: &str) -> CellValue {
    CellValue::String(value.into())
}
fn n(value: i64) -> CellValue {
    CellValue::Int(value)
}

struct Book {
    sheets: Vec<(SheetMetadata, Vec<Row>)>,
    options: XlsxWriteOptions,
}

fn book(case: &Case, bytes: Vec<u8>, options: XlsxReadOptions) -> Book {
    let mut reader = case.ok(XlsxReader::new(Cursor::new(bytes), options));
    let sheets = (0..reader.sheets().len())
        .map(|index| {
            let sheet = case.ok(reader.sheet(index));
            let metadata = sheet.metadata().clone();
            (
                metadata,
                case.ok(sheet.collect::<laravel_rust_excel_core::Result<Vec<_>>>()),
            )
        })
        .collect();
    let mut options = XlsxWriteOptions::default();
    options.date_1904 = reader.date_1904();
    options.properties = reader.properties().clone();
    options.should_use_inline_strings = !reader.has_shared_strings();
    Book { sheets, options }
}

fn write_book(case: &Case, book: &Book) -> Vec<u8> {
    let mut writer = XlsxWriter::new(Cursor::new(Vec::new()), book.options.clone());
    for (metadata, rows) in &book.sheets {
        case.ok(writer.start_sheet(metadata.clone()));
        for row in rows {
            case.ok(writer.write_row(row));
        }
    }
    case.ok(writer.finish()).into_inner()
}

fn check_sheets(case: &Case, book: &Book, expected: &Value) {
    case.eq(book.sheets.len(), case.list(expected).len());
    for (index, ((metadata, rows), expected)) in book.sheets.iter().zip(case.list(expected)).enumerate() {
        case.eq(json!(index), expected["index"].clone());
        case.eq(metadata.name.as_str(), case.text(&expected["name"]));
        case.eq(rows_json(rows), expected["rows"].clone());
        if let Some(active) = expected["is_active"].as_bool() {
            case.eq(metadata.active, active);
        }
        if let Some(visible) = expected["is_visible"].as_bool() {
            case.eq(metadata.visible, visible);
        }
        if expected["merge_cells"].is_array() {
            case.eq(
                json!(
                    metadata
                        .merge_cells
                        .iter()
                        .map(|range| &range.0)
                        .collect::<Vec<_>>()
                ),
                expected["merge_cells"].clone(),
            );
        }
    }
}

fn check_metadata(case: &Case, book: &Book, expected: &Value, check_shared: bool) {
    case.eq(book.sheets.len(), case.list(&expected["sheets"]).len());
    for ((sheet, _), expected) in book.sheets.iter().zip(case.list(&expected["sheets"])) {
        case.eq(sheet.name.as_str(), case.text(&expected["name"]));
        case.eq(json!(sheet.visible), expected["visible"].clone());
        let columns = sheet
            .columns
            .iter()
            .map(|column| {
                let mut object = json!({"min": column.min, "max": column.max});
                if let Some(width) = column.width {
                    object["width"] = if width.fract() == 0.0 {
                        json!(width as i64)
                    } else {
                        json!(width)
                    };
                }
                if column.hidden {
                    object["hidden"] = json!(true);
                }
                if column.collapsed {
                    object["collapsed"] = json!(true);
                }
                if column.outline_level != 0 {
                    object["outline_level"] = json!(column.outline_level);
                }
                object
            })
            .collect::<Vec<_>>();
        case.eq(json!(columns), expected["cols"].clone());
        case.eq(
            json!(sheet.merge_cells.iter().map(|range| &range.0).collect::<Vec<_>>()),
            expected["merge_cells"].clone(),
        );
        case.eq(
            json!(sheet.auto_filter.as_ref().map(|range| &range.0)),
            expected["auto_filter"].clone(),
        );
        case.eq(json!(sheet.view.right_to_left), expected["right_to_left"].clone());
        case.eq(
            json!(sheet.view.show_grid_lines),
            expected["show_grid_lines"].clone(),
        );
        case.eq(json!(sheet.view.freeze_row), expected["freeze_row"].clone());
        case.eq(json!(sheet.view.freeze_col), expected["freeze_col"].clone());
    }
    let props = &book.options.properties;
    let properties = [
        ("title", &props.title),
        ("subject", &props.subject),
        ("creator", &props.creator),
        ("keywords", &props.keywords),
        ("description", &props.description),
        ("category", &props.category),
        ("lastModifiedBy", &props.last_modified_by),
    ]
    .into_iter()
    .filter_map(|(key, value)| value.as_ref().map(|s| (key.to_owned(), json!(s))))
    .collect::<serde_json::Map<_, _>>();
    case.eq(
        if properties.is_empty() {
            json!([])
        } else {
            Value::Object(properties)
        },
        expected["properties"].clone(),
    );
    if check_shared {
        case.eq(
            json!(!book.options.should_use_inline_strings),
            expected["has_shared_strings"].clone(),
        );
    }
}

fn open_opts() -> XlsxReadOptions {
    let mut opts = XlsxReadOptions::default();
    opts.should_load_merge_cells = true;
    opts
}

fn read_check_roundtrip(case: &Case, key: &str, opts: XlsxReadOptions) -> Book {
    let php = book(case, case.file("file"), opts.clone());
    check_sheets(case, &php, &case.data[key]);
    let rust = book(case, write_book(case, &php), opts);
    check_sheets(case, &rust, &case.data[key]);
    if case.data["metadata"].is_object() {
        check_metadata(case, &php, &case.data["metadata"], true);
        check_metadata(case, &rust, &case.data["metadata"], true);
    }
    php
}

#[test]
fn xlsx_cell_types_and_literal_formulas() {
    let case = Case::new(XLSX, "xlsx-cell-types-basic");
    let php = book(&case, case.file("file"), open_opts());
    let mut expectations = case.data["sheets"].clone();
    // OpenSpout coerces this inline cell on read. OOXML marks it as literal text.
    expectations[0]["rows"][2]["cells"][0] = json!({"type":"string","value":"=1+1"});
    check_sheets(&case, &php, &expectations);
    check_metadata(&case, &php, &case.data["metadata"], true);
    let rust = book(&case, write_book(&case, &php), open_opts());
    check_sheets(&case, &rust, &expectations);
    check_metadata(&case, &rust, &case.data["metadata"], true);
}

#[test]
fn xlsx_package_root_relationships() {
    read_check_roundtrip(&Case::new(XLSX, "xlsx-package-root-rels"), "sheets", open_opts());
}

#[test]
fn xlsx_shared_strings() {
    read_check_roundtrip(&Case::new(XLSX, "xlsx-shared-strings"), "sheets", open_opts());
}

#[test]
fn xlsx_dates_1900_and_formatting() {
    let case = Case::new(XLSX, "xlsx-dates-1900");
    let php = book(&case, case.file("file"), open_opts());
    check_sheets(&case, &php, &case.data["sheets"]);
    let mut opts = open_opts();
    opts.should_format_dates = true;
    check_sheets(
        &case,
        &book(&case, case.file("file"), opts.clone()),
        &case.data["sheets_formatted"],
    );
    case.eq(
        case.ok(date::datetime_to_serial(
            case.ok(date::parse_iso_date("1900-02-28")),
            false,
        )),
        59.0,
    );
    case.eq(
        case.ok(date::datetime_to_serial(
            case.ok(date::parse_iso_date("1900-03-01")),
            false,
        )),
        61.0,
    );
    // The OpenSpout 1900 reader's epoch yields dates one day earlier before March 1.
    let mut repaired = php;
    repaired.sheets[0].1[3].cells[1].value = CellValue::DateTime(case.ok(date::parse_iso_date("1900-02-28")));
    let bytes = write_book(&case, &repaired);
    check_sheets(
        &case,
        &book(&case, bytes.clone(), open_opts()),
        &case.data["sheets"],
    );
    check_sheets(&case, &book(&case, bytes, opts), &case.data["sheets_formatted"]);
}

#[test]
fn xlsx_dates_1904() {
    let case = Case::new(XLSX, "xlsx-dates-1904");
    let php = read_check_roundtrip(&case, "sheets", open_opts());
    case.eq(php.options.date_1904, true);
}

#[test]
fn xlsx_date_intervals() {
    read_check_roundtrip(&Case::new(XLSX, "xlsx-date-intervals"), "sheets", open_opts());
}

#[test]
fn xlsx_styles_and_colors() {
    let case = Case::new(XLSX, "xlsx-styles-full");
    let php = read_check_roundtrip(&case, "sheets", open_opts());
    case.eq(
        json!(Color::rgb(30, 64, 175).to_string()),
        case.data["color_helpers"]["rgb_1e40af"].clone(),
    );
    case.eq(
        json!(Color::to_argb(Color::YELLOW)),
        case.data["color_helpers"]["argb_yellow"].clone(),
    );
    let style = |sheet: &Book, row: usize, col: usize| {
        sheet.sheets[0].1[row].cells[col]
            .style
            .clone()
            .unwrap_or_else(|| panic!("{}: missing style", case.id))
    };
    let header = style(&php, 0, 0);
    case.eq(header.font_bold, Some(true));
    case.eq(header.font_italic, Some(true));
    case.eq(header.font_underline, Some(true));
    case.eq(header.font_size, Some(14));
    case.eq(header.font_name.as_deref(), Some("Georgia"));
    case.eq(header.font_color, Some(Color::rgb(30, 64, 175)));
    case.eq(header.background_color, Some(Color::YELLOW));
    case.eq(header.alignment, Some(CellAlignment::Center));
    case.eq(header.vertical_alignment, Some(CellVerticalAlignment::Center));
    case.eq(header.wrap_text, Some(true));
    let border = header
        .border
        .as_ref()
        .unwrap_or_else(|| panic!("{}: missing border", case.id));
    case.eq(border.parts()[0].name, BorderName::Top);
    case.eq(border.parts()[0].style, BorderStyle::Dashed);
    case.eq(border.parts()[1].width, BorderWidth::Thick);
    let number = style(&php, 1, 1);
    case.eq(number.format.as_deref(), Some("#,##0.00"));
    case.eq(number.font_strikethrough, Some(true));
    case.eq(number.shrink_to_fit, Some(true));
    case.eq(number.text_rotation, Some(45));
    let rust = book(&case, write_book(&case, &php), open_opts());
    case.eq(style(&rust, 0, 0), header);
    case.eq(style(&rust, 1, 1), number);
}

#[test]
fn xlsx_multi_sheet_and_name_validation() {
    let case = Case::new(XLSX, "xlsx-multi-sheet");
    read_check_roundtrip(&case, "sheets", open_opts());
    for invalid in case.list(&case.data["invalid_sheet_names"]) {
        case.eq(
            json!(validate_sheet_name(case.text(&invalid["name"]), &["Summary".into()]).is_err()),
            invalid["rejected"].clone(),
        );
    }
}

#[test]
fn xlsx_layout_and_metadata() {
    let case = Case::new(XLSX, "xlsx-layout-and-metadata");
    let php = read_check_roundtrip(&case, "sheets_with_merges", open_opts());
    case.eq(php.sheets[0].0.view.zoom, Some(100));
    let without_merges = book(&case, case.file("file"), XlsxReadOptions::default());
    case.eq(without_merges.sheets[0].0.merge_cells.len(), 0);
}

#[test]
fn xlsx_sparse_and_empty_rows() {
    let case = Case::new(XLSX, "xlsx-sparse-empty-rows");
    read_check_roundtrip(&case, "sheets_skip_empty", open_opts());
    let mut opts = open_opts();
    opts.should_preserve_empty_rows = true;
    read_check_roundtrip(&case, "sheets_preserve_empty", opts);
}

#[test]
fn xlsx_phonetic_errors_and_iso_dates() {
    read_check_roundtrip(
        &Case::new(XLSX, "xlsx-phonetic-error-isodate"),
        "sheets",
        open_opts(),
    );
}

fn csv_rows(case: &Case, bytes: Vec<u8>, options: CsvReadOptions) -> Vec<Row> {
    case.ok(case
        .ok(CsvReader::new(Cursor::new(bytes), options))
        .collect::<laravel_rust_excel_core::Result<Vec<_>>>())
}

fn csv_roundtrip(
    case: &Case,
    bytes: Vec<u8>,
    input: CsvReadOptions,
    mut output: CsvWriteOptions,
    expected: &Value,
) {
    let rows = csv_rows(case, bytes, input.clone());
    case.eq(rows_json(&rows), expected.clone());
    output.escape_formulas = false;
    let mut writer = case.ok(CsvWriter::new(Vec::new(), output));
    for row in &rows {
        case.ok(writer.write_row(row));
    }
    let mut input = input;
    input.encoding = "UTF-8".into();
    let rows = csv_rows(case, case.ok(writer.finish()), input);
    case.eq(rows_json(&rows), expected.clone());
}

#[test]
fn csv_bom_and_rfc4180_quoting() {
    let case = Case::new(CSV, "csv-basic-bom-quoting");
    csv_roundtrip(
        &case,
        case.base64(&case.data["raw_base64"]),
        CsvReadOptions::default(),
        CsvWriteOptions::default(),
        &case.data["rows"],
    );
}

#[test]
fn csv_typed_cells() {
    let case = Case::new(CSV, "csv-typed-cells");
    let date = ExcelDateTime::from_ymd_hms(2026, 3, 15, 14, 30, 45)
        .unwrap_or_else(|| panic!("{}: invalid fixture date", case.id));
    let mut options = CsvWriteOptions::default();
    options.should_add_bom = false;
    options.escape_formulas = false;
    let mut writer = case.ok(CsvWriter::new(Vec::new(), options));
    case.ok(writer.write_row(&Row::from_values(
        ["BoolT", "BoolF", "DateTime", "Duration"].map(|s| CellValue::String(s.into())),
    )));
    case.ok(writer.write_row(&Row::from_values([
        CellValue::Bool(true),
        CellValue::Bool(false),
        CellValue::DateTime(date),
        CellValue::DateInterval(ExcelDuration::from_seconds(9_015)),
    ])));
    let bytes = case.ok(writer.finish());
    case.eq(bytes.clone(), case.base64(&case.data["raw_base64"]));
    case.eq(
        rows_json(&csv_rows(&case, bytes, CsvReadOptions::default())),
        case.data["rows"].clone(),
    );
}

#[test]
fn csv_custom_delimiter_enclosure_and_eol() {
    let case = Case::new(CSV, "csv-custom-delimiter-enclosure");
    let mut reader = CsvReadOptions::default();
    reader.delimiter = b';';
    reader.enclosure = b'#';
    let mut writer = CsvWriteOptions::default();
    writer.delimiter = b';';
    writer.enclosure = b'#';
    writer.should_add_bom = false;
    writer.eol = "\r\n".into();
    csv_roundtrip(
        &case,
        case.base64(&case.data["raw_base64"]),
        reader,
        writer,
        &case.data["rows"],
    );
}

#[test]
fn csv_encodings() {
    let case = Case::new(CSV, "csv-encodings");
    for label in ["UTF-16LE", "ISO-8859-1", "GBK"] {
        let sample = &case.data["samples"][label];
        let mut options = CsvReadOptions::default();
        options.encoding = label.into();
        let mut rows = case.list(&sample["rows"]).to_vec();
        // PHP fgetcsv emits a trailing blank row for UTF-16LE's final NUL byte.
        // Decoding before framing the CSV leaves exactly the two data records.
        if label == "UTF-16LE" {
            rows.pop();
        }
        csv_roundtrip(
            &case,
            case.base64(&sample["raw_base64"]),
            options,
            CsvWriteOptions::default(),
            &json!(rows),
        );
    }
}

#[test]
fn csv_preserve_empty_rows() {
    let case = Case::new(CSV, "csv-preserve-empty-rows");
    let bytes = case.base64(&case.data["raw_base64"]);
    csv_roundtrip(
        &case,
        bytes.clone(),
        CsvReadOptions::default(),
        CsvWriteOptions::default(),
        &case.data["rows_skip_empty"],
    );
    let mut options = CsvReadOptions::default();
    options.should_preserve_empty_rows = true;
    csv_roundtrip(
        &case,
        bytes,
        options,
        CsvWriteOptions::default(),
        &case.data["rows_preserve_empty"],
    );
}

fn write_export(
    case: &Case,
    engine: &FastExcelEngine,
    format: SpreadsheetFormat,
    rows: impl IntoIterator<Item = RowInput>,
) -> Vec<u8> {
    case.ok(engine.export_writer(Cursor::new(Vec::new()), format, rows))
        .into_inner()
}

fn check_export(case: &Case, engine: FastExcelEngine, rows: impl IntoIterator<Item = RowInput>) -> Book {
    check_sheets(
        case,
        &book(case, case.file("file"), open_opts()),
        &case.data["sheets"],
    );
    let rust = book(
        case,
        write_export(case, &engine, SpreadsheetFormat::Xlsx, rows),
        open_opts(),
    );
    check_sheets(case, &rust, &case.data["sheets"]);
    rust
}

#[test]
fn fastexcel_export_xlsx() {
    let case = Case::new(EXPORT, "fe-export-basic-xlsx");
    check_export(
        &case,
        FastExcelEngine::new(),
        input(&case, &["id", "name", "score"]),
    );
}

#[test]
fn fastexcel_export_csv() {
    let case = Case::new(EXPORT, "fe-export-basic-csv");
    let bytes = case.base64(&case.data["csv_base64"]);
    let actual = write_export(
        &case,
        &FastExcelEngine::new(),
        SpreadsheetFormat::Csv,
        input(&case, &["id", "name", "score"]),
    );
    case.eq(actual.clone(), bytes.clone());
    case.eq(
        csv_rows(&case, actual, CsvReadOptions::default()),
        csv_rows(&case, bytes, CsvReadOptions::default()),
    );
}

#[test]
fn fastexcel_export_configure_csv() {
    let case = Case::new(EXPORT, "fe-export-configure-csv");
    let bytes = case.base64(&case.data["csv_base64"]);
    let engine = FastExcelEngine::new().configure_csv(b';', b'#', "UTF-8", false);
    let actual = write_export(
        &case,
        &engine,
        SpreadsheetFormat::Csv,
        [named([("name", s("A;B")), ("note", s("Hi #there#"))])],
    );
    case.eq(actual.clone(), bytes.clone());
    let parse = |bytes| case.ok(engine.import_reader(Cursor::new(bytes), Some("csv"), None));
    case.eq(parse(actual), parse(bytes));
}

#[test]
fn fastexcel_export_callback_and_skip() {
    let case = Case::new(EXPORT, "fe-export-callback-and-skip");
    let rows = [(1, "alice", true), (2, "bob", false), (3, "carol", true)]
        .into_iter()
        .map(|(id, name, active)| {
            RowInput::from(
                active.then(|| named([("ID", n(id)), ("UPPER", CellValue::String(name.to_uppercase()))])),
            )
        });
    check_export(&case, FastExcelEngine::new(), rows);
}

#[test]
fn fastexcel_export_generator_and_limit() {
    let case = Case::new(EXPORT, "fe-export-generator-and-limit");
    let rows = ["a", "b", "c"]
        .into_iter()
        .zip([10, 20, 30])
        .map(|(k, v)| named([("k", s(k)), ("v", n(v))]));
    check_export(&case, FastExcelEngine::new().limit_rows(Some(2)), rows);
}

#[test]
fn fastexcel_export_without_headers() {
    let case = Case::new(EXPORT, "fe-export-without-headers");
    let basic = Case::new(EXPORT, "fe-export-basic-xlsx");
    check_export(
        &case,
        FastExcelEngine::new().without_headers(),
        input(&basic, &["id", "name", "score"]),
    );
}

#[test]
fn fastexcel_export_multi_sheet() {
    let case = Case::new(EXPORT, "fe-export-multi-sheet");
    let engine = FastExcelEngine::new();
    let sheets = [
        ExportSheet::named("Users", vec![named([("id", n(1)), ("name", s("Jane"))])]),
        ExportSheet::named("Empty", vec![]),
        ExportSheet::named("Orders", vec![named([("order_id", n(101)), ("total", n(50))])]),
    ];
    let php = book(&case, case.file("file"), open_opts());
    check_sheets(&case, &php, &case.data["sheets"]);
    check_metadata(&case, &php, &case.data["metadata"], true);
    let bytes = case
        .ok(engine.export_sheets_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Xlsx, sheets.clone()))
        .into_inner();
    let rust = book(&case, bytes, open_opts());
    check_sheets(&case, &rust, &case.data["sheets"]);
    check_metadata(&case, &rust, &case.data["metadata"], false);
    case.eq(
        json!(
            engine
                .export_sheets_writer(Cursor::new(Vec::new()), SpreadsheetFormat::Csv, sheets)
                .is_err()
        ),
        case.data["multi_sheet_csv_rejected"].clone(),
    );
}

#[test]
fn fastexcel_export_transpose() {
    let case = Case::new(EXPORT, "fe-export-transpose");
    check_export(
        &case,
        FastExcelEngine::new().transpose(),
        input(&case, &["col1", "col2"]),
    );
}

#[test]
fn fastexcel_export_hide_columns() {
    let case = Case::new(EXPORT, "fe-export-hide-columns");
    let rows = [
        named([
            ("Name", s("Jane")),
            ("_role", s("admin")),
            ("City", s("Ghent")),
            ("tmp_flag", n(1)),
        ]),
        named([
            ("Name", s("John")),
            ("_role", s("user")),
            ("City", s("Antwerp")),
            ("tmp_flag", n(0)),
        ]),
    ];
    for (prefix, filename, key) in [
        ("_", "xlsx/fe-export-hide-default.xlsx", "default_prefix_sheets"),
        ("tmp_", "xlsx/fe-export-hide-custom.xlsx", "custom_prefix_sheets"),
    ] {
        check_sheets(
            &case,
            &book(&case, case.read_bytes(filename), open_opts()),
            &case.data[key],
        );
        let bytes = write_export(
            &case,
            &FastExcelEngine::new().hide_columns_prefixed_with(prefix),
            SpreadsheetFormat::Xlsx,
            rows.clone(),
        );
        check_sheets(&case, &book(&case, bytes, open_opts()), &case.data[key]);
    }
}

#[test]
fn fastexcel_export_string_and_column_format() {
    let case = Case::new(EXPORT, "fe-export-string-values-and-column-format");
    let engine = FastExcelEngine::new().string_values(true).set_column_format([
        ("id", ColumnFormat::Number),
        ("price", ColumnFormat::Number),
        ("code", ColumnFormat::String),
    ]);
    check_export(&case, engine, input(&case, &["id", "code", "price", "tag"]));
}

#[test]
fn fastexcel_export_escape_formulas() {
    let case = Case::new(EXPORT, "fe-export-escape-formulas");
    for (escape, file, key) in [
        (false, "raw_file", "raw_sheets"),
        (true, "escaped_file", "escaped_sheets"),
    ] {
        let mut expected = case.data[key].clone();
        if escape {
            // The PHP file contains an inline string even though its reader tags it as a formula.
            expected[0]["rows"][1]["cells"][1] = json!({"type":"string","value":"=SUM(A1:A2)"});
        } else {
            // The PHP file omits a cached result. Its reader supplies zero.
            expected[0]["rows"][1]["cells"][1]["computed"] = Value::Null;
        }
        let php = book(&case, case.file(file), open_opts());
        check_sheets(&case, &php, &expected);
        let rows = [named([("label", s("safe")), ("expr", s("=SUM(A1:A2)"))])];
        let bytes = write_export(
            &case,
            &FastExcelEngine::new().escape_formulas(escape),
            SpreadsheetFormat::Xlsx,
            rows,
        );
        check_sheets(&case, &book(&case, bytes, open_opts()), &expected);
    }
}

#[test]
fn fastexcel_export_styles_and_view() {
    let case = Case::new(EXPORT, "fe-export-styles-rtl-options");
    let engine = FastExcelEngine::new()
        .header_style(Style::default().with_font_bold(true))
        .rows_style(
            Style::default()
                .with_font_size(13)
                .with_background_color(case.ok(Color::from_hex("EDEDED"))),
        )
        .set_header_column_styles([(0, Style::default().with_background_color(Color::YELLOW))])
        .set_column_styles([(1, Style::default().with_font_color(Color::BLUE))])
        .right_to_left(true)
        .configure_xlsx_write_options(|options| options.columns = vec![ColumnSpec::new(1, 1, Some(32.0))]);
    let rows = [
        RowInput::named([
            ("name", Cell::new(s("Jane"))),
            (
                "note",
                Cell::new(s("paid")).with_style(Style::default().with_font_bold(true)),
            ),
        ]),
        named([("name", s("John")), ("note", s("pending"))]),
    ];
    let rust = check_export(&case, engine, rows);
    let php = book(&case, case.file("file"), open_opts());
    check_metadata(&case, &php, &case.data["metadata"], true);
    check_metadata(&case, &rust, &case.data["metadata"], false);
    for ((_, actual), (_, expected)) in rust.sheets.iter().zip(php.sheets.iter()) {
        for (actual, expected) in actual.iter().zip(expected) {
            for (actual, expected) in actual.cells.iter().zip(&expected.cells) {
                case.eq(actual.style.clone(), expected.style.clone());
            }
        }
    }
}

#[test]
fn fastexcel_export_auto_size() {
    let case = Case::new(EXPORT, "fe-export-auto-size-columns");
    let engine = FastExcelEngine::new()
        .header_style(Style::default().with_font_bold(true).with_font_size(14))
        .set_column_styles([(2, Style::default().with_wrap_text(true))])
        .auto_size_columns(true, 30.0, 10.0);
    let rows = [
        named([
            ("Short", s("Hi")),
            (
                "LongText",
                s("Short line\nThis is a much longer second line for width"),
            ),
            ("Wrapped", s(&"W".repeat(50))),
            ("Empty", CellValue::Empty),
        ]),
        named([
            ("Short", s("OK")),
            ("LongText", s("Tiny")),
            ("Wrapped", s(&"X".repeat(50))),
            ("Empty", CellValue::Empty),
        ]),
    ];
    let php = book(&case, case.file("file"), open_opts());
    check_metadata(&case, &php, &case.data["metadata"], true);
    let rust = book(
        &case,
        write_export(&case, &engine, SpreadsheetFormat::Xlsx, rows),
        open_opts(),
    );
    check_metadata(&case, &rust, &case.data["metadata"], false);
    case.eq(rows_json(&rust.sheets[0].1), rows_json(&php.sheets[0].1));
}

fn import(case: &Case, engine: &FastExcelEngine) -> Vec<NamedRow> {
    case.ok(engine.import_reader(Cursor::new(case.file("file")), None, None))
}

fn import_roundtrip(case: &Case, engine: &FastExcelEngine, key: &str) {
    let source = case.file("file");
    let expected = case.data[key].clone();
    let php = case.ok(engine.import_reader(Cursor::new(source.clone()), None, None));
    case.eq(imported(&php), expected.clone());
    let rust = write_book(case, &book(case, source, open_opts()));
    let imported_rust = case.ok(engine.import_reader(Cursor::new(rust), None, None));
    case.eq(imported(&imported_rust), expected);
}

#[test]
fn fastexcel_import_basic() {
    import_roundtrip(
        &Case::new(IMPORT, "fe-import-basic-xlsx"),
        &FastExcelEngine::new(),
        "rows",
    );
}

#[test]
fn fastexcel_import_without_headers() {
    let case = Case::new(IMPORT, "fe-import-without-headers");
    let engine = FastExcelEngine::new().without_headers();
    case.eq(positional(&import(&case, &engine)), case.data["rows"].clone());
    let rust = write_export(
        &case,
        &engine,
        SpreadsheetFormat::Xlsx,
        import(&case, &engine).into_iter().map(RowInput::from),
    );
    case.eq(
        positional(&case.ok(engine.import_reader(Cursor::new(rust), None, None))),
        case.data["rows"].clone(),
    );
}

#[test]
fn fastexcel_import_normalizes_headers() {
    let case = Case::new(IMPORT, "fe-import-headers-normalization");
    let engine = FastExcelEngine::new();
    let rows = import(&case, &engine);
    case.eq(imported(&rows), case.data["rows"].clone());
    case.eq(
        rows[0].keys().collect::<Vec<_>>(),
        vec!["Name", "column_2", "Name_2", "2026-05-01 08:15:00", "Name_3"],
    );
    let rust = write_export(
        &case,
        &engine,
        SpreadsheetFormat::Xlsx,
        rows.into_iter().map(RowInput::from),
    );
    case.eq(
        imported(&case.ok(engine.import_reader(Cursor::new(rust), None, None))),
        case.data["rows"].clone(),
    );
}

#[test]
fn fastexcel_import_start_header_limit_rows() {
    let case = Case::new(IMPORT, "fe-import-start-header-limit-rows");
    import_roundtrip(&case, &FastExcelEngine::new().start_row(2), "start_row_2");
    let engine = FastExcelEngine::new()
        .header_row(Some(2))
        .start_row(4)
        .limit_rows(Some(2));
    import_roundtrip(&case, &engine, "header_2_start_4_limit_2");
    let stream = case.ok(engine.import_lazy_reader(Cursor::new(case.file("file")), Some("xlsx"), None));
    case.eq(
        imported(&case.ok(stream.collect::<laravel_rust_excel_core::Result<Vec<_>>>())),
        case.data["lazy_header_2_start_4_limit_2"].clone(),
    );
}

#[test]
fn fastexcel_import_limit_and_only_columns() {
    let case = Case::new(IMPORT, "fe-import-limit-and-only-columns");
    let base = FastExcelEngine::new;
    let through = |c| case.ok(base().limit_columns(Some(c)));
    let only = |columns: &[&str]| case.ok(base().only_columns(Some(columns)));
    let cases = [
        (through("C"), "limit_columns_c"),
        (through("2"), "limit_columns_2"),
        (only(&["D", "2", "A"]), "only_columns_d_b_a"),
        (
            case.ok(through("2").only_columns(Some(&["E", "A"]))),
            "only_columns_overrides_limit",
        ),
        (
            case.ok(only(&["E"]).limit_columns(Some("2"))),
            "limit_overrides_only",
        ),
    ];
    for (engine, key) in cases {
        import_roundtrip(&case, &engine, key);
    }
    let engine = case.ok(only(&["D", "2", "A"]).limit_columns(None));
    let output = import(&case, &engine);
    case.eq(
        output[0].keys().collect::<Vec<_>>(),
        vec!["D_col", "column_2", "A_col"],
    );
    for (refs, key) in [
        (&[][..], "empty"),
        (&["B", "2"][..], "duplicate_letter_and_num"),
        (&["0"][..], "zero"),
        (&["A1"][..], "invalid_ref"),
    ] {
        case.eq(
            json!(base().only_columns(Some(refs)).is_err()),
            case.data["only_columns_validation_errors"][key].clone(),
        );
    }
}

#[test]
fn fastexcel_import_callback_and_lazy() {
    let case = Case::new(IMPORT, "fe-import-callback-and-lazy");
    let engine = FastExcelEngine::new();
    let callback = |row: NamedRow| {
        if row.get("id") == Some(&n(1)) {
            return None;
        }
        let value = row.get("name")?.to_string().to_uppercase();
        Some(NamedRow::new([("upper_name", CellValue::String(value))]))
    };
    let rows = case.ok(engine.import_reader_with(Cursor::new(case.file("file")), None, None, callback));
    case.eq(imported(&rows), case.data["callback_rows"].clone());
    let rust = write_export(
        &case,
        &engine,
        SpreadsheetFormat::Xlsx,
        import(&case, &engine).into_iter().map(RowInput::from),
    );
    for bytes in [case.file("file"), rust] {
        let stream = case.ok(engine.import_lazy_reader_with(Cursor::new(bytes), None, None, callback));
        case.eq(
            imported(&case.ok(stream.collect::<laravel_rust_excel_core::Result<Vec<_>>>())),
            case.data["lazy_callback_rows"].clone(),
        );
    }
    case.eq(
        json!(
            engine
                .transpose()
                .import_lazy_reader(Cursor::new(case.file("file")), None, None)
                .is_err()
        ),
        case.data["lazy_transpose_rejected"].clone(),
    );
}

#[test]
fn fastexcel_import_sheet_selection_and_context() {
    let case = Case::new(IMPORT, "fe-import-sheets-and-context");
    import_roundtrip(&case, &FastExcelEngine::new().sheet(3), "sheet_by_index_3");
    import_roundtrip(
        &case,
        &FastExcelEngine::new().sheet("Orders"),
        "sheet_by_name_orders",
    );
    let rust = write_book(&case, &book(&case, case.file("file"), open_opts()));
    for bytes in [case.file("file"), rust] {
        let sheets = |engine: FastExcelEngine| {
            case.ok(engine.import_sheets_reader(Cursor::new(bytes.clone()), None, None))
        };
        let positional = sheets(FastExcelEngine::new())
            .into_iter()
            .map(|sheet| imported(&sheet.rows))
            .collect::<Vec<_>>();
        case.eq(json!(positional), case.data["import_sheets_positional"].clone());
        for (context, key) in [
            (false, "import_sheets_named"),
            (true, "import_sheets_with_context"),
        ] {
            let base = FastExcelEngine::new().with_sheets_names();
            let sheets = if context {
                case.ok(base.with_sheet_context().import_sheets_reader_with(
                    Cursor::new(&bytes),
                    None,
                    None,
                    |sheet, row| {
                        let mut fields = row.into_vec();
                        fields.push(("_sheet".into(), CellValue::String(sheet.into())));
                        Some(NamedRow::new(fields))
                    },
                ))
            } else {
                sheets(base)
            };
            let sheets = sheets
                .into_iter()
                .map(|sheet| {
                    (
                        sheet
                            .name
                            .unwrap_or_else(|| panic!("{}: missing sheet name", case.id)),
                        imported(&sheet.rows),
                    )
                })
                .collect::<serde_json::Map<_, _>>();
            case.eq(Value::Object(sheets), case.data[key].clone());
        }
    }
}

#[test]
fn fastexcel_import_transpose() {
    let case = Case::new(IMPORT, "fe-import-transpose");
    let engine = FastExcelEngine::new().transpose();
    let rust = write_book(&case, &book(&case, case.file("file"), open_opts()));
    for bytes in [case.file("file"), rust] {
        let rows = case.ok(engine.import_reader(Cursor::new(bytes), None, None));
        let transposed = rows
            .iter()
            .map(|row| {
                let label = row
                    .label()
                    .unwrap_or_else(|| panic!("{}: missing row label", case.id));
                (
                    label.to_owned(),
                    Value::Array(row.iter().map(|(_, value)| scalar(value)).collect()),
                )
            })
            .collect();
        case.eq(Value::Object(transposed), case.data["rows"].clone());
    }
}

#[test]
fn fastexcel_import_csv_and_format_sniffing() {
    let case = Case::new(IMPORT, "fe-import-csv-and-sniffing");
    let engine = FastExcelEngine::new();
    let gbk = engine.clone().configure_csv(b';', b'#', "GBK", false);
    let rows = case.ok(gbk.import_reader(Cursor::new(case.base64(&case.data["gbk_csv_base64"])), None, None));
    case.eq(imported(&rows), case.data["gbk_rows"].clone());
    let rust = write_export(
        &case,
        &engine,
        SpreadsheetFormat::Csv,
        rows.into_iter().map(RowInput::from),
    );
    case.eq(
        imported(&case.ok(engine.import_reader(Cursor::new(rust), None, None))),
        case.data["gbk_rows"].clone(),
    );
    let xlsx = case.file("sniff_xlsx_file");
    let rust = write_book(&case, &book(&case, xlsx.clone(), open_opts()));
    for bytes in [xlsx, rust] {
        case.eq(
            imported(&case.ok(engine.import_reader(
                Cursor::new(bytes),
                None,
                Some("application/octet-stream"),
            ))),
            case.data["sniff_xlsx_rows"].clone(),
        );
    }
    let raw = case.text(&case.data["sniff_csv_raw"]).as_bytes();
    case.eq(
        imported(&case.ok(engine.import_reader(Cursor::new(raw), None, Some("text/plain")))),
        case.data["sniff_csv_rows"].clone(),
    );
}

#[test]
fn all_fixture_groups_match_manifest() {
    let id = "manifest";
    let manifest: Value = serde_json::from_str(MANIFEST).unwrap_or_else(|e| panic!("{id}: {e}"));
    let mut cases = 0;
    for (file, raw) in [
        ("openspout-csv.json", CSV),
        ("openspout-xlsx.json", XLSX),
        ("fastexcel-export.json", EXPORT),
        ("fastexcel-import.json", IMPORT),
    ] {
        let data: Value = serde_json::from_str(raw).unwrap_or_else(|e| panic!("{id}: {file}: {e}"));
        let list = data["cases"]
            .as_array()
            .unwrap_or_else(|| panic!("{id}: missing cases in {file}"));
        assert_eq!(json!(list.len()), manifest["files"][file], "{id}: {file}");
        cases += list.len();
    }
    assert_eq!(json!(cases), manifest["total_cases"], "{id}");
}
