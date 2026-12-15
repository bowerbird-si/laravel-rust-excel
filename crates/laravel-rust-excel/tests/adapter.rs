//! FastExcel integration with Laravel configuration, uploads, and downloads.

use std::{fs, io::Read, path::Path, sync::mpsc};

use base64::{Engine as _, engine::general_purpose::STANDARD};
use laravel::{
    Application,
    axum::{
        body::to_bytes,
        http::{StatusCode, header},
    },
    http::{Download, IntoResponse, UploadedFile, client::Attachment},
    testing::MakesHttpRequests,
    validation::Valid,
};
use laravel_rust_excel::{
    Cell, CellValue, ExcelConfig, ExcelError, ExcelFactory, ExportSheet, FastExcel, FastExcelServiceProvider,
    LimitKind, NamedRow, ReaderLimits, RowInput, SheetCollection, fastexcel,
};
use serde::Deserialize;
use serde_json::{Value, json};

const FIXTURES: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../../conformance/fixtures");
const XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

fn text(value: &str) -> CellValue {
    CellValue::String(value.into())
}

#[tokio::test]
async fn service_provider_registers_and_validates_config() {
    let directory = tempfile::tempdir().unwrap();
    let app = Application::configure()
        .for_testing(directory.path())
        .with_providers(|providers| {
            providers.add(FastExcelServiceProvider::new());
        })
        .with_env("EXCEL_CSV_DELIMITER", ";")
        .with_env("EXCEL_CSV_BOM", "false")
        .with_env("EXCEL_MAX_ROWS", "20")
        .with_env("EXCEL_MAX_MATERIALIZED_BYTES", "8192")
        .with_env("EXCEL_MAX_UNCOMPRESSED_BYTES", "4096")
        .create();
    app.boot().await.unwrap();

    let config = app.config().section::<ExcelConfig>();
    assert_eq!(config.csv_delimiter, ";");
    assert!(!config.csv_bom);
    assert!(config.escape_formulas);
    assert_eq!(config.reader_limits().max_rows(), 20);
    assert_eq!(config.reader_limits().max_materialized_bytes(), 8192);
    assert_eq!(config.reader_limits().max_total_uncompressed_bytes(), 4096);

    let factory = app.resolve::<ExcelFactory>().await;
    let service = app.resolve::<FastExcel>().await;
    let path = factory
        .make()
        .export_with(directory.path().join("configured.csv"), [7], |id| {
            RowInput::named([("Id", CellValue::Int(id)), ("Value", text("sample"))])
        })
        .unwrap();
    assert_eq!(fs::read_to_string(&path).unwrap(), "Id;Value\n7;sample\n");
    assert_eq!(
        service.import(&path).unwrap(),
        [NamedRow::new([("Id", text("7")), ("Value", text("sample"))])]
    );

    let invalid = Application::configure()
        .for_testing(directory.path())
        .with_providers(|providers| {
            providers.add(FastExcelServiceProvider::new());
        })
        .with_env("EXCEL_MAX_ROWS", "0")
        .create();
    let error = invalid.boot().await.unwrap_err();
    assert!(format!("{error:#}").contains("EXCEL_MAX_ROWS"), "{error:#}");

    let mut invalid_config = ExcelConfig::default();
    invalid_config.csv_enclosure = invalid_config.csv_delimiter.clone();
    assert!(invalid_config.validate().is_err());
    invalid_config.csv_enclosure = "\"".into();
    invalid_config.csv_encoding = "invalid-encoding".into();
    assert!(invalid_config.validate().is_err());
}

#[test]
fn fastexcel_helper_exports_and_imports_roundtrip() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("orders.xlsx");
    let rows = [NamedRow::new([
        ("Id", CellValue::Int(1)),
        ("Status", text("Ready")),
    ])];
    let excel = fastexcel();
    let exported = excel.export(&path, rows.clone()).unwrap();
    assert_eq!(exported, path.canonicalize().unwrap());
    assert_eq!(excel.import(&path).unwrap(), rows);
    assert_eq!(
        excel
            .import_lazy(&path)
            .unwrap()
            .collect::<laravel_rust_excel::Result<Vec<_>>>()
            .unwrap(),
        rows
    );
    assert_eq!(
        excel.import_with(&path, |row| row.get("Id").cloned()).unwrap(),
        [CellValue::Int(1)]
    );

    let expected = vec![NamedRow::new([("Id", CellValue::Int(2))])];
    let mut sheets = SheetCollection::new();
    assert!(sheets.is_empty());
    sheets.push(ExportSheet::positional(rows.to_vec()));
    sheets.push_named("Pending", expected.clone());
    excel.export_sheets(&path, sheets).unwrap();
    let actual = excel
        .with_sheets_names()
        .import_sheets_with(&path, |name, row| {
            assert!(matches!(name, "Sheet1" | "Pending"));
            (row.get("Id") == Some(&CellValue::Int(2))).then_some(row)
        })
        .unwrap();
    assert_eq!(actual[0].name.as_deref(), Some("Sheet1"));
    assert!(actual[0].rows.is_empty());
    assert_eq!(actual[1].name.as_deref(), Some("Pending"));
    assert_eq!(actual[1].rows, expected);
}

#[laravel::input]
#[validate(anyone)]
struct SpreadsheetUpload {
    #[validate(required)]
    file: UploadedFile,
}

#[derive(Deserialize)]
struct ImportFixtures {
    cases: Vec<Value>,
}

#[derive(Deserialize)]
struct SniffFixture {
    gbk_csv_base64: String,
    gbk_rows: Value,
    sniff_xlsx_file: String,
    sniff_xlsx_rows: Value,
    sniff_csv_raw: String,
    sniff_csv_rows: Value,
}

fn sniff_fixture() -> SniffFixture {
    let source = include_str!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../conformance/fixtures/fastexcel-import.json"
    ));
    let fixtures: ImportFixtures = ok(serde_json::from_str(source));
    let case = fixtures
        .cases
        .into_iter()
        .find(|case| case["id"] == "fe-import-csv-and-sniffing")
        .unwrap_or_else(|| panic!("missing FastExcel sniffing fixture"));
    ok(serde_json::from_value(case))
}

fn ok<T, E: std::fmt::Debug>(result: Result<T, E>) -> T {
    result.unwrap_or_else(|error| panic!("unexpected failure: {error:?}"))
}

fn fixture_rows(rows: &[NamedRow]) -> Value {
    Value::Array(
        rows.iter()
            .map(|row| {
                Value::Object(
                    row.iter()
                        .map(|(key, value)| {
                            let value = match value {
                                CellValue::String(value) => json!(value),
                                CellValue::Int(value) => json!(value),
                                CellValue::Float(value) => json!(value),
                                other => panic!("unexpected fixture cell: {other:?}"),
                            };
                            (key.to_owned(), value)
                        })
                        .collect(),
                )
            })
            .collect(),
    )
}

async fn upload(
    app: &Application,
    received: &mpsc::Receiver<UploadedFile>,
    attachment: Attachment,
) -> UploadedFile {
    app.post("/upload").attach("file", attachment).await.assert_ok();
    ok(received.try_recv())
}

#[tokio::test]
async fn import_uploaded_file_with_and_without_extension_matches_php_fixtures() {
    let directory = tempfile::tempdir().unwrap();
    let (sender, received) = mpsc::channel();
    let app = Application::configure()
        .for_testing(directory.path())
        .with_routing(move |routing, _| {
            routing.web(move |routes| {
                routes.post("/upload", async move |Valid(form): Valid<SpreadsheetUpload>| {
                    sender.send(form.file).unwrap();
                    StatusCode::OK
                });
            });
        })
        .create();

    let fixture = sniff_fixture();
    let excel = fastexcel().with_sheets_names();
    let xlsx = fs::read(Path::new(FIXTURES).join(&fixture.sniff_xlsx_file)).unwrap();
    for filename in ["input.xlsx", "input"] {
        let file = upload(
            &app,
            &received,
            Attachment::from_data(xlsx.clone(), filename).mime("application/octet-stream"),
        )
        .await;
        assert!(file.path().extension().is_none());
        let rows = excel.import_uploaded(&file).unwrap();
        assert_eq!(fixture_rows(&rows), fixture.sniff_xlsx_rows);
        let lazy = excel.import_lazy_uploaded(&file).unwrap();
        assert_eq!(
            fixture_rows(&lazy.collect::<laravel_rust_excel::Result<Vec<_>>>().unwrap()),
            fixture.sniff_xlsx_rows
        );
        let sheets = excel.import_sheets_uploaded(&file).unwrap();
        assert_eq!(sheets.len(), 1);
        assert!(sheets[0].name.is_some());
        assert_eq!(fixture_rows(&sheets[0].rows), fixture.sniff_xlsx_rows);
        let mapped = excel
            .import_sheets_uploaded_with(&file, |name, row| {
                assert_eq!(Some(name), sheets[0].name.as_deref());
                (row.get("id") == Some(&CellValue::Int(1))).then_some(row)
            })
            .unwrap();
        assert_eq!(mapped[0].name, sheets[0].name);
        assert_eq!(mapped[0].rows, rows[..1]);
    }

    for filename in ["input.csv", "input"] {
        let file = upload(
            &app,
            &received,
            Attachment::from_data(fixture.sniff_csv_raw.clone(), filename).mime("application/octet-stream"),
        )
        .await;
        assert!(file.path().extension().is_none());
        let rows = excel.import_uploaded_with(&file, Some).unwrap();
        assert_eq!(fixture_rows(&rows), fixture.sniff_csv_rows);
    }
    let gbk = STANDARD.decode(fixture.gbk_csv_base64).unwrap();
    let file = upload(
        &app,
        &received,
        Attachment::from_data(gbk, "input").mime("text/csv"),
    )
    .await;
    let rows = excel
        .clone()
        .configure_csv(b';', b'#', "GBK", false)
        .import_uploaded(&file)
        .unwrap();
    assert_eq!(fixture_rows(&rows), fixture.gbk_rows);

    for (name, mime) in [
        ("input.ods", "application/octet-stream"),
        ("input", "application/vnd.oasis.opendocument.spreadsheet"),
    ] {
        let file = upload(
            &app,
            &received,
            Attachment::from_data(fixture.sniff_csv_raw.clone(), name).mime(mime),
        )
        .await;
        assert!(matches!(
            excel.import_uploaded(&file),
            Err(ExcelError::UnsupportedFeature(_))
        ));
    }

    #[cfg(unix)]
    {
        let target = directory.path().join("regular.csv");
        fs::write(&target, &fixture.sniff_csv_raw).unwrap();
        let file = upload(
            &app,
            &received,
            Attachment::from_data(fixture.sniff_csv_raw, "input.csv"),
        )
        .await;
        fs::remove_file(file.path()).unwrap();
        std::os::unix::fs::symlink(&target, file.path()).unwrap();
        assert!(excel.import_uploaded(&file).is_err());
        assert!(excel.import_lazy_uploaded(&file).is_err());
        assert!(excel.import_sheets_uploaded(&file).is_err());
    }
}

async fn save_download(download: Download, path: &Path, mime: &str, filename: &str) {
    let response = download.into_response();
    assert_eq!(response.status(), StatusCode::OK);
    assert_eq!(response.headers()[header::CONTENT_TYPE], mime);
    assert_eq!(
        response.headers()[header::CONTENT_DISPOSITION],
        format!("attachment; filename=\"{filename}\"")
    );
    let body = ok(to_bytes(response.into_http().into_body(), 1024 * 1024).await);
    ok(fs::write(path, body));
}

#[tokio::test]
async fn download_streams_xlsx_and_csv_with_sanitized_headers_and_formula_protection() {
    let directory = tempfile::tempdir().unwrap();
    let excel = fastexcel().with_sheets_names();
    let rows = [NamedRow::new([
        ("Id", CellValue::Int(1)),
        ("Value", text("=1+1")),
    ])];

    let path = directory.path().join("report.xlsx");
    let download = excel
        .download("folder\\report\r\n\0\".xlsx", rows.clone())
        .unwrap();
    save_download(download, &path, XLSX, "report.xlsx").await;
    assert_eq!(excel.import(&path).unwrap(), rows);

    let sheets = SheetCollection::from_named([
        ("Open", rows.to_vec()),
        (
            "Closed",
            vec![NamedRow::new([
                ("Id", CellValue::Int(2)),
                ("Value", text("complete")),
            ])],
        ),
    ]);
    let download = excel.download_sheets("../summary.xlsx", sheets.clone()).unwrap();
    save_download(download, &path, XLSX, "summary.xlsx").await;
    let parsed = excel.import_sheets(&path).unwrap();
    assert_eq!(parsed.len(), 2);
    for (actual, expected) in parsed.into_iter().zip(sheets.clone()) {
        assert_eq!(actual.name, expected.name);
        assert_eq!(actual.rows, expected.rows);
    }

    let path = directory.path().join("report.csv");
    // Make the CSV exceed a response chunk and verify every generated row.
    let count = 10_000;
    let download = excel
        .download_with("../report.csv", 0..count, |id| {
            (id > 0).then(|| RowInput::named([("Id", CellValue::Int(id)), ("Value", text("=1+1"))]))
        })
        .unwrap();
    save_download(download, &path, "text/csv; charset=utf-8", "report.csv").await;
    let expected = (1..count)
        .map(|id| NamedRow::new([("Id", text(&id.to_string())), ("Value", text("'=1+1"))]))
        .collect::<Vec<_>>();
    assert_eq!(excel.import(&path).unwrap(), expected);

    assert!(matches!(
        excel.download_sheets("report.csv", sheets),
        Err(ExcelError::UnsupportedFeature(_))
    ));
    assert!(matches!(
        excel.download("report.ods", rows.clone()),
        Err(ExcelError::UnsupportedFeature(_))
    ));
    assert!(excel.download("/\r\n\0", rows.clone()).is_err());
    assert!(matches!(
        excel
            .limits(ReaderLimits::default().with_max_archive_bytes(4))
            .download("report.xlsx", rows),
        Err(ExcelError::LimitExceeded {
            kind: LimitKind::ArchiveBytes,
            limit: 4
        })
    ));
}

fn sheet_xml(path: &Path) -> String {
    let mut archive = ok(zip::ZipArchive::new(ok(fs::File::open(path))));
    let mut sheet = ok(archive.by_name("xl/worksheets/sheet1.xml"));
    let mut xml = String::new();
    ok(sheet.read_to_string(&mut xml));
    xml
}

#[tokio::test]
async fn uploaded_formula_caches_are_values_in_xlsx_and_csv_downloads() {
    let directory = ok(tempfile::tempdir());
    let (sender, received) = mpsc::channel();
    let app = Application::configure()
        .for_testing(directory.path())
        .with_routing(move |routing, _| {
            routing.web(move |routes| {
                routes.post("/upload", async move |Valid(form): Valid<SpreadsheetUpload>| {
                    ok(sender.send(form.file));
                    StatusCode::OK
                });
            });
        })
        .create();

    let excel = fastexcel().configure_csv(b',', b'"', "UTF-8", false);
    let source = directory.path().join("source.xlsx");
    let formula = |source: &str, value| {
        Cell::new(CellValue::Formula {
            formula: source.into(),
            computed: Some(Box::new(value)),
        })
    };
    let trigger = "=CMD|'/C echo test'!A0";
    ok(excel.export(
        &source,
        [RowInput::named([
            ("Number", formula("=SUM(A1:A2)", CellValue::Int(42))),
            ("Empty", Cell::formula("=1+1")),
            ("Text", formula("=\"formula-looking text\"", text(trigger))),
        ])],
    ));
    assert_eq!(sheet_xml(&source).matches("<f>").count(), 3);

    let file = upload(
        &app,
        &received,
        Attachment::from_data(ok(fs::read(source)), "upload.xlsx").mime(XLSX),
    )
    .await;
    let rows = ok(excel.import_uploaded(&file));
    assert_eq!(
        rows,
        [NamedRow::new([
            ("Number", CellValue::Int(42)),
            ("Empty", CellValue::Empty),
            ("Text", text(trigger)),
        ])]
    );
    assert_eq!(
        ok(ok(excel.import_lazy_uploaded(&file)).collect::<laravel_rust_excel::Result<Vec<_>>>()),
        rows
    );
    assert_eq!(ok(excel.import_sheets_uploaded(&file))[0].rows, rows);

    let xlsx = directory.path().join("report.xlsx");
    save_download(
        ok(excel.download("report.xlsx", rows.clone())),
        &xlsx,
        XLSX,
        "report.xlsx",
    )
    .await;
    assert!(!sheet_xml(&xlsx).contains("<f>"));
    assert_eq!(ok(excel.import(&xlsx)), rows);

    let csv = directory.path().join("report.csv");
    save_download(
        ok(excel.download("report.csv", rows)),
        &csv,
        "text/csv; charset=utf-8",
        "report.csv",
    )
    .await;
    assert_eq!(
        ok(excel.import(&csv))[0].get("Text"),
        Some(&text(&format!("'{trigger}")))
    );
    assert!(ok(fs::read_to_string(csv)).contains("42,,"));

    let authored = directory.path().join("authored.xlsx");
    let download = ok(excel.download(
        "authored.xlsx",
        [RowInput::positional([Cell::formula("=SUM(A2:B2)")])],
    ));
    save_download(download, &authored, XLSX, "authored.xlsx").await;
    assert!(sheet_xml(&authored).contains("<f>SUM(A2:B2)</f>"));
}

#[test]
fn sheet_context_passes_name_without_replacing_the_users_column() {
    let directory = ok(tempfile::tempdir());
    let path = directory.path().join("context.xlsx");
    let excel = fastexcel().with_sheet_context();
    let rows = [NamedRow::new([("_sheet", text("user value"))])];
    ok(excel.export_sheets(&path, [ExportSheet::named("Orders", rows.clone())]));
    assert_eq!(ok(excel.import_sheets(&path))[0].rows, rows);
    let mapped = ok(excel.import_sheets_with(&path, |name, row| {
        assert_eq!(name, "Orders");
        assert_eq!(row.get("_sheet"), Some(&text("user value")));
        Some(NamedRow::new([("_sheet", text(name))]))
    }));
    assert_eq!(mapped[0].name, None);
    assert_eq!(mapped[0].rows[0].get("_sheet"), Some(&text("Orders")));
}

#[test]
fn autosize_width_bounds_are_validated_on_export() {
    let directory = ok(tempfile::tempdir());
    for (enabled, max, min) in [
        (true, 0.0, 0.0),
        (true, -1.0, 0.0),
        (true, 255.1, 0.0),
        (true, 10.0, -0.5),
        (true, 10.0, 11.0),
        (true, f64::NAN, 1.0),
        (true, 60.0, f64::NAN),
        (false, 0.0, 0.0),
    ] {
        let excel = fastexcel().auto_size_columns(enabled, max, min);
        assert!(matches!(
            excel.export(
                directory.path().join("bad.xlsx"),
                [RowInput::positional([text("value")])]
            ),
            Err(ExcelError::InvalidArgument(_))
        ));
    }
    let path = directory.path().join("good.xlsx");
    ok(fastexcel()
        .auto_size_columns(true, 255.0, 0.0)
        .export(path, [RowInput::positional([text("value")])]));
}

#[test]
fn download_stops_pulling_rows_when_the_xlsx_staging_budget_is_exceeded() {
    let excel = fastexcel()
        .without_headers()
        .limits(ReaderLimits::default().with_max_total_uncompressed_bytes(100));
    let large = || RowInput::positional([text(&"x".repeat(8192))]);
    let small = || RowInput::positional([text("small")]);
    let assert_quota = |result: laravel_rust_excel::Result<Download>| {
        assert!(matches!(
            result,
            Err(ExcelError::LimitExceeded {
                kind: LimitKind::TotalUncompressedBytes,
                limit: 100
            })
        ));
    };
    let rows = std::iter::once(large()).chain(std::iter::from_fn(|| panic!("read past quota")));
    assert_quota(excel.download("large.xlsx", rows));
    assert_quota(excel.download_with("large.xlsx", [0], |_| large()));
    assert_quota(excel.download_sheets(
        "large.xlsx",
        [
            ExportSheet::named("First", [small()]),
            ExportSheet::named("Second", [small()]),
        ],
    ));
}
