# Configuration

Configure application-wide CSV defaults, formula protection, and untrusted spreadsheet reader limits via `EXCEL_*` environment variables or `ExcelConfig`.

## Environment variables

`FastExcelServiceProvider` discovers `ExcelConfig` and validates every setting during application boot.

| Environment variable | Field | Default | Purpose |
| --- | --- | --- | --- |
| `EXCEL_ESCAPE_FORMULAS` | `escape_formulas` | `true` | Neutralize formula-trigger prefixes on CSV exports and write plain strings as text cells on XLSX exports |
| `EXCEL_CSV_DELIMITER` | `csv_delimiter` | `,` | Single ASCII byte CSV field separator |
| `EXCEL_CSV_ENCLOSURE` | `csv_enclosure` | `"` | Single ASCII byte CSV quote character |
| `EXCEL_CSV_ENCODING` | `csv_encoding` | `UTF-8` | Input character encoding for CSV imports (for example `UTF-8`, `UTF-16LE`, `ISO-8859-1`, `GBK`) |
| `EXCEL_CSV_BOM` | `csv_bom` | `true` | Emit a UTF-8 byte order mark (`EF BB BF`) at the start of CSV exports |
| `EXCEL_MAX_ARCHIVE_BYTES` | `max_archive_bytes` | `52428800` (50 MiB) | Maximum XLSX archive size (and generated download size) in bytes |
| `EXCEL_MAX_ROWS` | `max_rows` | `1048576` | Maximum worksheet row count or row coordinate |
| `EXCEL_MAX_COLUMNS` | `max_columns` | `16384` | Maximum worksheet column count or column coordinate (`XFD`) |
| `EXCEL_MAX_CELL_BYTES` | `max_cell_bytes` | `1048576` (1 MiB) | Maximum decoded bytes per cell or XML token |
| `EXCEL_MAX_MATERIALIZED_BYTES` | `max_materialized_bytes` | `67108864` (64 MiB) | Cumulative materialized byte budget across eager imports (headers, cells, padding, transpose) |
| `EXCEL_MAX_UNCOMPRESSED_BYTES` | `max_uncompressed_bytes` | `262144000` (250 MiB) | Maximum total uncompressed bytes across XLSX archive entries and download staging |

## Validation errors

`ExcelConfig::validate()` and `FastExcel::from_config(&config)` reject invalid configuration with `ConfigError`:

- `ConfigError::CsvControl(name)`: `EXCEL_CSV_DELIMITER` or `EXCEL_CSV_ENCLOSURE` is not a single ASCII byte.
- `ConfigError::Csv(ExcelError)`: `EXCEL_CSV_ENCODING` is unknown or CSV options are inconsistent (for example delimiter equals enclosure).
- `ConfigError::ZeroLimit(name)`: any `EXCEL_MAX_*` setting is `0`.

When registered via `FastExcelServiceProvider`, an invalid config fails application boot cleanly instead of failing later on the first request.

## Per-operation overrides

Every builder created from `ExcelFactory::make()` or `FastExcel::new()` can override defaults for a single call:

```rust
use laravel_rust_excel::{FastExcel, ReaderLimits};

fn strict_importer() -> FastExcel {
    let limits = ReaderLimits::default()
        .with_max_archive_bytes(10 * 1024 * 1024)
        .with_max_rows(50_000)
        .with_max_columns(64)
        .with_max_compression_ratio(50);

    FastExcel::new()
        .configure_csv(b';', b'"', "UTF-8", false)
        .limits(limits)
}
```

Additional `ReaderLimits` fields not exposed as environment variables (`max_zip_entries`, `max_uncompressed_entry_bytes`, `max_compression_ratio`, `max_row_bytes`, `max_shared_strings`, `max_shared_strings_bytes`, `max_styles`, `max_sheets`, `max_xml_depth`) keep their documented defaults from [Security](security.md#reader-limits) and can be tuned via `ReaderLimits::with_max_*`.
