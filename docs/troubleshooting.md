# Troubleshooting

Diagnose common `ExcelError` and `ConfigError` failures, encoding issues, and CSV/XLSX formatting differences.

## Error reference

| Symptom / error | Cause | Fix |
| --- | --- | --- |
| `ExcelError::LimitExceeded { kind, limit }` | An input spreadsheet or generated download exceeded a cap in `ReaderLimits` (for example `MaxArchiveBytes`, `MaxRows`, `MaxColumns`, `MaxCellBytes`, `MaxRowBytes`, `MaxTotalUncompressedBytes`, `MaxSharedStrings`, `MaxXmlDepth`). | Check whether the file is legitimately larger than the default cap; if so, raise the specific cap via `EXCEL_MAX_*` or `FastExcel::limits(ReaderLimits::default().with_max_*(...))`. |
| `ExcelError::ZipBomb` | A ZIP entry exceeded `max_compression_ratio` (default 100x past 1 MiB decompressed) or declared mismatched compressed/uncompressed headers. | Reject the untrusted upload. If a known trusted sparse report triggers the ratio cap, raise `with_max_compression_ratio(...)` only for that trusted path. |
| `ExcelError::UnsafeXml` | An XML part inside the XLSX archive contained a `<!DOCTYPE` or `<!ENTITY` declaration. | Reject the file; standard spreadsheets never require DTD declarations. |
| `ExcelError::PathTraversal(_)` | A ZIP entry name contained `..`, a leading `/`, `\`, NUL bytes, or a drive prefix; or a consumed `.rels` target contained `..`, `//`, `\`, NUL bytes, a URI scheme, or `TargetMode="External"`. | Reject the file; it is malformed or crafted. |
| `ExcelError::UnsupportedFeature(_)` | Input or output requested `.ods`, the uploaded `.xlsx` starts with an OLE2/CFB header (password-encrypted workbook), `import_lazy` was combined with `transpose()`, or multi-sheet export targeted `.csv`. | Convert to `.xlsx` or `.csv`, decrypt the workbook before importing, use eager `import` with `transpose()`, or export multi-sheet workbooks to `.xlsx`. |
| `ExcelError::InvalidSheetName(_)` | Sheet title is empty, longer than 31 characters, contains `\ / ? * : [ ]` or control characters, starts or ends with `'`, is `"History"`, or duplicates an existing sheet name (case-insensitively). | Rename the sheet to satisfy Excel's naming rules before calling `export_sheets` or `start_sheet`. |
| `ExcelError::SheetNotFound(_)` | `FastExcel::sheet(index_or_name)` requested a 1-based index or sheet name not present in the workbook. | Inspect available sheet names via `import_sheets` with `with_sheets_names()` or verify the 1-based index. |
| `ExcelError::Encoding(_)` | CSV input bytes are not valid for the configured encoding (or contain NUL bytes in UTF-8/single-byte CSV). | Call `.configure_csv(delimiter, enclosure, "GBK", bom)` (or `"ISO-8859-1"`, `"UTF-16LE"`, `"Windows-1252"`) matching the file's real encoding. |
| `ExcelError::InvalidArgument(_)` | Invalid argument such as empty or duplicate `only_columns`, invalid column reference, or out-of-range `auto_size_columns` bounds (`max <= 0`, `max > 255`, `min < 0`, or `min > max`). | Fix the option arguments before calling import or export. |
| `ConfigError::CsvControl` / `ConfigError::ZeroLimit` | `EXCEL_CSV_DELIMITER` or `EXCEL_CSV_ENCLOSURE` is not one ASCII byte, or an `EXCEL_MAX_*` env variable is `0`. | Fix the `EXCEL_*` environment variable before booting the application. |

## Frequently asked questions

### Why do CSV strings starting with `=`, `+`, `-`, or `@` get a leading `'`?

`escape_formulas` is `true` by default to prevent spreadsheet formula injection when exported CSV files are opened in Excel or LibreOffice. Numeric `CellValue::Int` and `CellValue::Float` values are never prefixed. If you are generating a trusted internal CSV and want unescaped text, call `.escape_formulas(false)`.

### Why does a 1900 date before March 1 read back one day earlier?

Excel's 1900 date system includes a non-existent leap day `1900-02-29` (serial `60`). OpenSpout's reader uses `1899-12-30` as its base date unconditionally, so serial `59` (`1900-02-28`) reads as `1900-02-27`, matching the PHP parity fixtures. Dates from `1900-03-01` onward and all 1904-system dates round-trip identically.

### Why did an extensionless uploaded file fail to detect as XLSX?

Format sniffing checks `client_extension()`, MIME type (`spreadsheetml`, `officedocument`, `csv`), and then the first bytes (`PK` magic bytes for ZIP). If an uploaded file is neither a valid ZIP archive nor valid delimited text in the configured encoding, reading fails closed with `ExcelError::InvalidFormat` or `ExcelError::Encoding`.
