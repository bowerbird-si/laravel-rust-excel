# Security

Understand the trust boundaries, archive and XML defenses, reader limits, and formula-injection defaults enforced by `laravel-rust-excel`.

For vulnerability reporting and supported versions, see [SECURITY.md](../SECURITY.md). The full threat model lives in [design/threat-model.md](../design/threat-model.md).

## Trust boundaries

Uploaded spreadsheets are untrusted input: an XLSX file is a ZIP archive of XML parts, and exported spreadsheets are later opened by users in spreadsheet software that executes formulas.

- **Untrusted:** uploaded `.xlsx` and `.csv` bytes, ZIP central directory and local headers, ZIP entry names, `.rels` targets, XML documents, client filenames, and plain string values from users or database rows.
- **Trusted:** `ExcelConfig`, `ReaderLimits`, and explicit `Cell::formula(...)` values constructed by application code.

## Defenses enforced by default

### ZIP bomb and path-traversal protection

`XlsxReader` wraps archive reading in a bounded streaming reader that validates EOCD/ZIP64 footers before index allocation and measures actual decompressed bytes rather than trusting ZIP header fields:

- Rejects archives larger than `max_archive_bytes`, trailing bytes after EOCD, and any EOCD/ZIP64 directory candidate with more than `max_zip_entries`.
- Enforces `max_uncompressed_entry_bytes` per entry and `max_total_uncompressed_bytes` across the entire archive using checked arithmetic.
- Enforces `max_compression_ratio` (default 100x) once an entry decompresses beyond 1 MiB, avoiding false positives on tiny XML parts while stopping deflate bombs.
- Rejects duplicate resolved worksheet part paths across `<sheet>` declarations in `workbook.xml`.
- Validates every ZIP entry name (even unreferenced entries) to reject `..`, leading `/`, `\`, NUL bytes, and Windows drive prefixes. Consumed `.rels` targets (`_rels/.rels` and `xl/_rels/workbook.xml.rels` for workbook, worksheet, style, and shared-string parts) normalize ECMA-376 single-leading-slash package-root references (`/xl/worksheets/sheet1.xml` -> `xl/worksheets/sheet1.xml`) while rejecting `//`, `..`, `\`, NUL, drive prefixes, URI schemes, and `TargetMode="External"`.

### XXE and XML entity expansion protection

XML is parsed with `quick-xml`, which performs no external entity resolution and no DTD entity expansion. In addition, the XML reader guard rejects any `<!DOCTYPE` or `<!ENTITY` declaration (`Event::DocType`) on sight across every archive entry ending in `.xml` or `.rels` (case-insensitively) with `ExcelError::UnsafeXml`, caps nesting depth at `max_xml_depth`, caps decoded cell/token size at `max_cell_bytes`, and pre-classifies custom `styles.xml` number formats (capped at 1,024 bytes) once at load time.

### Formula injection neutralization on export

`FastExcel` defaults to `escape_formulas = true`:

- **Upload import safety:** `FastExcel` unwraps uploaded `CellValue::Formula` cells to their cached value (or `Empty`), so an application that imports an upload and re-exports it never emits active formulas from the upload.
- **XLSX exports:** plain string values are written as literal text cells (`inlineStr` or shared strings), never `<f>` formulas. Explicit `Cell::formula(...)` values continue to emit `<f>` when application code opts in.
- **CSV exports:** string values (and any formula values) whose first character or first character after leading UTF-8 BOM (`\u{FEFF}`) or ASCII whitespace is `=`, `+`, `-`, `@`, `\t`, or `\r` are prefixed with `'`, across headers, data rows, and transposed output. Numeric `CellValue::Int` and `CellValue::Float` values remain unprefixed numbers.

Disable only for trusted data with `.escape_formulas(false)` or `EXCEL_ESCAPE_FORMULAS=false`.

### File-open, staging, and download header safety

- On Unix, `open_regular_file` opens input files with `O_NONBLOCK` and checks `metadata.is_file()` before reading, rejecting directories, FIFOs, sockets, and device nodes without blocking. `import_uploaded` also sets `O_NOFOLLOW` on framework-managed temporary upload paths. Non-Unix platforms check `symlink_metadata().is_file()` before opening.
- `download` caps both the uncompressed worksheet staging file (`max_total_uncompressed_bytes`) during row writing and the final archive size (`max_archive_bytes`), and sanitizes filenames to strip CR, LF, NUL, quotes, control characters, and path separators before setting `Content-Disposition`.
- Shared headers (`Arc<[String]>`) and cumulative `max_materialized_bytes` / `max_materialized_cells` caps bound eager imports (including `import_sheets` and `transpose()`). Note that exports using shared strings (`should_use_inline_strings = false`), styles, or `transpose()` retain those tables or the transposed sheet in memory proportionally to unique strings, styles, or rows.

## Reader limits

| Limit | Default |
| --- | --- |
| `max_archive_bytes` | 50 MiB (`52_428_800`) |
| `max_zip_entries` | `1_000` |
| `max_uncompressed_entry_bytes` | 100 MiB (`104_857_600`) |
| `max_total_uncompressed_bytes` | 250 MiB (`262_144_000`) |
| `max_compression_ratio` | `100` (enforced past 1 MiB decompressed) |
| `max_rows` | `1_048_576` |
| `max_columns` | `16_384` |
| `max_cell_bytes` | 1 MiB (`1_048_576`) |
| `max_row_bytes` (CSV) | 4 MiB (`4_194_304`) |
| `max_materialized_bytes` | 64 MiB (`67_108_864`) |
| `max_materialized_cells` | `5_000_000` |
| `max_shared_strings` | `2_000_000` |
| `max_shared_strings_bytes` | 64 MiB (`67_108_864`) |
| `max_styles` | `65_536` |
| `max_sheets` | `256` |
| `max_xml_depth` | `64` |

## What your application must still do

- Enforce HTTP multipart upload size limits and authentication/authorization on import and export routes.
- Keep `EXCEL_ESCAPE_FORMULAS=true` whenever exported data includes user-controlled text.
- Use `import_lazy` / `import_lazy_uploaded` for large spreadsheets so application code processes rows incrementally rather than collecting every row in RAM.

## Fuzzing

Three libFuzzer targets (`parse_xlsx`, `parse_csv`, `parse_helpers`) with committed seed corpora live under `fuzz/`, and `crates/laravel-rust-excel-core/tests/security.rs` replays every committed seed during `cargo test`.
