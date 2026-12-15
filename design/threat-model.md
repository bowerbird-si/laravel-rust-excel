# Threat model

`laravel-rust-excel` reads and writes XLSX and CSV spreadsheets for Laravel for Rust applications, porting the streaming engine of `openspout/openspout` and the Laravel import/export wrapper of `rap2hpoutre/fast-excel`. Untrusted uploaded spreadsheets are a high-risk input surface: XLSX files are ZIP archives containing XML documents, and exported spreadsheets are opened by spreadsheet software that evaluates formulas.

## Trust boundaries

| Trusted | Untrusted |
| --- | --- |
| Application configuration (`ReaderLimits`, `XlsxWriteOptions`, `CsvWriteOptions`, `FastExcel` builder settings) | Uploaded XLSX and CSV file bytes, ZIP metadata headers, entry names, XML documents, shared string tables, cell values, and client-supplied filenames / MIME types |
| Explicit `Cell::formula(...)` values constructed by application code | Plain string values supplied by users or database rows passed into exports |

Adversaries:

- A remote uploader submitting crafted XLSX archives: zip bombs (nested or high-ratio deflate streams, mismatched local/central-directory sizes, excessive entry counts), path-traversal ZIP entries (`../`, absolute paths, Windows separators, NUL bytes), XML entity expansion ("Billion Laughs"), external entity (XXE) declarations, deeply nested XML, oversized shared-string tables, excessive row/column counts, or sparse high-index cell references (`XFD1048576`) designed to trigger huge allocations.
- A remote uploader submitting crafted CSV files: huge single rows without newlines, massive column counts, invalid or mixed byte encodings, or NUL bytes.
- A user supplying spreadsheet cell values (`=CMD|...`, `+1+1`, `-2+3`, `@SUM(...)`, `\t=1+1`, `\r=1+1`, or leading whitespace followed by a trigger character) that are later exported to CSV or XLSX and opened by an administrator in Excel or LibreOffice (CSV / formula injection).
- A caller supplying an untrusted filename to `download(...)` containing CR/LF header injection, quotes, or path separators.

## Assets

- Server memory, disk, and CPU availability (DoS resistance during untrusted upload parsing and streaming export).
- Confidentiality of server files and internal networks (no XXE file/SSRF reads, no path traversal during ZIP reading, no symlink/FIFO hangs on uploaded files).
- Safety of end users opening exported spreadsheets (no unintended formula execution from plain string values).
- Integrity of HTTP responses (no header injection in `Content-Disposition` filenames).

## Threats and mitigations

| Threat | Mitigation | Where |
| --- | --- | --- |
| Zip bomb (decompression bomb, forged ZIP uncompressed size header, excessive entries) | `ReaderLimits` enforces hard caps on archive size (`max_archive_bytes`, default 50 MiB), ZIP entry count (`max_zip_entries`, default 1,000), per-entry uncompressed bytes (`max_uncompressed_entry_bytes`, default 100 MiB), total uncompressed bytes across the archive (`max_total_uncompressed_bytes`, default 250 MiB), and decompression ratio (`max_compression_ratio`, default 100x once an entry decompresses past 1 MiB). All byte counts are tracked incrementally while streaming through a bounded `Read` wrapper rather than trusting ZIP header fields. | `crates/laravel-rust-excel-core/src/limits.rs`, `crates/laravel-rust-excel-core/src/xlsx/zip_guard.rs` |
| ZIP entry or OOXML relationship path traversal (`../`, leading `/`, `\`, NUL) | Every ZIP entry name and every resolved `.rels` `Target` is normalized and validated to reject empty paths, NUL bytes, backslashes, leading slashes, Windows drive prefixes, `..` segments, and external relationship targets (`TargetMode="External"` for workbook/sheet/style/sharedStrings parts). | `crates/laravel-rust-excel-core/src/xlsx/zip_guard.rs` |
| XXE and XML entity expansion (Billion Laughs) | XML is parsed with `quick-xml`, which performs no external entity resolution and no DTD entity expansion. In addition, the XML reader wrapper rejects any `<!DOCTYPE` or `<!ENTITY` declaration (`Event::DocType`) on sight as `ExcelError::UnsafeXml`. | `crates/laravel-rust-excel-core/src/xlsx/xml_guard.rs` |
| Deep XML nesting or oversized XML tokens/cells | `XmlGuard` enforces `max_xml_depth` (default 64) and `max_cell_bytes` (default 1 MiB) on every XML part. | `crates/laravel-rust-excel-core/src/xlsx/xml_guard.rs` |
| Shared string table or style table memory exhaustion | `sharedStrings.xml` and `styles.xml` parsing enforce `max_shared_strings` (default 2,000,000), `max_shared_strings_bytes` (default 64 MiB), `max_styles` (default 65,536), and `max_sheets` (default 256) with checked arithmetic. | `crates/laravel-rust-excel-core/src/xlsx/reader.rs` |
| Sparse cell coordinate allocation attack (e.g. `<c r="XFD1048576">`) or huge row/column counts | Cell coordinates and row numbers are validated against `max_columns` (default 16,384) and `max_rows` (default 1,048,576) before allocating padding cells. Rows are streamed one at a time instead of loading entire sheets in memory when using `import_lazy` or streaming readers. | `crates/laravel-rust-excel-core/src/xlsx/reader.rs`, `crates/laravel-rust-excel-core/src/csv/reader.rs` |
| Unbounded CSV row or field memory exhaustion | CSV reader enforces `max_rows`, `max_columns`, `max_row_bytes` (default 4 MiB), and `max_cell_bytes` (default 1 MiB) while streaming line by line. | `crates/laravel-rust-excel-core/src/csv/reader.rs` |
| Formula injection (DDE / CSV injection) on export | `FastExcel` defaults to `escape_formulas = true` (safe by default). On XLSX export, plain string values are always written as literal text cells (`inlineStr` / shared string), never `<f>` formulas (callers must construct `Cell::formula(...)` explicitly for intentional formulas). On CSV export, string values whose first character or first non-whitespace character is `=`, `+`, `-`, `@`, `\t`, or `\r` are prefixed with `'` unless the caller explicitly disables protection via `escape_formulas(false)`. | `crates/laravel-rust-excel-core/src/formula.rs`, `crates/laravel-rust-excel-core/src/csv/writer.rs`, `crates/laravel-rust-excel-core/src/xlsx/writer.rs` |
| Blocking on FIFOs, device nodes, or symlinks when opening files | On Unix, file opens check `metadata.is_file()` via non-blocking open (`O_NONBLOCK`) and reject directories, FIFOs, sockets, and device nodes; uploaded file paths additionally use `O_NOFOLLOW`. | `crates/laravel-rust-excel-core/src/fs_guard.rs`, `crates/laravel-rust-excel/src/fast_excel.rs` |
| HTTP header injection in `download()` filenames | Download filenames are sanitized to strip CR, LF, NUL, and path components before building `laravel::http::Download`. | `crates/laravel-rust-excel/src/fast_excel.rs` |
| Memory safety and panics on malformed input | Every library crate sets `#![forbid(unsafe_code)]`, `#![deny(missing_docs)]`, `clippy::unwrap_used = "deny"`, and `clippy::expect_used = "deny"`. All parsers return typed `#[non_exhaustive]` errors. | `Cargo.toml`, `fuzz/` |

## Assumptions

- Applications configure framework upload size limits appropriately for their deployment alongside `ReaderLimits`.
- When callers explicitly construct `Cell::formula(...)` or call `.escape_formulas(false)`, they are responsible for validating that the input is trusted.
- Password-encrypted XLSX files (OLE/CFB Agile Encryption) are not supported in v0.1.0 and fail closed with `ExcelError::UnsupportedFeature`.

## Pre-release verification

Before releasing, run the independent `review-port` audit (`gpt-6.2-sol` at `high`), the independent security review (`gpt-6.2-astra` at `xhigh`), all unit/integration/conformance/security tests, and all fuzz targets over their committed seed corpora.
