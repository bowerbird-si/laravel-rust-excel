# Changelog

All notable changes to this package. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow the package standards'
versioning rules: while the version is `0.x`, a minor release may break, a patch never does.

## [Unreleased]

## [0.4.0] - 2026-12-27

Requires `laravel-rust` 0.7 (was 0.5).

### Changed

- **Breaking:** requires `laravel-rust` 0.7 (was 0.5).

### Migration from 0.3
Update both dependencies if you use the Laravel adapter.
Before:

```toml
[dependencies]
laravel-rust = "0.5"
laravel-rust-excel = "0.3"
```

After:

```toml
[dependencies]
laravel-rust = "0.7"
laravel-rust-excel = "0.4"
```

If you use only `laravel-rust-excel-core`, update it to `"0.4"`. The core crate remains independent of Laravel.

## [0.3.0] - 2026-12-23

Requires `laravel-rust` 0.5 (was 0.4).

### Changed

- **Breaking:** requires `laravel-rust` 0.5 (was 0.4).

### Added

- A Discord community badge, a "Questions and help" contact in the issue chooser and `SUPPORT.md`.

### Fixed

- The install commands and requirement lines in the README and the guides name the current versions.

### Migration from 0.2

Update both dependencies if you use the Laravel adapter.

Before:

```toml
[dependencies]
laravel-rust = "0.4"
laravel-rust-excel = "0.2"
```

After:

```toml
[dependencies]
laravel-rust = "0.5"
laravel-rust-excel = "0.3"
```

If you use only `laravel-rust-excel-core`, update it to `"0.3"`. The core crate remains independent of Laravel.

## [0.2.0] - 2026-12-17

Requires `laravel-rust` 0.4 (was 0.3).

### Changed

- **Breaking:** requires `laravel-rust` 0.4 (was 0.3).

### Migration from 0.1

Update both dependencies if you use the Laravel adapter.

Before:

```toml
[dependencies]
laravel-rust = "0.3"
laravel-rust-excel = "0.1"
```

After:

```toml
[dependencies]
laravel-rust = "0.4"
laravel-rust-excel = "0.2"
```

If you use only `laravel-rust-excel-core`, update it to `"0.2"`. The core crate remains independent of Laravel.

## [0.1.0] - 2026-12-15

Requires `laravel-rust` 0.3.

### Added

- Framework-free `laravel-rust-excel-core` crate providing streaming XLSX (OOXML) and RFC 4180 CSV readers and writers with typed cells (`Empty`, `String`, `Int`, `Float`, `Bool`, `DateTime`, `DateInterval`, `Formula`, `Error`), inline and shared strings, 1900 and 1904 date systems, cell and row styles, column widths and outline metadata, `SheetView` (freeze panes, right-to-left, grid lines), `AutoFilter`, merged cells, workbook properties, and multi-encoding CSV conversion.
- Laravel adapter crate `laravel-rust-excel` porting `rap2hpoutre/fast-excel` v5.18.0: `FastExcel`, `SheetCollection`, `fastexcel()`, `FastExcelServiceProvider`, `ExcelConfig` (`EXCEL_*` environment variables), `UploadedFile` import with format sniffing, lazy streaming imports, styled and auto-sized exports, and streamed `laravel::http::Download` responses with sanitized filenames.
- Security controls for untrusted uploads and exports: `ReaderLimits` (archive size, ZIP entry count with strict EOCD/ZIP64 precheck, per-entry and total uncompressed bytes, compression ratio, row/column/cell/row-byte caps, shared strings and styles caps, cumulative materialized byte/cell caps, XML nesting depth, and worksheet staging quota), DTD/XXE rejection, ZIP/relationship path-traversal protection with ECMA-376 package-root normalization, duplicate worksheet rejection, regular-file open guards (`O_NONBLOCK` / `O_NOFOLLOW`), and safe-by-default formula neutralization (`escape_formulas = true` with upload formula unwrapping and BOM/ASCII-whitespace CSV trigger escaping).
- Pinned PHP parity oracle (`rap2hpoutre/fast-excel` v5.18.0 and `openspout/openspout` v5.16.0) with 38 conformance fixtures, 3 libFuzzer targets with 18 committed seed files, user documentation, and threat model.

### Security

- Defaults `escape_formulas` to `true` (unlike PHP's `false`), unwraps imported formula cells to cached values on FastExcel import, and prefixes CSV formula-trigger strings with `'`.
- Defers ODS, password-encrypted XLSX, data validation/comments/images, automatic sheet rollover, print layout, and workbook/sheet protection to future releases; ODS and encrypted XLSX fail closed with `ExcelError::UnsupportedFeature`.
