# Laravel Rust Excel

Rust port of `rap2hpoutre/fast-excel` and `openspout/openspout` for streaming XLSX and CSV import, export, and HTTP downloads in Laravel for Rust.

Community package, not affiliated with Laravel.

## Reading order

| If you want to... | Read |
| --- | --- |
| Install the crate and run your first export and import | [Getting started](getting-started.md) |
| Set `EXCEL_*` environment variables and reader limits | [Configuration](configuration.md) |
| Copy end-to-end handlers for uploads, downloads, styles, and large files | [Cookbook](cookbook.md) |
| Map PHP `FastExcel` and `OpenSpout` calls to Rust | [Migrating from PHP](migrating-from-php.md) |
| Diagnose `ExcelError` and `ConfigError` failures | [Troubleshooting](troubleshooting.md) |
| Review ZIP bomb, XXE, limit, and formula-injection defenses | [Security](security.md) |
