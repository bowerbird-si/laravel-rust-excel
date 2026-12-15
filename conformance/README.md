# PHP conformance fixtures

PHP is the oracle for `laravel-rust-excel` and its Go tandem twin `laravel-go-excel`.

## Layout

- `conformance/php-openspout/`: Composer project pinning `openspout/openspout` `v5.16.0` and generating `conformance/fixtures/openspout-xlsx.json`, `conformance/fixtures/openspout-csv.json`, and canonical STORE-mode `.xlsx` files under `conformance/fixtures/xlsx/`.
- `conformance/php/`: Composer project pinning `rap2hpoutre/fast-excel` `v5.18.0` (with `illuminate/support` and `symfony/http-foundation`) and generating `conformance/fixtures/fastexcel-export.json`, `conformance/fixtures/fastexcel-import.json`, canonical `.xlsx` files, and `conformance/fixtures/manifest.json`.
- `conformance/php-common/deterministic_zip.php`: canonicalizes PHP-generated XLSX archives to deterministic STORE-mode ZIP files with frozen `docProps/core.xml` timestamps so `scripts/kit parity check` is byte-for-byte deterministic across environments.

## Case count rule

`[fixtures] count` in `parity.toml` equals `total_cases` in `conformance/fixtures/manifest.json`: the sum of `cases` array lengths across `openspout-xlsx.json`, `openspout-csv.json`, `fastexcel-export.json`, and `fastexcel-import.json`.

## Regenerating

```sh
scripts/kit parity regenerate
scripts/kit parity check
```
