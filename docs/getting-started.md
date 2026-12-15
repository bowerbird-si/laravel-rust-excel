# Getting started

Install `laravel-rust-excel`, register `FastExcelServiceProvider`, and export and import your first XLSX spreadsheet in five minutes.

## Prerequisites

- Rust 1.99 or newer (edition 2024)
- A Laravel for Rust 0.3 application (or use `laravel-rust-excel-core` on its own for CLI tools and workers)

## Install

```shellscript
cargo add --git https://github.com/bowerbird-si/laravel-rust-excel laravel-rust-excel
```

For framework-free usage without `laravel-rust`:

```shellscript
cargo add --git https://github.com/bowerbird-si/laravel-rust-excel laravel-rust-excel-core
```

## Register the service provider

Add `FastExcelServiceProvider` when configuring your application. It discovers `ExcelConfig` from `EXCEL_*` environment variables, validates those defaults on boot, and binds `ExcelFactory` in the container.

```rust
use laravel::Application;
use laravel_rust_excel::{Cell, ExcelFactory, FastExcelServiceProvider, RowInput};

#[tokio::main(flavor = "current_thread")]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let directory = tempfile::tempdir()?;
    let app = Application::configure()
        .for_testing(directory.path())
        .with_providers(|providers| {
            providers.add(FastExcelServiceProvider::new());
        })
        .try_create()?;
    let excel = app.resolve::<ExcelFactory>().await.make();

    let path = excel.export(
        directory.path().join("orders.xlsx"),
        [RowInput::named([
            ("Order", Cell::from_string("A001", false)),
            ("Product", Cell::from_string("Notebook", false)),
        ])],
    )?;
    for row in excel.import(path)? {
        for (column, value) in row.iter() {
            println!("{column} = {value}");
        }
    }

    Ok(())
}
```

The same program lives in [`crates/laravel-rust-excel/examples/quickstart.rs`](../crates/laravel-rust-excel/examples/quickstart.rs) and prints:

```text
Order = A001
Product = Notebook
```

## Quick standalone usage

Outside a container, call `fastexcel()` or `FastExcel::new()` directly:

```rust
use laravel_rust_excel::{Cell, RowInput, fastexcel};

fn roundtrip(path: &std::path::Path) -> laravel_rust_excel::Result<usize> {
    let excel = fastexcel();
    excel.export(
        path,
        [RowInput::named([("Name", Cell::from_string("Jane", false))])],
    )?;
    Ok(excel.import(path)?.len())
}
```

## Next

- Tune CSV defaults and upload caps in [Configuration](configuration.md).
- See HTTP download, upload, styling, and chunked streaming recipes in the [Cookbook](cookbook.md).
- Review untrusted upload limits and formula neutralization in [Security](security.md).
