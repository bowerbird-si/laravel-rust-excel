//! Rust port of [rap2hpoutre/fast-excel](https://github.com/rap2hpoutre/fast-excel).
//!
//! Use [`FastExcel`] to import or export XLSX and CSV files, accept Laravel uploads,
//! and return streamed downloads. [`FastExcelServiceProvider`] adds application
//! defaults from [`ExcelConfig`].
//!
//! ```
//! use laravel_rust_excel::{Cell, RowInput, fastexcel};
//!
//! let directory = tempfile::tempdir()?;
//! let excel = fastexcel();
//! let path = excel.export(directory.path().join("orders.xlsx"), [
//!     RowInput::named([("Order", Cell::from_string("A001", false))]),
//! ])?;
//! assert_eq!(excel.import(path)?[0].get("Order").map(ToString::to_string).as_deref(), Some("A001"));
//! # Ok::<(), laravel_rust_excel::ExcelError>(())
//! ```
#![forbid(unsafe_code)]
#![deny(missing_docs)]

mod config;
mod download;
mod fast_excel;
mod provider;
mod sheet_collection;

pub use config::{ConfigError, ExcelConfig};
pub use fast_excel::{FastExcel, fastexcel};
pub use laravel_rust_excel_core::{
    Cell, CellValue, ColumnFormat, ExcelDateTime, ExcelDuration, ExcelError, ExportSheet, ImportedSheet,
    ImportedSheets, LazyRows, LimitKind, NamedRow, ReaderLimits, Result, Row, RowInput, SheetSelector,
    SpreadsheetFormat, csv, style, xlsx,
};
pub use provider::{ExcelFactory, FastExcelServiceProvider};
pub use sheet_collection::SheetCollection;

/// The version of this FastExcel adapter.
///
/// ```
/// assert!(!laravel_rust_excel::version().is_empty());
/// ```
pub fn version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

#[cfg(test)]
mod tests {
    #[test]
    fn version_is_set() {
        assert_eq!(super::version(), env!("CARGO_PKG_VERSION"));
    }
}
