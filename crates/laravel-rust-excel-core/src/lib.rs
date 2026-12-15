#![forbid(unsafe_code)]
#![deny(missing_docs)]

//! Framework-free spreadsheet I/O, corresponding to OpenSpout and FastExcel.

/// Spreadsheet cells and rows.
pub mod cell;
/// Streaming delimited text I/O.
pub mod csv;
/// FastExcel import and export.
pub mod engine;
/// Typed spreadsheet errors.
pub mod error;
/// Format detection and column coordinates.
pub mod format;
/// Spreadsheet formula handling.
pub mod formula;
/// Regular-file input validation.
pub mod fs_guard;
/// Bounds for reading untrusted spreadsheets.
pub mod limits;
/// OpenSpout-compatible cell styles.
pub mod style;
/// Streaming OOXML spreadsheet I/O.
pub mod xlsx;

pub use cell::{Cell, CellValue, ExcelDateTime, ExcelDuration, Row};
pub use engine::*;
pub use error::{ExcelError, LimitKind, Result};
pub use format::SpreadsheetFormat;
pub use limits::ReaderLimits;
