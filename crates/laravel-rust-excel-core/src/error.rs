use thiserror::Error;

/// Resource limited by the spreadsheet reader.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum LimitKind {
    /// Input archive length.
    ArchiveBytes,
    /// Number of archive entries.
    ZipEntries,
    /// Uncompressed bytes in one entry.
    UncompressedEntryBytes,
    /// Uncompressed bytes across entries.
    TotalUncompressedBytes,
    /// Row count or coordinate.
    Rows,
    /// Column count or coordinate.
    Columns,
    /// Bytes in a cell or XML token.
    CellBytes,
    /// Bytes in a row.
    RowBytes,
    /// Entries in the shared string table.
    SharedStrings,
    /// Bytes in the shared string table.
    SharedStringsBytes,
    /// Entries in a style table.
    Styles,
    /// Sheets in the workbook.
    Sheets,
    /// Bytes materialized by an eager FastExcel import.
    MaxMaterializedBytes,
    /// Cell slots materialized by an eager FastExcel import.
    MaxMaterializedCells,
    /// Nested XML elements.
    XmlDepth,
}

/// Failure during spreadsheet input or output.
#[derive(Debug, Error)]
#[non_exhaustive]
pub enum ExcelError {
    /// File or stream I/O failed.
    #[error(transparent)]
    Io(#[from] std::io::Error),
    /// An option or coordinate was invalid.
    #[error("invalid argument: {0}")]
    InvalidArgument(String),
    /// The worksheet name is invalid or already used.
    #[error("invalid sheet name: {0}")]
    InvalidSheetName(String),
    /// The selected worksheet does not exist.
    #[error("sheet not found: {0}")]
    SheetNotFound(String),
    /// The input is not a valid spreadsheet.
    #[error("invalid spreadsheet format: {0}")]
    InvalidFormat(String),
    /// The spreadsheet uses an unsupported feature.
    #[error("unsupported feature: {0}")]
    UnsupportedFeature(String),
    /// An XML declaration or reference is unsafe.
    #[error("unsafe XML")]
    UnsafeXml,
    /// An archive entry or relationship has an unsafe path.
    #[error("unsafe archive path: {0}")]
    PathTraversal(String),
    /// An entry exceeds the permitted compression ratio.
    #[error("excessive archive compression ratio")]
    ZipBomb,
    /// A configured resource cap was reached.
    #[error("{kind:?} exceeds limit {limit}")]
    LimitExceeded {
        /// Resource whose cap was exceeded.
        kind: LimitKind,
        /// Configured cap.
        limit: u64,
    },
    /// XML syntax or decoding error.
    #[error(transparent)]
    Xml(#[from] quick_xml::Error),
    /// ZIP processing error.
    #[error(transparent)]
    Zip(#[from] zip::result::ZipError),
    /// Unsupported encoding or invalid encoded text.
    #[error("encoding error: {0}")]
    Encoding(String),
    /// Invalid hexadecimal color.
    #[error("invalid color: {0}")]
    InvalidColor(String),
}

/// Result returned by spreadsheet operations.
pub type Result<T> = std::result::Result<T, ExcelError>;

pub(crate) fn check(kind: LimitKind, value: u64, limit: u64) -> Result<()> {
    if value > limit {
        return Err(ExcelError::LimitExceeded { kind, limit });
    }
    Ok(())
}
