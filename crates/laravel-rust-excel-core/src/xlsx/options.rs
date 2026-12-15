use crate::{ExcelError, ReaderLimits, Result};

/// OpenSpout XLSX reader options.
#[derive(Debug, Default, Clone)]
#[non_exhaustive]
pub struct XlsxReadOptions {
    /// Returns dates as formatted text.
    pub should_format_dates: bool,
    /// Includes blank and missing rows.
    pub should_preserve_empty_rows: bool,
    /// Loads merge ranges and pads the first row of each merge.
    pub should_load_merge_cells: bool,
    /// Limits for untrusted workbooks.
    pub limits: ReaderLimits,
}

/// OpenSpout XLSX workbook properties.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct WorkbookProperties {
    /// Workbook title.
    pub title: Option<String>,
    /// Subject.
    pub subject: Option<String>,
    /// Author or organization.
    pub creator: Option<String>,
    /// Keywords.
    pub keywords: Option<String>,
    /// Description.
    pub description: Option<String>,
    /// Category.
    pub category: Option<String>,
    /// Last editor.
    pub last_modified_by: Option<String>,
}

impl WorkbookProperties {
    /// Creates a workbook with no optional core metadata.
    pub const fn empty() -> Self {
        Self {
            title: None,
            subject: None,
            creator: None,
            keywords: None,
            description: None,
            category: None,
            last_modified_by: None,
        }
    }
}

impl Default for WorkbookProperties {
    fn default() -> Self {
        Self {
            title: Some("Untitled Spreadsheet".into()),
            creator: Some("OpenSpout".into()),
            last_modified_by: Some("OpenSpout".into()),
            ..Self::empty()
        }
    }
}

/// OpenSpout sheet view.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct SheetView {
    /// Right-to-left worksheet orientation.
    pub right_to_left: bool,
    /// Whether to display grid lines.
    pub show_grid_lines: bool,
    /// Number of frozen top rows.
    pub freeze_row: Option<u32>,
    /// Number of frozen left columns.
    pub freeze_col: Option<u32>,
    /// Zoom percentage.
    pub zoom: Option<u16>,
}

impl Default for SheetView {
    fn default() -> Self {
        Self {
            right_to_left: false,
            show_grid_lines: true,
            freeze_row: None,
            freeze_col: None,
            zoom: Some(100),
        }
    }
}

/// XLSX auto-filter range, such as `A2:C4`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AutoFilter(pub String);

/// XLSX merged cell range, such as `A1:C1`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MergeCell(pub String);

/// XLSX column width in character units.
pub type ColumnWidth = f64;

/// OpenSpout contiguous column specification.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct ColumnSpec {
    /// First one-based column.
    pub min: u32,
    /// Last one-based column.
    pub max: u32,
    /// Optional character width.
    pub width: Option<ColumnWidth>,
    /// Whether the columns are hidden.
    pub hidden: bool,
    /// Whether an outline group is collapsed.
    pub collapsed: bool,
    /// Outline depth.
    pub outline_level: u8,
}

impl ColumnSpec {
    /// Sets the width for the inclusive range of columns.
    pub fn new(min: u32, max: u32, width: Option<ColumnWidth>) -> Self {
        Self {
            min,
            max,
            width,
            hidden: false,
            collapsed: false,
            outline_level: 0,
        }
    }
}

/// Metadata for one worksheet.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct SheetMetadata {
    /// Worksheet name.
    pub name: String,
    /// Whether the sheet is visible.
    pub visible: bool,
    /// Whether the sheet is the initial active tab.
    pub active: bool,
    /// Per-range column settings.
    pub columns: Vec<ColumnSpec>,
    /// View and freeze panes.
    pub view: SheetView,
    /// Auto-filter range.
    pub auto_filter: Option<AutoFilter>,
    /// Merged ranges.
    pub merge_cells: Vec<MergeCell>,
}

impl SheetMetadata {
    /// Creates metadata for a visible sheet.
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            visible: true,
            active: false,
            columns: Vec::new(),
            view: SheetView::default(),
            auto_filter: None,
            merge_cells: Vec::new(),
        }
    }
}

/// OpenSpout XLSX writer options.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct XlsxWriteOptions {
    /// Whether text is written inline instead of using a shared string table.
    pub should_use_inline_strings: bool,
    /// Uses the 1904 serial date system.
    pub date_1904: bool,
    /// Default view for each worksheet.
    pub sheet_view: SheetView,
    /// Default column specifications.
    pub columns: Vec<ColumnSpec>,
    /// Core workbook properties.
    pub properties: WorkbookProperties,
    /// Optional ZIP deflate level (`0` for stored, `1..=9` for deflated; `None` uses default deflate).
    pub compression_level: Option<u8>,
    /// Maximum uncompressed worksheet XML bytes staged across the workbook.
    /// FastExcel downloads set this from the total uncompressed reader limit.
    pub max_staging_bytes: Option<u64>,
}

impl Default for XlsxWriteOptions {
    fn default() -> Self {
        Self {
            should_use_inline_strings: true,
            date_1904: false,
            sheet_view: SheetView::default(),
            columns: Vec::new(),
            properties: WorkbookProperties::default(),
            compression_level: None,
            max_staging_bytes: None,
        }
    }
}

/// Validates a proposed sheet title against Excel's naming rules and existing names.
pub fn validate_sheet_name(name: &str, existing: &[String]) -> Result<()> {
    let folded = name.to_lowercase();
    if name.is_empty()
        || name.chars().count() > 31
        || name.starts_with('\'')
        || name.ends_with('\'')
        || name
            .chars()
            .any(|c| c.is_control() || matches!(c, '\\' | '/' | '?' | '*' | ':' | '[' | ']'))
        || folded == "history"
        || existing.iter().any(|s| s.to_lowercase() == folded)
    {
        return Err(ExcelError::InvalidSheetName(name.into()));
    }
    Ok(())
}
