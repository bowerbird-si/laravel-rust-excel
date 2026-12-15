/// Resource limits for spreadsheet input.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct ReaderLimits {
    /// Maximum archive size in bytes.
    pub max_archive_bytes: u64,
    /// Maximum number of ZIP entries.
    pub max_zip_entries: u64,
    /// Maximum uncompressed bytes per ZIP entry.
    pub max_uncompressed_entry_bytes: u64,
    /// Maximum uncompressed bytes across ZIP entries.
    pub max_total_uncompressed_bytes: u64,
    /// Maximum compression ratio for entries over one MiB.
    pub max_compression_ratio: u64,
    /// Maximum number of rows.
    pub max_rows: u64,
    /// Maximum number of columns.
    pub max_columns: u64,
    /// Maximum bytes per cell.
    pub max_cell_bytes: u64,
    /// Maximum bytes per row.
    pub max_row_bytes: u64,
    /// Maximum number of shared strings.
    pub max_shared_strings: u64,
    /// Maximum bytes in the shared string table.
    pub max_shared_strings_bytes: u64,
    /// Maximum number of styles.
    pub max_styles: u64,
    /// Maximum number of sheets.
    pub max_sheets: u64,
    /// Maximum bytes retained or allocated for an eager FastExcel import.
    pub max_materialized_bytes: u64,
    /// Maximum cell slots built by an eager FastExcel import, including padding.
    pub max_materialized_cells: u64,
    /// Maximum XML nesting depth.
    pub max_xml_depth: u64,
}

impl Default for ReaderLimits {
    fn default() -> Self {
        Self {
            max_archive_bytes: 50 * 1024 * 1024,
            max_zip_entries: 1_000,
            max_uncompressed_entry_bytes: 100 * 1024 * 1024,
            max_total_uncompressed_bytes: 250 * 1024 * 1024,
            max_compression_ratio: 100,
            max_rows: 1_048_576,
            max_columns: 16_384,
            max_cell_bytes: 1024 * 1024,
            max_row_bytes: 4 * 1024 * 1024,
            max_shared_strings: 2_000_000,
            max_shared_strings_bytes: 64 * 1024 * 1024,
            max_styles: 65_536,
            max_sheets: 256,
            max_materialized_bytes: 64 * 1024 * 1024,
            max_materialized_cells: 5_000_000,
            max_xml_depth: 64,
        }
    }
}

impl ReaderLimits {
    /// Returns the maximum archive size in bytes.
    pub fn max_archive_bytes(&self) -> u64 {
        self.max_archive_bytes
    }
    /// Sets the maximum archive size in bytes.
    pub fn with_max_archive_bytes(mut self, value: u64) -> Self {
        self.max_archive_bytes = value;
        self
    }
    /// Returns the maximum number of ZIP entries.
    pub fn max_zip_entries(&self) -> u64 {
        self.max_zip_entries
    }
    /// Sets the maximum number of ZIP entries.
    pub fn with_max_zip_entries(mut self, value: u64) -> Self {
        self.max_zip_entries = value;
        self
    }
    /// Returns the maximum uncompressed bytes per ZIP entry.
    pub fn max_uncompressed_entry_bytes(&self) -> u64 {
        self.max_uncompressed_entry_bytes
    }
    /// Sets the maximum uncompressed bytes per ZIP entry.
    pub fn with_max_uncompressed_entry_bytes(mut self, value: u64) -> Self {
        self.max_uncompressed_entry_bytes = value;
        self
    }
    /// Returns the maximum uncompressed bytes across ZIP entries.
    pub fn max_total_uncompressed_bytes(&self) -> u64 {
        self.max_total_uncompressed_bytes
    }
    /// Sets the maximum uncompressed bytes across ZIP entries.
    pub fn with_max_total_uncompressed_bytes(mut self, value: u64) -> Self {
        self.max_total_uncompressed_bytes = value;
        self
    }
    /// Returns the maximum compression ratio for entries over one MiB.
    pub fn max_compression_ratio(&self) -> u64 {
        self.max_compression_ratio
    }
    /// Sets the maximum compression ratio for entries over one MiB.
    pub fn with_max_compression_ratio(mut self, value: u64) -> Self {
        self.max_compression_ratio = value;
        self
    }
    /// Returns the maximum number of rows.
    pub fn max_rows(&self) -> u64 {
        self.max_rows
    }
    /// Sets the maximum number of rows.
    pub fn with_max_rows(mut self, value: u64) -> Self {
        self.max_rows = value;
        self
    }
    /// Returns the maximum number of columns.
    pub fn max_columns(&self) -> u64 {
        self.max_columns
    }
    /// Sets the maximum number of columns.
    pub fn with_max_columns(mut self, value: u64) -> Self {
        self.max_columns = value;
        self
    }
    /// Returns the maximum bytes per cell.
    pub fn max_cell_bytes(&self) -> u64 {
        self.max_cell_bytes
    }
    /// Sets the maximum bytes per cell.
    pub fn with_max_cell_bytes(mut self, value: u64) -> Self {
        self.max_cell_bytes = value;
        self
    }
    /// Returns the maximum bytes per row.
    pub fn max_row_bytes(&self) -> u64 {
        self.max_row_bytes
    }
    /// Sets the maximum bytes per row.
    pub fn with_max_row_bytes(mut self, value: u64) -> Self {
        self.max_row_bytes = value;
        self
    }
    /// Returns the maximum number of shared strings.
    pub fn max_shared_strings(&self) -> u64 {
        self.max_shared_strings
    }
    /// Sets the maximum number of shared strings.
    pub fn with_max_shared_strings(mut self, value: u64) -> Self {
        self.max_shared_strings = value;
        self
    }
    /// Returns the maximum bytes in the shared string table.
    pub fn max_shared_strings_bytes(&self) -> u64 {
        self.max_shared_strings_bytes
    }
    /// Sets the maximum bytes in the shared string table.
    pub fn with_max_shared_strings_bytes(mut self, value: u64) -> Self {
        self.max_shared_strings_bytes = value;
        self
    }
    /// Returns the maximum number of styles.
    pub fn max_styles(&self) -> u64 {
        self.max_styles
    }
    /// Sets the maximum number of styles.
    pub fn with_max_styles(mut self, value: u64) -> Self {
        self.max_styles = value;
        self
    }
    /// Returns the maximum number of sheets.
    pub fn max_sheets(&self) -> u64 {
        self.max_sheets
    }
    /// Sets the maximum number of sheets.
    pub fn with_max_sheets(mut self, value: u64) -> Self {
        self.max_sheets = value;
        self
    }
    /// Returns the eager FastExcel import byte budget.
    pub fn max_materialized_bytes(&self) -> u64 {
        self.max_materialized_bytes
    }
    /// Sets the eager FastExcel import byte budget, for example to 32 MiB.
    pub fn with_max_materialized_bytes(mut self, value: u64) -> Self {
        self.max_materialized_bytes = value;
        self
    }
    /// Returns the eager FastExcel import cell budget.
    pub fn max_materialized_cells(&self) -> u64 {
        self.max_materialized_cells
    }
    /// Sets the eager FastExcel import cell budget, for example to 100,000 cells.
    pub fn with_max_materialized_cells(mut self, value: u64) -> Self {
        self.max_materialized_cells = value;
        self
    }
    /// Returns the maximum XML nesting depth.
    pub fn max_xml_depth(&self) -> u64 {
        self.max_xml_depth
    }
    /// Sets the maximum XML nesting depth.
    pub fn with_max_xml_depth(mut self, value: u64) -> Self {
        self.max_xml_depth = value;
        self
    }
}
