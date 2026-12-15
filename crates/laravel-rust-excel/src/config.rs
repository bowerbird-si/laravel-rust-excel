use laravel::config::Section;
use laravel_rust_excel_core::csv::{CsvReadOptions, CsvReader};

use crate::{ExcelError, ReaderLimits};

/// Invalid application settings for FastExcel and its OpenSpout readers.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum ConfigError {
    /// A FastExcel `configureCsv` control must be a single ASCII byte.
    #[error("{0} must be a single ASCII byte")]
    CsvControl(&'static str),
    /// The FastExcel `configureCsv` settings cannot open a CSV reader.
    #[error("invalid CSV options: {0}")]
    Csv(#[source] ExcelError),
    /// An OpenSpout reader limit specified in the environment was zero.
    #[error("{0} must be greater than zero")]
    ZeroLimit(&'static str),
}

/// Application defaults for FastExcel, read from `EXCEL_*` environment variables.
///
/// ```
/// use laravel_rust_excel::{ExcelConfig, FastExcel};
///
/// let mut config = ExcelConfig::default();
/// config.csv_delimiter = ";".into();
/// let excel = FastExcel::from_config(&config)?;
/// # Ok::<(), laravel_rust_excel::ConfigError>(())
/// ```
#[derive(Debug, Clone, Section)]
#[non_exhaustive]
pub struct ExcelConfig {
    /// Neutralizes CSV formulas by default, like FastExcel `escapeFormulas`.
    #[env("EXCEL_ESCAPE_FORMULAS", default = true)]
    pub escape_formulas: bool,

    /// CSV separator, the FastExcel `configureCsv` delimiter (default comma).
    #[env("EXCEL_CSV_DELIMITER", default = ",".to_owned())]
    pub csv_delimiter: String,

    /// CSV quote character, the FastExcel `configureCsv` enclosure (default double quote).
    #[env("EXCEL_CSV_ENCLOSURE", default = "\"".to_owned())]
    pub csv_enclosure: String,

    /// Import encoding, the FastExcel `configureCsv` encoding (default UTF-8).
    #[env("EXCEL_CSV_ENCODING", default = "UTF-8".to_owned())]
    pub csv_encoding: String,

    /// Writes a UTF-8 BOM, the FastExcel `configureCsv` BOM option (default true).
    #[env("EXCEL_CSV_BOM", default = true)]
    pub csv_bom: bool,

    /// Maximum compressed XLSX input and generated download size in bytes.
    #[env("EXCEL_MAX_ARCHIVE_BYTES", default = ReaderLimits::default().max_archive_bytes())]
    pub max_archive_bytes: u64,

    /// Maximum worksheet row count or coordinate accepted by the reader.
    #[env("EXCEL_MAX_ROWS", default = ReaderLimits::default().max_rows())]
    pub max_rows: u64,

    /// Maximum worksheet column count or coordinate accepted by the reader.
    #[env("EXCEL_MAX_COLUMNS", default = ReaderLimits::default().max_columns())]
    pub max_columns: u64,

    /// Maximum decoded bytes in a cell or XML token.
    #[env("EXCEL_MAX_CELL_BYTES", default = ReaderLimits::default().max_cell_bytes())]
    pub max_cell_bytes: u64,

    /// Maximum bytes materialized by an eager FastExcel import.
    #[env("EXCEL_MAX_MATERIALIZED_BYTES", default = ReaderLimits::default().max_materialized_bytes())]
    pub max_materialized_bytes: u64,

    /// Maximum total uncompressed bytes across XLSX archive entries.
    #[env("EXCEL_MAX_UNCOMPRESSED_BYTES", default = ReaderLimits::default().max_total_uncompressed_bytes())]
    pub max_uncompressed_bytes: u64,
}

impl ExcelConfig {
    /// Validates the FastExcel CSV defaults and spreadsheet reader limits.
    pub fn validate(&self) -> Result<(), ConfigError> {
        self.validated_csv().map(|_| ())
    }

    /// Builds the OpenSpout reader limits, retaining defaults for caps without an environment key.
    pub fn reader_limits(&self) -> ReaderLimits {
        ReaderLimits::default()
            .with_max_archive_bytes(self.max_archive_bytes)
            .with_max_rows(self.max_rows)
            .with_max_columns(self.max_columns)
            .with_max_cell_bytes(self.max_cell_bytes)
            .with_max_materialized_bytes(self.max_materialized_bytes)
            .with_max_total_uncompressed_bytes(self.max_uncompressed_bytes)
    }

    pub(crate) fn validated_csv(&self) -> Result<(u8, u8), ConfigError> {
        for (setting, value) in [
            ("EXCEL_MAX_ARCHIVE_BYTES", self.max_archive_bytes),
            ("EXCEL_MAX_ROWS", self.max_rows),
            ("EXCEL_MAX_COLUMNS", self.max_columns),
            ("EXCEL_MAX_CELL_BYTES", self.max_cell_bytes),
            ("EXCEL_MAX_MATERIALIZED_BYTES", self.max_materialized_bytes),
            ("EXCEL_MAX_UNCOMPRESSED_BYTES", self.max_uncompressed_bytes),
        ] {
            if value == 0 {
                return Err(ConfigError::ZeroLimit(setting));
            }
        }

        let delimiter = control_byte(&self.csv_delimiter, "EXCEL_CSV_DELIMITER")?;
        let enclosure = control_byte(&self.csv_enclosure, "EXCEL_CSV_ENCLOSURE")?;
        let mut options = CsvReadOptions::default();
        options.delimiter = delimiter;
        options.enclosure = enclosure;
        options.encoding.clone_from(&self.csv_encoding);
        CsvReader::new(&[][..], options).map_err(ConfigError::Csv)?;
        Ok((delimiter, enclosure))
    }
}

fn control_byte(value: &str, setting: &'static str) -> Result<u8, ConfigError> {
    match value.as_bytes() {
        [byte] if byte.is_ascii() => Ok(*byte),
        _ => Err(ConfigError::CsvControl(setting)),
    }
}
