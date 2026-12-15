use crate::{ExcelError, ReaderLimits, Result};

/// OpenSpout CSV reader options.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct CsvReadOptions {
    /// ASCII field separator.
    pub delimiter: u8,
    /// ASCII field enclosure.
    pub enclosure: u8,
    /// Optional PHP-style escape byte within enclosed fields.
    pub escape: Option<u8>,
    /// Encoding label, for example `"GBK"`.
    pub encoding: String,
    /// Whether to return blank lines.
    pub should_preserve_empty_rows: bool,
    /// Limits for untrusted input.
    pub limits: ReaderLimits,
}

impl Default for CsvReadOptions {
    fn default() -> Self {
        Self {
            delimiter: b',',
            enclosure: b'"',
            escape: None,
            encoding: "UTF-8".into(),
            should_preserve_empty_rows: false,
            limits: ReaderLimits::default(),
        }
    }
}

/// OpenSpout CSV writer options.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct CsvWriteOptions {
    /// ASCII field separator.
    pub delimiter: u8,
    /// ASCII field enclosure.
    pub enclosure: u8,
    /// Whether to write a UTF-8 byte order mark.
    pub should_add_bom: bool,
    /// Row terminator, normally LF or CRLF.
    pub eol: String,
    /// Whether to neutralize executable string fields.
    pub escape_formulas: bool,
}

impl Default for CsvWriteOptions {
    fn default() -> Self {
        Self {
            delimiter: b',',
            enclosure: b'"',
            should_add_bom: true,
            eol: "\n".into(),
            escape_formulas: true,
        }
    }
}

pub(super) fn validate(delimiter: u8, enclosure: u8, escape: Option<u8>) -> Result<()> {
    let valid = |b: u8| b.is_ascii() && !matches!(b, b'\r' | b'\n' | 0);
    if delimiter == enclosure
        || !valid(delimiter)
        || !valid(enclosure)
        || escape.is_some_and(|b| !valid(b) || b == enclosure || b == delimiter)
    {
        return Err(ExcelError::InvalidArgument("invalid CSV control bytes".into()));
    }
    Ok(())
}
