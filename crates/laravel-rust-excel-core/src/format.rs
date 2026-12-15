use std::{
    io::{Read, Seek, SeekFrom},
    path::Path,
};

use crate::{
    ExcelError, ReaderLimits, Result,
    xlsx::zip_guard::{GuardedZipArchive, OLE_MAGIC},
};

/// Formats recognized by FastExcel.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum SpreadsheetFormat {
    /// OOXML Excel workbook.
    Xlsx,
    /// Delimited text.
    Csv,
    /// OpenDocument spreadsheet, recognized for rejection.
    Ods,
}

fn extension(extension: &str) -> Option<SpreadsheetFormat> {
    match extension.trim_start_matches('.').to_ascii_lowercase().as_str() {
        "xlsx" => Some(SpreadsheetFormat::Xlsx),
        "csv" => Some(SpreadsheetFormat::Csv),
        "ods" => Some(SpreadsheetFormat::Ods),
        _ => None,
    }
}

fn mime(mime: &str) -> Option<SpreadsheetFormat> {
    match mime.split(';').next()?.trim().to_ascii_lowercase().as_str() {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" => Some(SpreadsheetFormat::Xlsx),
        "text/csv" | "application/csv" => Some(SpreadsheetFormat::Csv),
        "application/vnd.oasis.opendocument.spreadsheet" => Some(SpreadsheetFormat::Ods),
        _ => None,
    }
}

/// Selects a spreadsheet format from the filename suffix.
pub fn detect_format_from_path(path: &Path) -> Result<SpreadsheetFormat> {
    supported(
        path.extension()
            .and_then(|e| e.to_str())
            .and_then(extension)
            .ok_or_else(|| ExcelError::InvalidFormat("unknown filename extension".into()))?,
    )
}

fn supported(format: SpreadsheetFormat) -> Result<SpreadsheetFormat> {
    if format == SpreadsheetFormat::Ods {
        Err(ExcelError::UnsupportedFeature("OpenDocument spreadsheet".into()))
    } else {
        Ok(format)
    }
}

/// Sniffs a stream and optional extension and MIME hints, then restores its position.
pub fn detect_format_from_hints<R: Read + Seek>(
    reader: &mut R,
    suffix: Option<&str>,
    content_type: Option<&str>,
) -> Result<SpreadsheetFormat> {
    detect_with_limits(reader, suffix, content_type, ReaderLimits::default())
}

pub(crate) fn detect_with_limits<R: Read + Seek>(
    reader: &mut R,
    suffix: Option<&str>,
    content_type: Option<&str>,
    limits: ReaderLimits,
) -> Result<SpreadsheetFormat> {
    let by_extension = suffix.and_then(extension);
    let by_mime = content_type.and_then(mime);
    if [by_extension, by_mime].contains(&Some(SpreadsheetFormat::Ods)) {
        return supported(SpreadsheetFormat::Ods);
    }
    let position = reader.stream_position()?;
    let result = (|| {
        reader.rewind()?;
        let mut magic = Vec::new();
        (&mut *reader).take(8).read_to_end(&mut magic)?;
        if magic.starts_with(&OLE_MAGIC) {
            return Err(ExcelError::UnsupportedFeature(
                "encrypted or legacy Excel workbook".into(),
            ));
        }
        if magic.starts_with(b"PK\x03\x04") || magic.starts_with(b"PK\x05\x06") {
            reader.rewind()?;
            let mut archive = GuardedZipArchive::new(&mut *reader, limits)?;
            if archive.contains("mimetype") {
                let mut mime = Vec::new();
                archive.entry("mimetype")?.take(256).read_to_end(&mut mime)?;
                if mime.starts_with(b"application/vnd.oasis.opendocument.spreadsheet") {
                    return supported(SpreadsheetFormat::Ods);
                }
            }
            return Ok(SpreadsheetFormat::Xlsx);
        }
        Ok(by_extension.or(by_mime).unwrap_or(SpreadsheetFormat::Csv))
    })();
    reader.seek(SeekFrom::Start(position))?;
    result
}

/// Parses a one-based Excel column number or letter reference such as `AA`.
pub fn column_ref_to_index(reference: &str, max_columns: u64) -> Result<usize> {
    let invalid = || ExcelError::InvalidArgument(format!("invalid column reference: {reference}"));
    let n = if reference.bytes().all(|b| b.is_ascii_digit()) {
        reference.parse::<u64>().map_err(|_| invalid())?
    } else {
        reference.bytes().try_fold(0_u64, |index, b| {
            if !b.is_ascii_alphabetic() {
                return Err(invalid());
            }
            index
                .checked_mul(26)
                .and_then(|v| v.checked_add(u64::from(b.to_ascii_uppercase() - b'A' + 1)))
                .ok_or_else(invalid)
        })?
    };
    if n == 0 || n > max_columns {
        return Err(invalid());
    }
    usize::try_from(n).map_err(|_| invalid())
}

/// Converts a one-based column index to Excel letters, for example `27` to `AA`.
pub fn column_index_to_letters(mut index: usize) -> Result<String> {
    if index == 0 {
        return Err(ExcelError::InvalidArgument(
            "column index must be positive".into(),
        ));
    }
    let mut reversed = Vec::new();
    while index != 0 {
        index -= 1;
        reversed.push(char::from(b'A' + (index % 26) as u8));
        index /= 26;
    }
    Ok(reversed.into_iter().rev().collect())
}
