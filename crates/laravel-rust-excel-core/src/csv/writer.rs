use std::io::Write;

use crate::{CellValue, ExcelError, Result, Row, formula::escape_csv_formula};

use super::{CsvWriteOptions, options::validate};

/// Streaming writer for OpenSpout-style CSV rows.
pub struct CsvWriter<W> {
    output: W,
    options: CsvWriteOptions,
}

impl<W: Write> CsvWriter<W> {
    /// Starts a CSV document and writes its optional byte order mark.
    pub fn new(mut output: W, options: CsvWriteOptions) -> Result<Self> {
        validate(options.delimiter, options.enclosure, None)?;
        if options.eol.is_empty() {
            return Err(ExcelError::InvalidArgument("empty CSV row terminator".into()));
        }
        if options.should_add_bom {
            output.write_all(b"\xef\xbb\xbf")?;
        }
        Ok(Self { output, options })
    }

    /// Writes one OpenSpout row.
    pub fn write_row(&mut self, row: &Row) -> Result<()> {
        for (index, cell) in row.cells.iter().enumerate() {
            if index != 0 {
                self.output.write_all(&[self.options.delimiter])?;
            }
            if let CellValue::String(text) | CellValue::Error(text) = &cell.value {
                if self.options.escape_formulas {
                    self.field(&escape_csv_formula(text))?;
                } else {
                    self.field(text)?;
                }
            } else {
                self.field(&cell.value.to_string())?;
            }
        }
        self.output.write_all(self.options.eol.as_bytes())?;
        Ok(())
    }

    fn field(&mut self, text: &str) -> Result<()> {
        let enclosure = self.options.enclosure;
        let quote = text.bytes().any(|b| {
            b == enclosure || b == self.options.delimiter || matches!(b, b'\n' | b'\r' | b'\t' | b' ' | b'\\')
        });
        if quote {
            self.output.write_all(&[enclosure])?;
            for (index, segment) in text.as_bytes().split(|&b| b == enclosure).enumerate() {
                if index != 0 {
                    self.output.write_all(&[enclosure, enclosure])?;
                }
                self.output.write_all(segment)?;
            }
            self.output.write_all(&[enclosure])?;
        } else {
            self.output.write_all(text.as_bytes())?;
        }
        Ok(())
    }

    /// Flushes the CSV document and returns its destination.
    pub fn finish(mut self) -> Result<W> {
        self.output.flush()?;
        Ok(self.output)
    }
}
