use std::io::{BufRead, BufReader, Read};

use encoding_rs::{Decoder, DecoderResult, Encoding};

use crate::{Cell, CellValue, ExcelError, LimitKind, Result, Row, error::check};

use super::{CsvReadOptions, options::validate};

struct Decoded<R> {
    input: BufReader<R>,
    decoder: Decoder,
    prefix: Vec<u8>,
    buf: [u8; 8192],
    position: usize,
    end: usize,
    eof: bool,
    latin1: bool,
}

impl<R: Read> Decoded<R> {
    fn new(mut input: R, label: &str) -> Result<Self> {
        let encoding =
            Encoding::for_label(label.as_bytes()).ok_or_else(|| ExcelError::Encoding(label.into()))?;
        let mut prefix = Vec::new();
        (&mut input).take(3).read_to_end(&mut prefix)?;
        let (encoding, skip) = Encoding::for_bom(&prefix).unwrap_or((encoding, 0));
        let latin1 = skip == 0
            && matches!(
                label.trim().to_ascii_lowercase().as_str(),
                "iso-8859-1" | "latin1" | "latin-1"
            );
        prefix.drain(..skip);
        Ok(Self {
            input: BufReader::new(input),
            decoder: encoding.new_decoder_without_bom_handling(),
            prefix,
            buf: [0; 8192],
            position: 0,
            end: 0,
            eof: false,
            latin1,
        })
    }

    fn next_byte(&mut self) -> Result<Option<u8>> {
        while self.position == self.end && !self.eof {
            let from_prefix = !self.prefix.is_empty();
            let source = if from_prefix {
                &self.prefix
            } else {
                self.input.fill_buf()?
            };
            let last = source.is_empty();
            let (status, used, written) = if self.latin1 {
                let mut written = 0;
                let mut used = 0;
                for &byte in source.iter().take(self.buf.len() / 2) {
                    written += char::from(byte).encode_utf8(&mut self.buf[written..]).len();
                    used += 1;
                }
                (DecoderResult::InputEmpty, used, written)
            } else {
                self.decoder
                    .decode_to_utf8_without_replacement(source, &mut self.buf, last)
            };
            if matches!(status, DecoderResult::Malformed(..)) {
                return Err(ExcelError::Encoding("invalid CSV byte sequence".into()));
            }
            if from_prefix {
                self.prefix.drain(..used);
            } else {
                self.input.consume(used);
            }
            self.position = 0;
            self.end = written;
            self.eof = last && status == DecoderResult::InputEmpty;
        }
        let byte = (self.position < self.end).then(|| self.buf[self.position]);
        self.position += usize::from(byte.is_some());
        Ok(byte)
    }
}

/// Streaming reader for OpenSpout-style CSV rows.
pub struct CsvReader<R> {
    input: Decoded<R>,
    options: CsvReadOptions,
    rows: u64,
    after_cr: bool,
    done: bool,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum State {
    Start,
    Bare,
    Quoted,
    Escaped,
    Closed,
}

impl<R: Read> CsvReader<R> {
    /// Opens a stream using OpenSpout's CSV options.
    pub fn new(input: R, options: CsvReadOptions) -> Result<Self> {
        validate(options.delimiter, options.enclosure, options.escape)?;
        Ok(Self {
            input: Decoded::new(input, &options.encoding)?,
            options,
            rows: 0,
            after_cr: false,
            done: false,
        })
    }

    fn push_cell(&self, cells: &mut Vec<Cell>, field: &mut Vec<u8>) -> Result<()> {
        check(
            LimitKind::Columns,
            cells.len() as u64 + 1,
            self.options.limits.max_columns,
        )?;
        let text =
            String::from_utf8(std::mem::take(field)).map_err(|e| ExcelError::Encoding(e.to_string()))?;
        cells.push(Cell::new(CellValue::String(text)));
        Ok(())
    }

    fn read_record(&mut self) -> Result<Option<Row>> {
        let limits = self.options.limits;
        let (delimiter, enclosure) = (self.options.delimiter, self.options.enclosure);
        let mut row_bytes = 0_u64;
        let mut field = Vec::new();
        let mut cells = Vec::new();
        let mut state = State::Start;
        loop {
            let byte = self.input.next_byte()?;
            if self.after_cr {
                self.after_cr = false;
                if byte == Some(b'\n') {
                    continue;
                }
            }
            let quoted = matches!(state, State::Quoted | State::Escaped);
            let line_end = !quoted && matches!(byte, Some(b'\r' | b'\n'));
            if line_end || byte.is_none() {
                if byte.is_none() && row_bytes == 0 {
                    return Ok(None);
                }
                if quoted {
                    return Err(ExcelError::InvalidFormat("unterminated CSV field".into()));
                }
                self.after_cr = byte == Some(b'\r');
                self.rows += 1;
                check(LimitKind::Rows, self.rows, limits.max_rows)?;
                if row_bytes == 0 {
                    check(LimitKind::Columns, 1, limits.max_columns)?;
                    return Ok(Some(Row::new(vec![Cell::default()])));
                }
                self.push_cell(&mut cells, &mut field)?;
                return Ok(Some(Row::new(cells)));
            }
            let Some(byte) = byte else {
                return Ok(None);
            };
            if byte == 0 {
                return Err(ExcelError::Encoding("NUL in CSV text".into()));
            }
            row_bytes += 1;
            check(LimitKind::RowBytes, row_bytes, limits.max_row_bytes)?;
            match state {
                State::Start if byte == enclosure => state = State::Quoted,
                State::Quoted if byte == enclosure => state = State::Closed,
                State::Closed if byte == enclosure => {
                    field.push(byte);
                    state = State::Quoted;
                }
                State::Quoted if Some(byte) == self.options.escape => {
                    field.push(byte);
                    state = State::Escaped;
                }
                State::Escaped => {
                    field.push(byte);
                    state = State::Quoted;
                }
                State::Start | State::Bare | State::Closed if byte == delimiter => {
                    self.push_cell(&mut cells, &mut field)?;
                    check(LimitKind::Columns, cells.len() as u64 + 1, limits.max_columns)?;
                    state = State::Start;
                }
                State::Closed => return Err(ExcelError::InvalidFormat("data after CSV enclosure".into())),
                State::Start | State::Bare => {
                    field.push(byte);
                    state = State::Bare;
                }
                State::Quoted => field.push(byte),
            }
            check(LimitKind::CellBytes, field.len() as u64, limits.max_cell_bytes)?;
        }
    }
}

impl<R: Read> Iterator for CsvReader<R> {
    type Item = Result<Row>;

    fn next(&mut self) -> Option<Self::Item> {
        while !self.done {
            match self.read_record() {
                Ok(Some(row)) if self.options.should_preserve_empty_rows || !row.is_empty() => {
                    return Some(Ok(row));
                }
                Ok(Some(_)) => {}
                Ok(None) => self.done = true,
                Err(error) => {
                    self.done = true;
                    return Some(Err(error));
                }
            }
        }
        None
    }
}
