use std::io::{self, BufRead, Read};

use quick_xml::{
    Reader,
    events::{BytesStart, Event},
};

use crate::{ExcelError, LimitKind, ReaderLimits, Result, error::check};

// A parser event must fit before quick-xml is allowed to grow its scratch buffer.
struct EventBudget<B> {
    input: B,
    remaining: u64,
    exhausted: bool,
}

impl<B: BufRead> BufRead for EventBudget<B> {
    fn fill_buf(&mut self) -> io::Result<&[u8]> {
        let available = self.input.fill_buf()?;
        if self.remaining == 0 && !available.is_empty() {
            self.exhausted = true;
            return Err(io::Error::other("XML event byte budget"));
        }
        let remaining = usize::try_from(self.remaining).unwrap_or(usize::MAX);
        Ok(&available[..available.len().min(remaining)])
    }

    fn consume(&mut self, amount: usize) {
        self.remaining = self.remaining.saturating_sub(amount as u64);
        self.input.consume(amount);
    }
}

impl<B: BufRead> Read for EventBudget<B> {
    fn read(&mut self, out: &mut [u8]) -> io::Result<usize> {
        let used = self.fill_buf()?.read(out)?;
        self.consume(used);
        Ok(used)
    }
}

pub(super) struct XmlGuard<B> {
    reader: Reader<EventBudget<B>>,
    buffer: Vec<u8>,
    depth: u64,
    limits: ReaderLimits,
}

impl<B: BufRead> XmlGuard<B> {
    pub(super) fn new(input: B, limits: ReaderLimits) -> Self {
        let mut reader = Reader::from_reader(EventBudget {
            input,
            remaining: 0,
            exhausted: false,
        });
        reader.config_mut().expand_empty_elements = true;
        Self {
            reader,
            buffer: Vec::new(),
            depth: 0,
            limits,
        }
    }

    pub(super) fn next(&mut self) -> Result<Event<'_>> {
        self.buffer.clear();
        // Leave room for XML delimiters and the next token's lookahead byte.
        self.reader.get_mut().remaining = self.limits.max_cell_bytes.saturating_add(16);
        let result = self.reader.read_event_into(&mut self.buffer);
        if self.reader.get_ref().exhausted {
            return Err(ExcelError::LimitExceeded {
                kind: LimitKind::CellBytes,
                limit: self.limits.max_cell_bytes,
            });
        }
        let event = match result {
            Err(quick_xml::Error::Io(error)) => {
                return Err(std::sync::Arc::try_unwrap(error).map_or_else(
                    |error| quick_xml::Error::Io(error).into(),
                    super::zip_guard::from_io,
                ));
            }
            Err(quick_xml::Error::Syntax(quick_xml::errors::SyntaxError::InvalidBangMarkup)) => {
                return Err(ExcelError::UnsafeXml);
            }
            other => other?,
        };
        match &event {
            Event::DocType(_) => return Err(ExcelError::UnsafeXml),
            Event::GeneralRef(reference) => {
                let name = reference.decode().map_err(quick_xml::Error::from)?;
                if reference.resolve_char_ref()?.is_none()
                    && quick_xml::escape::resolve_xml_entity(&name).is_none()
                {
                    return Err(ExcelError::UnsafeXml);
                }
            }
            Event::Start(_) => {
                self.depth += 1;
                check(LimitKind::XmlDepth, self.depth, self.limits.max_xml_depth)?;
            }
            Event::End(_) => {
                self.depth = self
                    .depth
                    .checked_sub(1)
                    .ok_or_else(|| ExcelError::InvalidFormat("unmatched XML end tag".into()))?
            }
            Event::Eof if self.depth != 0 => {
                return Err(ExcelError::InvalidFormat("unclosed XML element".into()));
            }
            _ => {}
        }
        check(
            LimitKind::CellBytes,
            event.len() as u64,
            self.limits.max_cell_bytes,
        )?;
        if event.contains(&0) {
            return Err(ExcelError::UnsafeXml);
        }
        Ok(event)
    }

    pub(super) fn depth(&self) -> u64 {
        self.depth
    }
}

pub(super) fn attr(event: &BytesStart<'_>, name: &[u8]) -> Result<Option<String>> {
    for attribute in event.attributes() {
        let attribute = attribute.map_err(quick_xml::Error::from)?;
        if attribute.key.as_ref() == name {
            return Ok(Some(
                attribute
                    .normalized_value(quick_xml::XmlVersion::Implicit1_0)?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

pub(super) fn number<T: std::str::FromStr>(event: &BytesStart<'_>, name: &[u8]) -> Result<Option<T>> {
    attr(event, name)?
        .map(|s| {
            s.parse()
                .map_err(|_| ExcelError::InvalidFormat(format!("invalid XML number: {s}")))
        })
        .transpose()
}

pub(super) fn flag(event: &BytesStart<'_>, name: &[u8], default: bool) -> Result<bool> {
    Ok(attr(event, name)?.map_or(default, |s| matches!(s.as_str(), "1" | "true" | "on")))
}

pub(super) fn add_text(out: &mut String, event: &Event<'_>, limit: u64) -> Result<()> {
    let content = match event {
        Event::Text(text) => text.xml10_content().map_err(quick_xml::Error::from)?,
        Event::CData(text) => text.xml10_content().map_err(quick_xml::Error::from)?,
        Event::GeneralRef(reference) => {
            if let Some(ch) = reference.resolve_char_ref()? {
                if ch == '\0' {
                    return Err(ExcelError::UnsafeXml);
                }
                check(LimitKind::CellBytes, (out.len() + ch.len_utf8()) as u64, limit)?;
                out.push(ch);
                return Ok(());
            }
            let name = reference.decode().map_err(quick_xml::Error::from)?;
            quick_xml::escape::resolve_xml_entity(&name)
                .ok_or(ExcelError::UnsafeXml)?
                .into()
        }
        _ => return Ok(()),
    };
    check(
        LimitKind::CellBytes,
        out.len().saturating_add(content.len()) as u64,
        limit,
    )?;
    out.push_str(&content);
    Ok(())
}

fn escape_code(bytes: &[u8]) -> Option<u16> {
    if bytes.len() < 7 || !bytes.starts_with(b"_x") || bytes[6] != b'_' {
        return None;
    }
    u16::from_str_radix(std::str::from_utf8(&bytes[2..6]).ok()?, 16).ok()
}

pub(super) fn decode_excel(text: &str) -> String {
    let mut cursor = 0;
    let mut out = String::new();
    while let Some(index) = text[cursor..].find("_x") {
        let start = cursor + index;
        out.push_str(&text[cursor..start]);
        if let Some(unit) = escape_code(&text.as_bytes()[start..]) {
            cursor = start + 7;
            let mut units = [unit, 0];
            let mut count = 1;
            if (0xd800..=0xdbff).contains(&unit)
                && let Some(low) = escape_code(&text.as_bytes()[cursor..])
                && (0xdc00..=0xdfff).contains(&low)
            {
                units[1] = low;
                count = 2;
                cursor += 7;
            }
            out.extend(
                char::decode_utf16(units[..count].iter().copied())
                    .map(|r| r.unwrap_or(char::REPLACEMENT_CHARACTER)),
            );
        } else {
            out.push('_');
            cursor = start + 1;
        }
    }
    out.push_str(&text[cursor..]);
    out
}

pub(super) fn escape_excel(text: &str) -> String {
    use std::fmt::Write as _;
    let mut encoded = String::new();
    for (index, ch) in text.char_indices() {
        if ch == '_' && escape_code(&text.as_bytes()[index..]).is_some() {
            encoded.push_str("_x005F_");
        } else if matches!(ch, '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\r' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}')
        {
            let _ = write!(encoded, "_x{:04X}_", u32::from(ch));
        } else {
            encoded.push(ch);
        }
    }
    quick_xml::escape::escape(&encoded).into_owned()
}
