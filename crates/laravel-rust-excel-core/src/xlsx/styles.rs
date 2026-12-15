use std::{
    collections::HashMap,
    hash::Hash,
    io::{BufRead, Write},
};

use quick_xml::events::Event;

use crate::{
    ExcelError, LimitKind, ReaderLimits, Result,
    error::check,
    style::{Border, BorderName, BorderPart, CellAlignment, CellVerticalAlignment, Color, Style},
};

use super::{
    date::{self, DateFormat, FormatCode, MAX_FORMAT_CODE_BYTES},
    xml_guard::{XmlGuard, attr, escape_excel, flag, number},
};

#[derive(Debug, Default, PartialEq, Eq, Clone, Copy, Hash)]
struct Xf {
    font: usize,
    fill: usize,
    border: usize,
    format: u32,
}

#[derive(Default)]
pub(super) struct Styles {
    fonts: Vec<Style>,
    fills: Vec<Option<Color>>,
    borders: Vec<Border>,
    formats: HashMap<u32, FormatCode>,
    date_formats: Vec<DateFormat>,
    cells: Vec<(Xf, Style)>,
}

impl Styles {
    pub(super) fn read(input: impl BufRead, limits: ReaderLimits, render_dates: bool) -> Result<Self> {
        let mut xml = XmlGuard::new(input, limits);
        let mut result = Self::default();
        let mut group = Vec::new();
        let mut parents: Vec<Vec<u8>> = Vec::new();
        let mut border_part = None;
        loop {
            match xml.next()? {
                Event::Start(e) => {
                    let local = e.local_name();
                    let name = local.as_ref();
                    match parents.len() {
                        1 => group = name.to_vec(),
                        2 => match (group.as_slice(), name) {
                            (b"numFmts", b"numFmt") => {
                                check_count(result.formats.len(), limits)?;
                                if let Some(code) = attr(&e, b"formatCode")? {
                                    check(LimitKind::CellBytes, code.len() as u64, MAX_FORMAT_CODE_BYTES)?;
                                    if let Some(id) = number(&e, b"numFmtId")?
                                        && result
                                            .formats
                                            .insert(id, FormatCode::new(code, render_dates))
                                            .is_some()
                                    {
                                        return Err(ExcelError::InvalidFormat(
                                            "duplicate number format".into(),
                                        ));
                                    }
                                }
                            }
                            (b"fonts", b"font") => push(&mut result.fonts, Style::default(), limits)?,
                            (b"fills", b"fill") => push(&mut result.fills, None, limits)?,
                            (b"borders", b"border") => push(&mut result.borders, Border::default(), limits)?,
                            (b"cellXfs", b"xf") => {
                                push(&mut result.cells, (read_xf(&e)?, Style::default()), limits)?
                            }
                            _ => {}
                        },
                        3 => match (group.as_slice(), parents[2].as_slice(), name) {
                            (b"fonts", b"font", _) => {
                                if let Some(font) = result.fonts.last_mut() {
                                    read_font(font, &e)?;
                                }
                            }
                            (b"borders", b"border", _) => {
                                if let (Some(edge), Some(style)) = (
                                    std::str::from_utf8(name).ok().and_then(BorderName::from_xml),
                                    attr(&e, b"style")?,
                                ) {
                                    border_part = Some(BorderPart::from_xml(edge, &style));
                                }
                            }
                            (b"cellXfs", b"xf", b"alignment") => {
                                if let Some((_, alignment)) = result.cells.last_mut() {
                                    read_alignment(alignment, &e)?;
                                }
                            }
                            _ => {}
                        },
                        4 if name == b"fgColor" && group == b"fills" && parents[3] == b"patternFill" => {
                            if let Some(fill) = result.fills.last_mut() {
                                *fill = read_color(&e)?;
                            }
                        }
                        4 if name == b"color" && group == b"borders" => {
                            if let Some(part) = border_part.as_mut() {
                                part.color = read_color(&e)?.unwrap_or(Color::BLACK);
                            }
                        }
                        _ => {}
                    }
                    parents.push(name.to_vec());
                }
                Event::End(_) => {
                    if parents.len() == 4
                        && group == b"borders"
                        && let Some(part) = border_part.take()
                        && let Some(border) = result.borders.last_mut()
                    {
                        *border = std::mem::take(border).with_part(part);
                    }
                    parents.pop();
                }
                Event::Eof => break,
                _ => {}
            }
        }
        for (xf, _) in &result.cells {
            if let Some(code) = date::builtin_format(xf.format) {
                result
                    .formats
                    .entry(xf.format)
                    .or_insert_with(|| FormatCode::new(code, render_dates));
            }
            result.date_formats.push(
                result
                    .formats
                    .get(&xf.format)
                    .map_or(DateFormat::Other, |code| code.kind),
            );
        }
        Ok(result)
    }

    pub(super) fn date_format(&self, index: usize) -> DateFormat {
        self.date_formats.get(index).copied().unwrap_or(DateFormat::Other)
    }

    pub(super) fn render_date(&self, index: usize, value: crate::ExcelDateTime) -> String {
        self.format(index)
            .map_or_else(|| value.to_string(), |code| code.render(value))
    }

    fn format(&self, index: usize) -> Option<&FormatCode> {
        let (xf, _) = self.cells.get(index)?;
        self.formats.get(&xf.format)
    }

    pub(super) fn style_bytes(&self, index: usize) -> usize {
        self.format(index).map_or(0, |format| format.code.len())
            + self
                .cells
                .get(index)
                .and_then(|(xf, _)| self.fonts.get(xf.font))
                .and_then(|font| font.font_name.as_ref())
                .map_or(0, String::len)
    }

    pub(super) fn style(&self, index: usize) -> Option<Style> {
        let (xf, layout) = self.cells.get(index)?;
        let mut style = self
            .fonts
            .get(xf.font)
            .cloned()
            .unwrap_or_default()
            .overlay(layout);
        style.background_color = self.fills.get(xf.fill).copied().flatten();
        style.border = self
            .borders
            .get(xf.border)
            .filter(|b| !b.parts().is_empty())
            .cloned();
        style.format = self.format(index).map(|format| format.code.to_string());
        Some(style)
    }
}

fn check_count(count: usize, limits: ReaderLimits) -> Result<()> {
    check(LimitKind::Styles, count as u64 + 1, limits.max_styles)
}

fn push<T>(list: &mut Vec<T>, value: T, limits: ReaderLimits) -> Result<()> {
    check_count(list.len(), limits)?;
    list.push(value);
    Ok(())
}

use quick_xml::events::BytesStart;

fn read_xf(e: &BytesStart<'_>) -> Result<Xf> {
    Ok(Xf {
        font: number(e, b"fontId")?.unwrap_or_default(),
        fill: number(e, b"fillId")?.unwrap_or_default(),
        border: number(e, b"borderId")?.unwrap_or_default(),
        format: number(e, b"numFmtId")?.unwrap_or_default(),
    })
}

fn read_color(e: &BytesStart<'_>) -> Result<Option<Color>> {
    attr(e, b"rgb")?.map(|s| Color::from_hex(&s)).transpose()
}

fn read_font(font: &mut Style, e: &BytesStart<'_>) -> Result<()> {
    match e.local_name().as_ref() {
        b"b" => font.font_bold = Some(flag(e, b"val", true)?),
        b"i" => font.font_italic = Some(flag(e, b"val", true)?),
        b"u" => font.font_underline = Some(attr(e, b"val")?.as_deref() != Some("none")),
        b"strike" => font.font_strikethrough = Some(flag(e, b"val", true)?),
        b"sz" => font.font_size = number::<f64>(e, b"val")?.map(|n| n.round() as u32),
        b"name" => font.font_name = attr(e, b"val")?,
        b"color" => font.font_color = read_color(e)?,
        _ => {}
    }
    Ok(())
}

fn read_alignment(style: &mut Style, e: &BytesStart<'_>) -> Result<()> {
    style.alignment = attr(e, b"horizontal")?
        .as_deref()
        .and_then(CellAlignment::from_xml);
    style.vertical_alignment = attr(e, b"vertical")?
        .as_deref()
        .and_then(CellVerticalAlignment::from_xml);
    if attr(e, b"wrapText")?.is_some() {
        style.wrap_text = Some(flag(e, b"wrapText", false)?);
    }
    if attr(e, b"shrinkToFit")?.is_some() {
        style.shrink_to_fit = Some(flag(e, b"shrinkToFit", false)?);
    }
    style.text_rotation = number::<i16>(e, b"textRotation")?.map(|angle| {
        if (91..=180).contains(&angle) {
            90 - angle
        } else {
            angle
        }
    });
    Ok(())
}

struct Registry<T> {
    indexes: HashMap<T, usize>,
    entries: Vec<T>,
}

impl<T: Eq + Hash + Clone> Registry<T> {
    fn new() -> Self {
        Self {
            indexes: HashMap::new(),
            entries: Vec::new(),
        }
    }

    fn register(&mut self, value: T) -> usize {
        *self.indexes.entry(value.clone()).or_insert_with(|| {
            let index = self.entries.len();
            self.entries.push(value);
            index
        })
    }
}

#[derive(Debug, PartialEq, Eq, Hash, Clone)]
struct Font {
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    size: u32,
    name: String,
    color: Color,
}

impl From<&Style> for Font {
    fn from(style: &Style) -> Self {
        Self {
            bold: style.font_bold.unwrap_or_default(),
            italic: style.font_italic.unwrap_or_default(),
            underline: style.font_underline.unwrap_or_default(),
            strike: style.font_strikethrough.unwrap_or_default(),
            size: style.font_size.unwrap_or(12),
            name: style.font_name.clone().unwrap_or_else(|| "Calibri".into()),
            color: style.font_color.unwrap_or(Color::BLACK),
        }
    }
}

#[derive(Debug, PartialEq, Eq, Hash, Clone, Default)]
struct Alignment {
    horizontal: Option<CellAlignment>,
    vertical: Option<CellVerticalAlignment>,
    wrap: Option<bool>,
    shrink: Option<bool>,
    rotation: Option<i16>,
}

impl From<&Style> for Alignment {
    fn from(style: &Style) -> Self {
        Self {
            horizontal: style.alignment,
            vertical: style.vertical_alignment,
            wrap: style.wrap_text,
            shrink: style.shrink_to_fit,
            rotation: style.text_rotation,
        }
    }
}

pub(super) struct StyleWriter {
    fonts: Registry<Font>,
    fills: Registry<Color>,
    borders: Registry<Border>,
    formats: Registry<String>,
    cells: Registry<(Xf, Alignment)>,
}

impl StyleWriter {
    pub(super) fn new() -> Self {
        let mut styles = Self {
            fonts: Registry::new(),
            fills: Registry::new(),
            borders: Registry::new(),
            formats: Registry::new(),
            cells: Registry::new(),
        };
        styles.register(&Style::default());
        styles
    }

    pub(super) fn register(&mut self, style: &Style) -> usize {
        let xf = Xf {
            font: self.fonts.register(Font::from(style)),
            fill: style.background_color.map_or(0, |c| 2 + self.fills.register(c)),
            border: self.borders.register(style.border.clone().unwrap_or_default()),
            format: style
                .format
                .as_deref()
                .filter(|s| !s.eq_ignore_ascii_case("General"))
                .map_or(0, |s| 164 + self.formats.register(s.into()) as u32),
        };
        self.cells.register((xf, Alignment::from(style)))
    }

    pub(super) fn write(&self, out: &mut impl Write) -> Result<()> {
        write!(
            out,
            r#"<styleSheet xmlns="{}"><numFmts count="{}">"#,
            super::writer::SHEET_NS,
            self.formats.entries.len()
        )?;
        for (index, format) in self.formats.entries.iter().enumerate() {
            write!(
                out,
                r#"<numFmt numFmtId="{}" formatCode="{}"/>"#,
                164 + index,
                escape_excel(format)
            )?;
        }
        write!(out, r#"</numFmts><fonts count="{}">"#, self.fonts.entries.len())?;
        for font in &self.fonts.entries {
            write!(out, "<font>")?;
            for (enabled, tag) in [
                (font.bold, "b"),
                (font.italic, "i"),
                (font.underline, "u"),
                (font.strike, "strike"),
            ] {
                if enabled {
                    write!(out, "<{tag}/>")?;
                }
            }
            write!(
                out,
                r#"<sz val="{}"/><color rgb="{}"/><name val="{}"/></font>"#,
                font.size,
                Color::to_argb(font.color),
                escape_excel(&font.name)
            )?;
        }
        write!(
            out,
            r#"</fonts><fills count="{}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>"#,
            self.fills.entries.len() + 2
        )?;
        for &fill in &self.fills.entries {
            write!(
                out,
                r#"<fill><patternFill patternType="solid"><fgColor rgb="{}"/><bgColor indexed="64"/></patternFill></fill>"#,
                Color::to_argb(fill)
            )?;
        }
        write!(out, r#"</fills><borders count="{}">"#, self.borders.entries.len())?;
        for border in &self.borders.entries {
            write!(out, "<border>")?;
            for edge in [
                BorderName::Left,
                BorderName::Right,
                BorderName::Top,
                BorderName::Bottom,
                BorderName::Diagonal,
            ] {
                let name = edge.xml();
                if let Some(part) = border.parts().iter().find(|part| part.name == edge) {
                    write!(
                        out,
                        r#"<{name} style="{}"><color rgb="{}"/></{name}>"#,
                        part.xml_style(),
                        Color::to_argb(part.color)
                    )?;
                } else {
                    write!(out, "<{name}/>")?;
                }
            }
            write!(out, "</border>")?;
        }
        write!(
            out,
            r#"</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}">"#,
            self.cells.entries.len()
        )?;
        for (xf, alignment) in &self.cells.entries {
            write!(
                out,
                r#"<xf numFmtId="{}" fontId="{}" fillId="{}" borderId="{}" xfId="0" applyNumberFormat="{}" applyFont="1" applyFill="{}" applyBorder="{}" applyAlignment="{}">"#,
                xf.format,
                xf.font,
                xf.fill,
                xf.border,
                u8::from(xf.format > 0),
                u8::from(xf.fill > 0),
                u8::from(xf.border > 0),
                u8::from(*alignment != Alignment::default())
            )?;
            if *alignment != Alignment::default() {
                write_alignment(out, alignment)?;
            }
            write!(out, "</xf>")?;
        }
        write!(
            out,
            r#"</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
        )?;
        Ok(())
    }
}

fn write_alignment(out: &mut impl Write, a: &Alignment) -> Result<()> {
    write!(out, "<alignment")?;
    if let Some(value) = a.horizontal {
        write!(out, r#" horizontal="{}""#, value.xml())?;
    }
    if let Some(value) = a.vertical {
        write!(out, r#" vertical="{}""#, value.xml())?;
    }
    if let Some(value) = a.wrap {
        write!(out, r#" wrapText="{}""#, u8::from(value))?;
    }
    if let Some(value) = a.shrink {
        write!(out, r#" shrinkToFit="{}""#, u8::from(value))?;
    }
    if let Some(value) = a.rotation {
        if !(-90..=90).contains(&value) && value != 255 {
            return Err(ExcelError::InvalidArgument("invalid text rotation".into()));
        }
        let value = if value < 0 { 90 - value } else { value };
        write!(out, r#" textRotation="{value}""#)?;
    }
    write!(out, "/>")?;
    Ok(())
}
