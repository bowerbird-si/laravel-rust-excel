use quick_xml::events::{BytesStart, Event};
use std::{
    collections::{BTreeMap, HashMap, HashSet},
    fs::File,
    io::{self, BufRead, BufReader, Read, Seek},
    sync::Arc,
};

use crate::{
    Cell, CellValue, ExcelError, LimitKind, ReaderLimits, Result, Row, error::check,
    format::column_ref_to_index,
};

use super::{
    AutoFilter, ColumnSpec, MergeCell, SheetMetadata, WorkbookProperties, XlsxReadOptions,
    date::{self, DateFormat},
    styles::Styles,
    xml_guard::{XmlGuard, add_text, attr, decode_excel, flag, number},
    zip_guard::{GuardedZipArchive, from_io, relationship_part, resolve_target},
};

#[derive(Default)]
struct WorkbookData {
    date_1904: bool,
    active: usize,
    sheets: Vec<SheetMetadata>,
    relationship_ids: Vec<String>,
}

struct Tables {
    strings: Vec<String>,
    styles: Styles,
    date_1904: bool,
}

struct Relationship {
    id: String,
    path: String,
    kind: String,
}

fn read_relationships(input: impl BufRead, part: &str, limits: ReaderLimits) -> Result<Vec<Relationship>> {
    let mut xml = XmlGuard::new(input, limits);
    let mut relationships = Vec::new();
    loop {
        match xml.next()? {
            Event::Start(e) if e.local_name().as_ref() == b"Relationship" => {
                let kind = required(&e, b"Type")?;
                let kind = kind.rsplit('/').next().unwrap_or(&kind);
                if matches!(
                    kind,
                    "officeDocument" | "worksheet" | "styles" | "sharedStrings" | "core-properties"
                ) {
                    let path = resolve_target(
                        part,
                        &required(&e, b"Target")?,
                        attr(&e, b"TargetMode")?.as_deref(),
                    )?;
                    check(
                        LimitKind::ZipEntries,
                        relationships.len() as u64 + 1,
                        limits.max_zip_entries,
                    )?;
                    relationships.push(Relationship {
                        id: required(&e, b"Id")?,
                        path,
                        kind: kind.into(),
                    });
                }
            }
            Event::Eof => return Ok(relationships),
            _ => {}
        }
    }
}

fn required(e: &BytesStart<'_>, name: &[u8]) -> Result<String> {
    attr(e, name)?.ok_or_else(|| {
        ExcelError::InvalidFormat(format!("missing XML attribute {}", String::from_utf8_lossy(name)))
    })
}

fn sheet_id(e: &BytesStart<'_>) -> Result<String> {
    for attribute in e.attributes() {
        let attribute = attribute.map_err(quick_xml::Error::from)?;
        if attribute.key.local_name().as_ref() == b"id" {
            return Ok(attribute
                .normalized_value(quick_xml::XmlVersion::Implicit1_0)?
                .into_owned());
        }
    }
    Err(ExcelError::InvalidFormat("missing worksheet relationship".into()))
}

fn read_workbook(input: impl BufRead, limits: ReaderLimits) -> Result<WorkbookData> {
    let mut xml = XmlGuard::new(input, limits);
    let mut workbook = WorkbookData::default();
    let mut names = Vec::new();
    loop {
        match xml.next()? {
            Event::Start(e) => match e.local_name().as_ref() {
                b"workbookPr" => workbook.date_1904 = flag(&e, b"date1904", false)?,
                b"workbookView" => workbook.active = number(&e, b"activeTab")?.unwrap_or_default(),
                b"sheet" => {
                    check(
                        LimitKind::Sheets,
                        workbook.sheets.len() as u64 + 1,
                        limits.max_sheets,
                    )?;
                    let name = decode_excel(&required(&e, b"name")?);
                    super::validate_sheet_name(&name, &names)?;
                    names.push(name.clone());
                    let mut sheet = SheetMetadata::new(name);
                    sheet.visible = !matches!(attr(&e, b"state")?.as_deref(), Some("hidden" | "veryHidden"));
                    workbook.sheets.push(sheet);
                    workbook.relationship_ids.push(sheet_id(&e)?);
                }
                _ => {}
            },
            Event::Eof => {
                if let Some(active) = workbook.sheets.get_mut(workbook.active) {
                    active.active = true;
                }
                return Ok(workbook);
            }
            _ => {}
        }
    }
}

fn read_properties(input: impl BufRead, limits: ReaderLimits) -> Result<WorkbookProperties> {
    let mut xml = XmlGuard::new(input, limits);
    let mut props = WorkbookProperties::empty();
    let mut current = None;
    let mut value = String::new();
    loop {
        let depth = xml.depth();
        match xml.next()? {
            Event::Start(e) if depth == 1 => {
                current = match e.local_name().as_ref() {
                    b"title" => Some(&mut props.title),
                    b"subject" => Some(&mut props.subject),
                    b"creator" => Some(&mut props.creator),
                    b"keywords" => Some(&mut props.keywords),
                    b"description" => Some(&mut props.description),
                    b"category" => Some(&mut props.category),
                    b"lastModifiedBy" => Some(&mut props.last_modified_by),
                    _ => None,
                };
                value.clear();
            }
            Event::End(_) if depth == 2 => {
                if let Some(prop) = current.take() {
                    *prop = (!value.is_empty()).then(|| decode_excel(&value));
                }
            }
            Event::Eof => return Ok(props),
            event if current.is_some() => add_text(&mut value, &event, limits.max_cell_bytes)?,
            _ => {}
        }
    }
}

#[derive(Default)]
struct RichText {
    value: String,
    phonetic: u64,
    text: bool,
}

impl RichText {
    fn start(&mut self, name: &[u8]) {
        match name {
            b"rPh" => self.phonetic += 1,
            b"t" if self.phonetic == 0 => self.text = true,
            _ => {}
        }
    }

    fn end(&mut self, name: &[u8]) {
        match name {
            b"rPh" => self.phonetic = self.phonetic.saturating_sub(1),
            b"t" if self.phonetic == 0 => self.text = false,
            _ => {}
        }
    }
}

fn read_strings(input: impl BufRead, limits: ReaderLimits) -> Result<Vec<String>> {
    let mut xml = XmlGuard::new(input, limits);
    let mut table = Vec::new();
    let mut bytes = 0_u64;
    let mut rich = None;
    loop {
        let depth = xml.depth();
        match xml.next()? {
            Event::Start(e) if e.local_name().as_ref() == b"si" && depth == 1 => {
                check(
                    LimitKind::SharedStrings,
                    table.len() as u64 + 1,
                    limits.max_shared_strings,
                )?;
                rich = Some(RichText::default());
            }
            Event::End(e) if e.local_name().as_ref() == b"si" && depth == 2 => {
                if let Some(value) = rich.take() {
                    let value = decode_excel(&value.value);
                    bytes = bytes.saturating_add(value.len() as u64);
                    check(
                        LimitKind::SharedStringsBytes,
                        bytes,
                        limits.max_shared_strings_bytes,
                    )?;
                    table.push(value);
                }
            }
            Event::Eof => return Ok(table),
            event => {
                if let Some(rich) = rich.as_mut() {
                    match event {
                        Event::Start(e) => rich.start(e.local_name().as_ref()),
                        Event::End(e) => rich.end(e.local_name().as_ref()),
                        event if rich.text && rich.phonetic == 0 => {
                            add_text(&mut rich.value, &event, limits.max_cell_bytes)?
                        }
                        _ => {}
                    }
                }
            }
        }
    }
}

/// Opens an OpenSpout XLSX workbook and provides independent sheet row iterators.
pub struct XlsxReader<R> {
    archive: GuardedZipArchive<R>,
    options: XlsxReadOptions,
    sheets: Vec<SheetMetadata>,
    paths: Vec<String>,
    properties: WorkbookProperties,
    tables: Arc<Tables>,
    has_shared_strings: bool,
}

impl<R: Read + Seek> XlsxReader<R> {
    /// Opens a workbook with OpenSpout XLSX options.
    pub fn new(input: R, options: XlsxReadOptions) -> Result<Self> {
        let limits = options.limits;
        let mut archive = GuardedZipArchive::new(input, limits)?;
        if archive.contains("mimetype") {
            let mut mime = Vec::new();
            archive
                .entry("mimetype")?
                .take(256)
                .read_to_end(&mut mime)
                .map_err(from_io)?;
            if mime.starts_with(b"application/vnd.oasis.opendocument.spreadsheet") {
                return Err(ExcelError::UnsupportedFeature("OpenDocument spreadsheet".into()));
            }
        }
        archive.validate_payloads()?;
        let root = if archive.contains("_rels/.rels") {
            read_relationships(BufReader::new(archive.entry("_rels/.rels")?), "", limits)?
        } else {
            Vec::new()
        };
        let workbook_path = root
            .iter()
            .find(|r| r.kind == "officeDocument")
            .map_or("xl/workbook.xml", |r| r.path.as_str());
        let properties_path = root
            .iter()
            .find(|r| r.kind == "core-properties")
            .map_or("docProps/core.xml", |r| r.path.as_str());
        let workbook = read_workbook(BufReader::new(archive.entry(workbook_path)?), limits)?;
        let relationships = read_relationships(
            BufReader::new(archive.entry(&relationship_part(workbook_path))?),
            workbook_path,
            limits,
        )?;
        let mut by_id = HashMap::new();
        let mut styles = Styles::default();
        let mut strings = Vec::new();
        let mut has_shared_strings = false;
        let mut has_styles = false;
        for relationship in &relationships {
            if by_id.insert(relationship.id.as_str(), relationship).is_some() {
                return Err(ExcelError::InvalidFormat(
                    "duplicate worksheet relationship".into(),
                ));
            }
            match relationship.kind.as_str() {
                "styles" if !has_styles => {
                    styles = Styles::read(
                        BufReader::new(archive.entry(&relationship.path)?),
                        limits,
                        options.should_format_dates,
                    )?;
                    has_styles = true;
                }
                "sharedStrings" if !has_shared_strings => {
                    strings = read_strings(BufReader::new(archive.entry(&relationship.path)?), limits)?;
                    has_shared_strings = true;
                }
                "styles" | "sharedStrings" => {
                    return Err(ExcelError::InvalidFormat("duplicate workbook table".into()));
                }
                _ => {}
            }
        }
        let mut targets = HashSet::new();
        let paths = workbook
            .relationship_ids
            .iter()
            .map(|id| {
                let relationship = by_id
                    .get(id.as_str())
                    .filter(|r| r.kind == "worksheet")
                    .ok_or_else(|| {
                        ExcelError::InvalidFormat(format!("missing worksheet relationship: {id}"))
                    })?;
                if !targets.insert(relationship.path.as_str()) {
                    return Err(ExcelError::InvalidFormat("duplicate worksheet target".into()));
                }
                Ok(relationship.path.clone())
            })
            .collect::<Result<Vec<_>>>()?;
        let properties = if archive.contains(properties_path) {
            read_properties(BufReader::new(archive.entry(properties_path)?), limits)?
        } else {
            WorkbookProperties::empty()
        };
        let tables = Arc::new(Tables {
            strings,
            styles,
            date_1904: workbook.date_1904,
        });
        Ok(Self {
            archive,
            options,
            sheets: workbook.sheets,
            paths,
            properties,
            tables,
            has_shared_strings,
        })
    }

    /// Lists worksheet names, active tab, and visibility in workbook order.
    /// Full sheet layout is available from `sheet`.
    pub fn sheets(&self) -> &[SheetMetadata] {
        &self.sheets
    }

    /// Returns properties from the XLSX core properties part.
    pub fn properties(&self) -> &WorkbookProperties {
        &self.properties
    }

    /// Reports whether the workbook has a shared string table.
    pub fn has_shared_strings(&self) -> bool {
        self.has_shared_strings
    }

    /// Reports whether the workbook uses the 1904 date system.
    pub fn date_1904(&self) -> bool {
        self.tables.date_1904
    }

    /// Opens a sheet by zero-based workbook index.
    ///
    /// The bounded worksheet part is staged in a temporary file so the iterator
    /// owns its stream independently of the workbook and keeps a single row in memory.
    pub fn sheet(&mut self, index: usize) -> Result<XlsxSheet> {
        self.open_sheet(index, true)
    }

    pub(crate) fn open_sheet(&mut self, index: usize, pad_dimension: bool) -> Result<XlsxSheet> {
        let path = self
            .paths
            .get(index)
            .ok_or_else(|| ExcelError::SheetNotFound(index.to_string()))?;
        let mut metadata = self.sheets[index].clone();
        let mut file = tempfile::tempfile()?;
        io::copy(&mut self.archive.entry(path)?, &mut file).map_err(from_io)?;
        file.rewind()?;
        let layout = read_layout(BufReader::new(&mut file), &mut metadata, &self.options)?;
        file.rewind()?;
        Ok(XlsxSheet {
            xml: XmlGuard::new(BufReader::new(file), self.options.limits),
            metadata,
            options: self.options.clone(),
            tables: Arc::clone(&self.tables),
            source_row: 0,
            last_returned: 0,
            observed_width: 0,
            pending: None,
            finished: false,
            in_sheet_data: false,
            dimension: if pad_dimension { layout.dimension } else { 0 },
            merge_widths: layout.merge_widths,
        })
    }
}

#[derive(Default)]
struct Layout {
    dimension: usize,
    merge_widths: BTreeMap<u64, usize>,
}

fn read_layout(
    input: impl BufRead,
    metadata: &mut SheetMetadata,
    options: &XlsxReadOptions,
) -> Result<Layout> {
    let mut xml = XmlGuard::new(input, options.limits);
    let mut layout = Layout::default();
    let limits = options.limits;
    let mut sheet_view_seen = false;
    let mut view = false;
    loop {
        match xml.next()? {
            Event::Start(e) => match e.local_name().as_ref() {
                b"dimension" => {
                    let reference = required(&e, b"ref")?;
                    let (_, (_, column)) = parse_range(&reference, limits)?;
                    layout.dimension = column;
                }
                b"col" => {
                    let min = number::<u32>(&e, b"min")?.unwrap_or(1);
                    let max = number::<u32>(&e, b"max")?.unwrap_or(min);
                    check(LimitKind::Columns, u64::from(max), limits.max_columns)?;
                    check(
                        LimitKind::Columns,
                        metadata.columns.len() as u64 + 1,
                        limits.max_columns,
                    )?;
                    if min == 0 || max < min {
                        return Err(ExcelError::InvalidFormat("invalid column range".into()));
                    }
                    let mut column = ColumnSpec::new(min, max, number(&e, b"width")?);
                    column.hidden = flag(&e, b"hidden", false)?;
                    column.collapsed = flag(&e, b"collapsed", false)?;
                    column.outline_level = number(&e, b"outlineLevel")?.unwrap_or_default();
                    metadata.columns.push(column);
                }
                b"sheetView" if !sheet_view_seen => {
                    metadata.view.right_to_left = flag(&e, b"rightToLeft", false)?;
                    metadata.view.show_grid_lines = flag(&e, b"showGridLines", true)?;
                    metadata.view.zoom = number(&e, b"zoomScale")?.or(Some(100));
                    sheet_view_seen = true;
                    view = true;
                }
                b"pane"
                    if view && matches!(attr(&e, b"state")?.as_deref(), Some("frozen" | "frozenSplit")) =>
                {
                    metadata.view.freeze_col = number::<f64>(&e, b"xSplit")?
                        .map(|n| n as u32)
                        .filter(|n| *n != 0);
                    metadata.view.freeze_row = number::<f64>(&e, b"ySplit")?
                        .map(|n| n as u32)
                        .filter(|n| *n != 0);
                }
                b"autoFilter" => {
                    let reference = required(&e, b"ref")?;
                    parse_range(&reference, limits)?;
                    metadata.auto_filter = Some(AutoFilter(reference));
                }
                b"mergeCell" if options.should_load_merge_cells => {
                    check(
                        LimitKind::Rows,
                        metadata.merge_cells.len() as u64 + 1,
                        limits.max_rows,
                    )?;
                    let reference = required(&e, b"ref")?;
                    let ((row, _), (_, column)) = parse_range(&reference, limits)?;
                    layout
                        .merge_widths
                        .entry(row)
                        .and_modify(|n| *n = (*n).max(column))
                        .or_insert(column);
                    metadata.merge_cells.push(MergeCell(reference));
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == b"sheetView" => view = false,
            Event::Eof => return Ok(layout),
            _ => {}
        }
    }
}

pub(super) fn parse_coordinate(reference: &str, limits: ReaderLimits) -> Result<(u64, usize)> {
    let reference = reference.strip_prefix('$').unwrap_or(reference);
    let split = reference.bytes().take_while(u8::is_ascii_alphabetic).count();
    let (letters, digits) = reference.split_at(split);
    let digits = digits.strip_prefix('$').unwrap_or(digits);
    let row = digits
        .parse::<u64>()
        .ok()
        .filter(|n| *n != 0 && digits.bytes().all(|b| b.is_ascii_digit()))
        .ok_or_else(|| ExcelError::InvalidFormat("invalid worksheet row coordinate".into()))?;
    check(LimitKind::Rows, row, limits.max_rows)?;
    let limit = limits.max_columns;
    let column = match column_ref_to_index(letters, u64::MAX) {
        Ok(n) => n,
        Err(_) if !letters.is_empty() => {
            return Err(ExcelError::LimitExceeded {
                kind: LimitKind::Columns,
                limit,
            });
        }
        Err(error) => return Err(error),
    };
    check(LimitKind::Columns, column as u64, limit)?;
    Ok((row, column))
}

pub(super) type CoordinateRange = ((u64, usize), (u64, usize));

pub(super) fn parse_range(reference: &str, limits: ReaderLimits) -> Result<CoordinateRange> {
    let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
    let start = parse_coordinate(start, limits)?;
    let end = parse_coordinate(end, limits)?;
    if start.0 > end.0 || start.1 > end.1 {
        return Err(ExcelError::InvalidFormat("reversed worksheet range".into()));
    }
    Ok((start, end))
}

/// Owned OpenSpout sheet iterator, returning one row at a time.
pub struct XlsxSheet {
    xml: XmlGuard<BufReader<File>>,
    metadata: SheetMetadata,
    options: XlsxReadOptions,
    tables: Arc<Tables>,
    source_row: u64,
    last_returned: u64,
    observed_width: usize,
    pending: Option<(u64, Row)>,
    finished: bool,
    in_sheet_data: bool,
    dimension: usize,
    merge_widths: BTreeMap<u64, usize>,
}

impl XlsxSheet {
    /// Returns the sheet's name, layout, and visibility.
    pub fn metadata(&self) -> &SheetMetadata {
        &self.metadata
    }

    /// Returns the one-based position of the last yielded row.
    pub fn row_number(&self) -> u64 {
        self.last_returned
    }

    fn next_row(&mut self) -> Result<Option<Row>> {
        let limits = self.options.limits;
        loop {
            let row = match self.xml.next()? {
                Event::Start(e) if e.local_name().as_ref() == b"sheetData" => {
                    self.in_sheet_data = true;
                    continue;
                }
                Event::End(e) if e.local_name().as_ref() == b"sheetData" => {
                    self.in_sheet_data = false;
                    continue;
                }
                Event::Start(e) if self.in_sheet_data && e.local_name().as_ref() == b"row" => {
                    let index = number(&e, b"r")?.unwrap_or(self.source_row.saturating_add(1));
                    if index <= self.source_row {
                        return Err(ExcelError::InvalidFormat("worksheet rows out of order".into()));
                    }
                    check(LimitKind::Rows, index, limits.max_rows)?;
                    self.source_row = index;
                    let height = number(&e, b"ht")?;
                    let style = number(&e, b"s")?;
                    let span = attr(&e, b"spans")?
                        .and_then(|span| span.split_once(':')?.1.parse::<usize>().ok())
                        .unwrap_or_default();
                    check(LimitKind::Columns, span as u64, limits.max_columns)?;
                    let width = self
                        .dimension
                        .min(self.observed_width)
                        .max(span)
                        .max(self.merge_widths.get(&index).copied().unwrap_or_default());
                    let mut row = self.read_cells(width, style)?;
                    self.observed_width = self.observed_width.max(row.cells.len());
                    row.height = height;
                    row
                }
                Event::Eof => return Ok(None),
                _ => continue,
            };
            if self.options.should_preserve_empty_rows || !row.is_empty() {
                return Ok(Some(row));
            }
        }
    }

    fn read_cells(&mut self, width: usize, row_style: Option<usize>) -> Result<Row> {
        let limits = self.options.limits;
        let mut row = Vec::new();
        let mut bytes = row_style.map_or(0, |i| self.tables.styles.style_bytes(i)) as u64;
        check(LimitKind::RowBytes, bytes, limits.max_row_bytes)?;
        loop {
            match self.xml.next()? {
                Event::Start(e) if e.local_name().as_ref() == b"c" => {
                    let column = if let Some(reference) = attr(&e, b"r")? {
                        let (row, column) = parse_coordinate(&reference, limits)?;
                        if row != self.source_row {
                            return Err(ExcelError::InvalidFormat(
                                "cell coordinate differs from enclosing row".into(),
                            ));
                        }
                        column
                    } else {
                        row.len() + 1
                    };
                    if column <= row.len() {
                        return Err(ExcelError::InvalidFormat("worksheet cells out of order".into()));
                    }
                    check(LimitKind::Columns, column as u64, limits.max_columns)?;
                    let style_index = number::<usize>(&e, b"s")?;
                    let kind = attr(&e, b"t")?;
                    let index = style_index.or(row_style).unwrap_or_default();
                    let raw = self.read_cell()?;
                    let value = self.parse_value(kind.as_deref(), &raw, index)?;
                    let cell_bytes = value_bytes(&value);
                    check(LimitKind::CellBytes, cell_bytes, limits.max_cell_bytes)?;
                    bytes = bytes
                        .saturating_add(cell_bytes)
                        .saturating_add(self.tables.styles.style_bytes(index) as u64);
                    check(LimitKind::RowBytes, bytes, limits.max_row_bytes)?;
                    row.resize_with(column - 1, Cell::default);
                    row.push(Cell {
                        value,
                        style: style_index
                            .filter(|i| *i != 0)
                            .and_then(|i| self.tables.styles.style(i)),
                    });
                }
                Event::End(e) if e.local_name().as_ref() == b"row" => {
                    if !row.is_empty() && row.len() < width {
                        row.resize_with(width, Cell::default);
                    }
                    return Ok(Row {
                        cells: row,
                        style: row_style.and_then(|i| self.tables.styles.style(i)),
                        height: None,
                    });
                }
                Event::Eof => {
                    return Err(ExcelError::InvalidFormat(
                        "unexpected end of worksheet row".into(),
                    ));
                }
                _ => {}
            }
        }
    }

    fn read_cell(&mut self) -> Result<RawCell> {
        let limit = self.options.limits.max_cell_bytes;
        let mut raw = RawCell::default();
        let mut value = false;
        let mut formula = false;
        loop {
            match self.xml.next()? {
                Event::Start(e) => match e.local_name().as_ref() {
                    b"v" => value = true,
                    b"f" => {
                        if matches!(attr(&e, b"t")?.as_deref(), Some("shared" | "array" | "dataTable"))
                            && attr(&e, b"ref")?.is_none()
                        {
                            return Err(ExcelError::UnsupportedFeature("derived worksheet formula".into()));
                        }
                        raw.formula = Some("=".into());
                        formula = true;
                    }
                    name => raw.rich.start(name),
                },
                Event::End(e) => match e.local_name().as_ref() {
                    b"v" => value = false,
                    b"f" => formula = false,
                    b"c" => return Ok(raw),
                    name => raw.rich.end(name),
                },
                Event::Eof => {
                    return Err(ExcelError::InvalidFormat(
                        "unexpected end of worksheet cell".into(),
                    ));
                }
                event if formula => {
                    if let Some(text) = raw.formula.as_mut() {
                        add_text(text, &event, limit)?;
                    }
                }
                event if value => add_text(&mut raw.value, &event, limit)?,
                event if raw.rich.text && raw.rich.phonetic == 0 => {
                    add_text(&mut raw.rich.value, &event, limit)?
                }
                _ => {}
            }
        }
    }

    fn parse_value(&self, kind: Option<&str>, raw: &RawCell, style: usize) -> Result<CellValue> {
        let lexical = raw.value.as_str();
        let value = match kind {
            Some("inlineStr") => CellValue::String(decode_excel(&raw.rich.value)),
            _ if lexical.is_empty() => CellValue::Empty,
            Some("s") => {
                let index = lexical
                    .parse::<usize>()
                    .map_err(|_| bad_value("shared string index"))?;
                let text = self
                    .tables
                    .strings
                    .get(index)
                    .ok_or_else(|| bad_value("shared string index"))?;
                CellValue::String(text.clone())
            }
            Some("str") => CellValue::String(decode_excel(lexical)),
            Some("b") => match lexical {
                "true" | "1" => CellValue::Bool(true),
                "false" | "0" => CellValue::Bool(false),
                _ => return Err(bad_value("boolean")),
            },
            Some("e") => CellValue::Error(lexical.into()),
            Some("d") => {
                let value = date::parse_iso_date(lexical)?;
                if self.options.should_format_dates {
                    CellValue::String(self.tables.styles.render_date(style, value))
                } else {
                    CellValue::DateTime(value)
                }
            }
            None | Some("n") => self.number_value(lexical, style)?,
            Some(other) => {
                return Err(ExcelError::UnsupportedFeature(format!(
                    "worksheet cell type: {other}"
                )));
            }
        };
        Ok(if let Some(formula) = &raw.formula {
            CellValue::Formula {
                formula: decode_excel(formula),
                computed: (!matches!(value, CellValue::Empty)).then(|| Box::new(value)),
            }
        } else {
            value
        })
    }

    fn number_value(&self, lexical: &str, style: usize) -> Result<CellValue> {
        let lexical = lexical.trim();
        let number = || {
            lexical
                .parse::<f64>()
                .ok()
                .filter(|n| n.is_finite())
                .ok_or_else(|| bad_value("number"))
        };
        match self.tables.styles.date_format(style) {
            DateFormat::Duration => Ok(CellValue::DateInterval(date::serial_to_duration(number()?)?)),
            DateFormat::DateTime => {
                let value = date::serial_to_datetime(number()?, self.tables.date_1904)?;
                Ok(if self.options.should_format_dates {
                    CellValue::String(self.tables.styles.render_date(style, value))
                } else {
                    CellValue::DateTime(value)
                })
            }
            DateFormat::Other => lexical
                .parse::<i64>()
                .map(CellValue::Int)
                .or_else(|_| number().map(CellValue::Float)),
        }
    }
}

#[derive(Default)]
struct RawCell {
    value: String,
    rich: RichText,
    formula: Option<String>,
}

fn bad_value(kind: &str) -> ExcelError {
    ExcelError::InvalidFormat(format!("invalid worksheet {kind}"))
}

fn value_bytes(value: &CellValue) -> u64 {
    match value {
        CellValue::String(s) | CellValue::Error(s) => s.len() as u64,
        CellValue::Formula { formula, computed } => {
            (formula.len() as u64).saturating_add(computed.as_deref().map_or(0, value_bytes))
        }
        _ => 0,
    }
}

impl Iterator for XlsxSheet {
    type Item = Result<Row>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.finished {
            return None;
        }
        if self.pending.is_none() {
            match self.next_row() {
                Ok(Some(row)) => self.pending = Some((self.source_row, row)),
                Ok(None) => {
                    self.finished = true;
                    return None;
                }
                Err(error) => {
                    self.finished = true;
                    return Some(Err(error));
                }
            }
        }
        let (index, _) = self.pending.as_ref()?;
        if self.options.should_preserve_empty_rows && *index > self.last_returned + 1 {
            self.last_returned += 1;
            return Some(Ok(Row::default()));
        }
        self.last_returned = if self.options.should_preserve_empty_rows {
            *index
        } else {
            self.last_returned + 1
        };
        self.pending.take().map(|(_, row)| Ok(row))
    }
}
