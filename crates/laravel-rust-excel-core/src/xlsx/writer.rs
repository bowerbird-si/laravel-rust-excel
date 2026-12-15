use std::{
    collections::HashMap,
    fs::File,
    io::{self, BufReader, BufWriter, Seek, Write},
};
use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

use crate::{
    Cell, CellValue, ExcelError, LimitKind, ReaderLimits, Result, Row, error::check,
    format::column_index_to_letters, style::Style,
};

use super::{
    SheetMetadata, WorkbookProperties, XlsxWriteOptions, date, reader::parse_range, styles::StyleWriter,
    validate_sheet_name, xml_guard::escape_excel, zip_guard::from_io,
};

pub(super) const SHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOC_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const CORE_NS: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const HEADER: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;

struct CurrentSheet {
    metadata: SheetMetadata,
    rows: u64,
    xml: StagingWriter,
}

struct StagingWriter {
    file: BufWriter<File>,
    limit: Option<u64>,
    bytes: u64,
    exceeded: bool,
}

impl StagingWriter {
    fn limit_error(limit: u64) -> ExcelError {
        ExcelError::LimitExceeded {
            kind: LimitKind::TotalUncompressedBytes,
            limit,
        }
    }
}

impl Write for StagingWriter {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        if let Some(limit) = self.limit
            && (self.exceeded || buf.len() as u64 > limit.saturating_sub(self.bytes))
        {
            self.exceeded = true;
            return Err(io::Error::other(Self::limit_error(limit)));
        }
        let written = self.file.write(buf)?;
        self.bytes += written as u64;
        Ok(written)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.file.flush()
    }
}

/// Streaming OpenSpout XLSX writer.
pub struct XlsxWriter<W: Write + Seek> {
    zip: ZipWriter<W>,
    options: XlsxWriteOptions,
    current: Option<CurrentSheet>,
    sheets: Vec<SheetMetadata>,
    styles: StyleWriter,
    strings: HashMap<String, usize>,
    string_count: u64,
    staging_bytes: u64,
}

impl<W: Write + Seek> XlsxWriter<W> {
    /// Starts a workbook with OpenSpout writer options.
    pub fn new(output: W, options: XlsxWriteOptions) -> Self {
        Self {
            zip: ZipWriter::new(output),
            options,
            current: None,
            sheets: Vec::new(),
            styles: StyleWriter::new(),
            strings: HashMap::new(),
            string_count: 0,
            staging_bytes: 0,
        }
    }

    /// Adds a new worksheet, completing the previous one.
    pub fn start_sheet(&mut self, metadata: SheetMetadata) -> Result<()> {
        let names = self
            .sheets
            .iter()
            .map(|sheet| sheet.name.clone())
            .chain(self.current.iter().map(|sheet| sheet.metadata.name.clone()))
            .collect::<Vec<_>>();
        validate_sheet_name(&metadata.name, &names)?;
        check(
            LimitKind::Sheets,
            names.len() as u64 + 1,
            ReaderLimits::default().max_sheets,
        )?;
        validate_layout(&metadata)?;
        self.finish_sheet()?;
        self.current = Some(CurrentSheet {
            metadata,
            xml: StagingWriter {
                file: BufWriter::new(tempfile::tempfile()?),
                limit: self.options.max_staging_bytes,
                bytes: self.staging_bytes,
                exceeded: false,
            },
            rows: 0,
        });
        Ok(())
    }

    /// Returns mutable layout for the currently open worksheet.
    ///
    /// Layout is finalized with the sheet, so column widths can be computed while
    /// writing rows. Keep its title valid and unique.
    pub fn sheet_metadata_mut(&mut self) -> Option<&mut SheetMetadata> {
        self.current.as_mut().map(|sheet| &mut sheet.metadata)
    }

    fn default_sheet(&mut self) -> Result<()> {
        let mut metadata = SheetMetadata::new("Sheet1");
        metadata.columns = self.options.columns.clone();
        metadata.view = self.options.sheet_view.clone();
        self.start_sheet(metadata)
    }

    /// Streams a row to the current worksheet, creating `Sheet1` on first use.
    pub fn write_row(&mut self, row: &Row) -> Result<()> {
        self.stage_row(row).map_err(|error| match error {
            ExcelError::Io(error) => from_io(error),
            other => other,
        })
    }

    fn stage_row(&mut self, row: &Row) -> Result<()> {
        if self.current.is_none() {
            self.default_sheet()?;
        }
        let current = self
            .current
            .as_mut()
            .ok_or_else(|| ExcelError::InvalidArgument("no open worksheet".into()))?;
        let limit = ReaderLimits::default();
        check(LimitKind::Rows, current.rows + 1, limit.max_rows)?;
        check(LimitKind::Columns, row.cells.len() as u64, limit.max_columns)?;
        if row
            .height
            .is_some_and(|height| !height.is_finite() || height < 0.0)
        {
            return Err(ExcelError::InvalidArgument("invalid row height".into()));
        }
        let row_number = current.rows + 1;
        write!(current.xml, r#"<row r="{row_number}""#)?;
        if let Some(height) = row.height {
            write!(current.xml, r#" ht="{height}" customHeight="1""#)?;
        }
        if let Some(style) = &row.style {
            write!(
                current.xml,
                r#" s="{}" customFormat="1""#,
                self.styles.register(style)
            )?;
        }
        write!(current.xml, ">")?;
        let mut cells = CellWriter {
            options: &self.options,
            styles: &mut self.styles,
            strings: &mut self.strings,
            string_count: &mut self.string_count,
        };
        for (index, cell) in row.cells.iter().enumerate() {
            let reference = format!("{}{row_number}", column_index_to_letters(index + 1)?);
            cells.write(&mut current.xml, cell, &reference, row.style.as_ref())?;
        }
        write!(current.xml, "</row>")?;
        current.rows = row_number;
        Ok(())
    }

    fn finish_sheet(&mut self) -> Result<()> {
        if let Some(limit) = self.options.max_staging_bytes
            && self.current.as_ref().is_some_and(|sheet| sheet.xml.exceeded)
        {
            return Err(StagingWriter::limit_error(limit));
        }
        let Some(mut current) = self.current.take() else {
            return Ok(());
        };
        validate_sheet_name(
            &current.metadata.name,
            &self.sheets.iter().map(|s| s.name.clone()).collect::<Vec<_>>(),
        )?;
        validate_layout(&current.metadata)?;
        current.xml.flush()?;
        current.xml.file.get_mut().rewind()?;
        self.part(&format!("xl/worksheets/sheet{}.xml", self.sheets.len() + 1))?;
        write!(self.zip, r#"<worksheet xmlns="{SHEET_NS}" xmlns:r="{DOC_REL}">"#)?;
        write_layout_header(&mut self.zip, &current.metadata)?;
        write!(self.zip, "<sheetData>")?;
        io::copy(&mut BufReader::new(current.xml.file.get_mut()), &mut self.zip)?;
        write!(self.zip, "</sheetData>")?;
        write_layout_footer(&mut self.zip, &current.metadata)?;
        write!(self.zip, "</worksheet>")?;
        self.staging_bytes = current.xml.bytes;
        self.sheets.push(current.metadata);
        Ok(())
    }

    fn part(&mut self, name: &str) -> Result<()> {
        let file_opts = match self.options.compression_level {
            Some(0) => SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            Some(level) if level <= 9 => SimpleFileOptions::default()
                .compression_method(CompressionMethod::Deflated)
                .compression_level(Some(i64::from(level))),
            Some(level) => {
                return Err(ExcelError::InvalidArgument(format!(
                    "compression level {level} must be in 0..=9"
                )));
            }
            None => SimpleFileOptions::default().compression_method(CompressionMethod::Deflated),
        };
        self.zip.start_file(name, file_opts)?;
        self.zip.write_all(HEADER.as_bytes())?;
        Ok(())
    }

    /// Completes the workbook and returns the underlying destination.
    pub fn finish(mut self) -> Result<W> {
        if self.current.is_none() && self.sheets.is_empty() {
            self.default_sheet()?;
        }
        self.finish_sheet()?;
        if !self.sheets.iter().any(|sheet| sheet.visible) {
            return Err(ExcelError::InvalidArgument(
                "a workbook needs a visible worksheet".into(),
            ));
        }
        self.part("xl/styles.xml")?;
        self.styles.write(&mut self.zip)?;
        if !self.options.should_use_inline_strings {
            self.part("xl/sharedStrings.xml")?;
            self.write_shared_strings()?;
        }
        self.part("xl/workbook.xml")?;
        self.write_workbook()?;
        self.part("xl/_rels/workbook.xml.rels")?;
        self.write_workbook_rels()?;
        self.part("_rels/.rels")?;
        write_root_rels(&mut self.zip)?;
        self.part("docProps/core.xml")?;
        write_properties(&mut self.zip, &self.options.properties)?;
        self.part("docProps/app.xml")?;
        write!(
            self.zip,
            r#"<Properties xmlns="{DOC_REL}/extended-properties"><Application>laravel-rust-excel</Application></Properties>"#
        )?;
        self.part("[Content_Types].xml")?;
        self.write_types()?;
        Ok(self.zip.finish()?)
    }

    fn write_shared_strings(&mut self) -> Result<()> {
        let mut ordered = self.strings.iter().collect::<Vec<_>>();
        ordered.sort_unstable_by_key(|(_, index)| **index);
        write!(
            self.zip,
            r#"<sst xmlns="{SHEET_NS}" count="{}" uniqueCount="{}">"#,
            self.string_count,
            ordered.len()
        )?;
        for (value, _) in ordered {
            write!(
                self.zip,
                r#"<si><t xml:space="preserve">{}</t></si>"#,
                escape_excel(value)
            )?;
        }
        write!(self.zip, "</sst>")?;
        Ok(())
    }

    fn write_workbook(&mut self) -> Result<()> {
        let active = self
            .sheets
            .iter()
            .position(|sheet| sheet.visible && sheet.active)
            .or_else(|| self.sheets.iter().position(|sheet| sheet.visible))
            .unwrap_or_default();
        write!(
            self.zip,
            r#"<workbook xmlns="{SHEET_NS}" xmlns:r="{DOC_REL}"><workbookPr date1904="{}"/><bookViews><workbookView activeTab="{active}"/></bookViews><sheets>"#,
            u8::from(self.options.date_1904)
        )?;
        for (index, sheet) in self.sheets.iter().enumerate() {
            let id = index + 1;
            let state = if sheet.visible { "visible" } else { "hidden" };
            write!(
                self.zip,
                r#"<sheet name="{}" sheetId="{id}" r:id="rIdSheet{id}" state="{state}"/>"#,
                escape_excel(&sheet.name)
            )?;
        }
        write!(self.zip, "</sheets></workbook>")?;
        Ok(())
    }

    fn write_workbook_rels(&mut self) -> Result<()> {
        write!(
            self.zip,
            r#"<Relationships xmlns="{PKG_REL}"><Relationship Id="rIdStyles" Type="{DOC_REL}/styles" Target="styles.xml"/>"#
        )?;
        if !self.options.should_use_inline_strings {
            write!(
                self.zip,
                r#"<Relationship Id="rIdStrings" Type="{DOC_REL}/sharedStrings" Target="sharedStrings.xml"/>"#
            )?;
        }
        for id in 1..=self.sheets.len() {
            write!(
                self.zip,
                r#"<Relationship Id="rIdSheet{id}" Type="{DOC_REL}/worksheet" Target="worksheets/sheet{id}.xml"/>"#
            )?;
        }
        write!(self.zip, "</Relationships>")?;
        Ok(())
    }

    fn write_types(&mut self) -> Result<()> {
        const SPREADSHEET: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        write!(
            self.zip,
            r#"<Types xmlns="{CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{SPREADSHEET}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="{SPREADSHEET}.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#
        )?;
        if !self.options.should_use_inline_strings {
            write!(
                self.zip,
                r#"<Override PartName="/xl/sharedStrings.xml" ContentType="{SPREADSHEET}.sharedStrings+xml"/>"#
            )?;
        }
        for id in 1..=self.sheets.len() {
            write!(
                self.zip,
                r#"<Override PartName="/xl/worksheets/sheet{id}.xml" ContentType="{SPREADSHEET}.worksheet+xml"/>"#
            )?;
        }
        write!(self.zip, "</Types>")?;
        Ok(())
    }
}

fn validate_layout(sheet: &SheetMetadata) -> Result<()> {
    let limits = ReaderLimits::default();
    for column in &sheet.columns {
        check(LimitKind::Columns, u64::from(column.max), limits.max_columns)?;
        if column.min == 0
            || column.min > column.max
            || column.outline_level > 7
            || column
                .width
                .is_some_and(|width| !width.is_finite() || width < 0.0)
        {
            return Err(ExcelError::InvalidArgument("invalid column specification".into()));
        }
    }
    if let Some(filter) = &sheet.auto_filter {
        parse_range(&filter.0, limits)?;
    }
    for merge in &sheet.merge_cells {
        parse_range(&merge.0, limits)?;
    }
    if let Some(n) = sheet.view.freeze_row {
        check(LimitKind::Rows, u64::from(n) + 1, limits.max_rows)?;
    }
    if let Some(n) = sheet.view.freeze_col {
        check(LimitKind::Columns, u64::from(n) + 1, limits.max_columns)?;
    }
    if sheet.view.zoom.is_some_and(|zoom| !(10..=400).contains(&zoom)) {
        return Err(ExcelError::InvalidArgument(
            "worksheet zoom must be between 10 and 400".into(),
        ));
    }
    Ok(())
}

fn write_layout_header(out: &mut impl Write, sheet: &SheetMetadata) -> Result<()> {
    let view = &sheet.view;
    write!(
        out,
        r#"<sheetViews><sheetView workbookViewId="0" rightToLeft="{}" showGridLines="{}""#,
        u8::from(view.right_to_left),
        u8::from(view.show_grid_lines)
    )?;
    if let Some(zoom) = view.zoom {
        write!(out, r#" zoomScale="{zoom}""#)?;
    }
    write!(out, ">")?;
    let row = view.freeze_row.unwrap_or_default();
    let column = view.freeze_col.unwrap_or_default();
    if row != 0 || column != 0 {
        let pane = match (row > 0, column > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            _ => "topRight",
        };
        let letters = column_index_to_letters(column as usize + 1)?;
        write!(
            out,
            r#"<pane xSplit="{column}" ySplit="{row}" topLeftCell="{letters}{}" activePane="{pane}" state="frozen"/>"#,
            row + 1
        )?;
    }
    write!(out, "</sheetView></sheetViews>")?;
    if !sheet.columns.is_empty() {
        write!(out, "<cols>")?;
        for column in &sheet.columns {
            write!(out, r#"<col min="{}" max="{}""#, column.min, column.max)?;
            if let Some(width) = column.width {
                write!(out, r#" width="{width}" customWidth="1""#)?;
            }
            if column.hidden {
                write!(out, r#" hidden="1""#)?;
            }
            if column.collapsed {
                write!(out, r#" collapsed="1""#)?;
            }
            if column.outline_level != 0 {
                write!(out, r#" outlineLevel="{}""#, column.outline_level)?;
            }
            write!(out, "/>")?;
        }
        write!(out, "</cols>")?;
    }
    Ok(())
}

fn write_layout_footer(out: &mut impl Write, sheet: &SheetMetadata) -> Result<()> {
    if let Some(filter) = &sheet.auto_filter {
        write!(out, r#"<autoFilter ref="{}"/>"#, escape_excel(&filter.0))?;
    }
    if !sheet.merge_cells.is_empty() {
        write!(out, r#"<mergeCells count="{}">"#, sheet.merge_cells.len())?;
        for merge in &sheet.merge_cells {
            write!(out, r#"<mergeCell ref="{}"/>"#, escape_excel(&merge.0))?;
        }
        write!(out, "</mergeCells>")?;
    }
    Ok(())
}

fn write_root_rels(out: &mut impl Write) -> Result<()> {
    write!(
        out,
        r#"<Relationships xmlns="{PKG_REL}"><Relationship Id="rIdWorkbook" Type="{DOC_REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rIdCore" Type="{PKG_REL}/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rIdApp" Type="{DOC_REL}/extended-properties" Target="docProps/app.xml"/></Relationships>"#
    )?;
    Ok(())
}

fn write_properties(out: &mut impl Write, props: &WorkbookProperties) -> Result<()> {
    write!(
        out,
        r#"<cp:coreProperties xmlns:cp="{CORE_NS}" xmlns:dc="http://purl.org/dc/elements/1.1/">"#
    )?;
    for (tag, value) in [
        ("dc:title", &props.title),
        ("dc:subject", &props.subject),
        ("dc:creator", &props.creator),
        ("cp:keywords", &props.keywords),
        ("dc:description", &props.description),
        ("cp:category", &props.category),
        ("cp:lastModifiedBy", &props.last_modified_by),
    ] {
        if let Some(text) = value {
            write!(out, "<{tag}>{}</{tag}>", escape_excel(text))?;
        }
    }
    write!(out, "</cp:coreProperties>")?;
    Ok(())
}

struct CellWriter<'a> {
    options: &'a XlsxWriteOptions,
    styles: &'a mut StyleWriter,
    strings: &'a mut HashMap<String, usize>,
    string_count: &'a mut u64,
}

impl CellWriter<'_> {
    fn write(
        &mut self,
        out: &mut impl Write,
        cell: &Cell,
        reference: &str,
        row_style: Option<&Style>,
    ) -> Result<()> {
        let (formula, value) = match &cell.value {
            CellValue::Formula { formula, computed } => {
                (Some(formula), computed.as_deref().unwrap_or(&CellValue::Empty))
            }
            value => (None, value),
        };
        let mut style = cell.style.as_ref().or(row_style).cloned().unwrap_or_default();
        if style.format.is_none() {
            style.format = match value {
                CellValue::DateTime(_) => Some("yyyy-mm-dd hh:mm:ss".into()),
                CellValue::DateInterval(_) => Some("[h]:mm:ss".into()),
                _ => None,
            };
        }
        let style = self.styles.register(&style);
        write!(out, r#"<c r="{reference}""#)?;
        if style != 0 {
            write!(out, r#" s="{style}""#)?;
        }
        let cell_type = match value {
            CellValue::String(_) if formula.is_some() => "str",
            CellValue::String(_) if self.options.should_use_inline_strings => "inlineStr",
            CellValue::String(_) => "s",
            CellValue::Error(_) => "e",
            CellValue::Bool(_) => "b",
            _ => "",
        };
        if !cell_type.is_empty() {
            write!(out, r#" t="{cell_type}""#)?;
        }
        write!(out, ">")?;
        if let Some(formula) = formula {
            write!(
                out,
                "<f>{}</f>",
                escape_excel(formula.strip_prefix('=').unwrap_or(formula))
            )?;
        }
        match value {
            CellValue::Empty => {}
            CellValue::String(text) if cell_type == "inlineStr" => {
                write!(
                    out,
                    r#"<is><t xml:space="preserve">{}</t></is>"#,
                    escape_excel(text)
                )?;
            }
            CellValue::String(text) if cell_type == "s" => {
                let next = self.strings.len();
                let index = *self.strings.entry(text.clone()).or_insert(next);
                *self.string_count += 1;
                write!(out, "<v>{index}</v>")?;
            }
            CellValue::String(text) | CellValue::Error(text) => write!(out, "<v>{}</v>", escape_excel(text))?,
            CellValue::Int(n) => write!(out, "<v>{n}</v>")?,
            CellValue::Float(n) if n.is_finite() => write!(out, "<v>{n:?}</v>")?,
            CellValue::Float(_) => return Err(ExcelError::InvalidArgument("non-finite cell value".into())),
            CellValue::Bool(value) => write!(out, "<v>{}</v>", u8::from(*value))?,
            CellValue::DateTime(value) => write!(
                out,
                "<v>{}</v>",
                date::datetime_to_serial(*value, self.options.date_1904)?
            )?,
            CellValue::DateInterval(value) => write!(out, "<v>{}</v>", date::duration_to_serial(*value))?,
            CellValue::Formula { .. } => {
                return Err(ExcelError::InvalidArgument("nested formula cache".into()));
            }
        }
        write!(out, "</c>")?;
        Ok(())
    }
}
