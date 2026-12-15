use std::{
    collections::{BTreeMap, HashMap, HashSet},
    fs::File,
    io::{Read, Seek, Write},
    path::Path,
    sync::Arc,
};

use crate::{
    Cell, CellValue, ExcelError, LimitKind, ReaderLimits, Result, Row, SpreadsheetFormat,
    csv::{CsvReadOptions, CsvReader, CsvWriteOptions, CsvWriter},
    error::check,
    format::{column_ref_to_index, detect_format_from_path, detect_with_limits},
    fs_guard::open_regular_file,
    style::Style,
    xlsx::{ColumnSpec, SheetMetadata, XlsxReadOptions, XlsxReader, XlsxWriteOptions, XlsxWriter},
};

/// A FastExcel associative row whose keys retain worksheet order.
#[derive(Debug, Default, Clone, PartialEq)]
pub struct NamedRow {
    keys: Arc<[String]>,
    values: Vec<CellValue>,
    label: Option<String>,
}

impl NamedRow {
    /// Creates a row from ordered key-value pairs.
    pub fn new(values: impl IntoIterator<Item = (impl Into<String>, CellValue)>) -> Self {
        let (keys, values): (Vec<_>, _) = values.into_iter().map(|(key, value)| (key.into(), value)).unzip();
        Self {
            keys: keys.into(),
            values,
            label: None,
        }
    }

    /// Looks up a column by its header.
    pub fn get(&self, key: &str) -> Option<&CellValue> {
        self.iter().find(|(name, _)| *name == key).map(|(_, value)| value)
    }

    /// Returns column keys in worksheet order.
    pub fn keys(&self) -> impl Iterator<Item = &str> {
        self.keys.iter().map(String::as_str)
    }

    /// Returns cell values in worksheet order.
    pub fn values(&self) -> impl Iterator<Item = &CellValue> {
        self.values.iter()
    }

    /// Returns the number of cells in the row, including empty cells.
    pub fn len(&self) -> usize {
        self.values.len()
    }

    /// Returns whether the row has no cells.
    pub fn is_empty(&self) -> bool {
        self.values.is_empty()
    }

    /// Returns key-value pairs in worksheet order.
    pub fn iter(&self) -> impl Iterator<Item = (&str, &CellValue)> {
        self.keys().zip(self.values())
    }

    /// Consumes the row into its ordered key-value pairs.
    pub fn into_vec(self) -> Vec<(String, CellValue)> {
        self.keys.iter().cloned().zip(self.values).collect()
    }

    /// Reports the original column name for a transposed import row.
    pub fn label(&self) -> Option<&str> {
        self.label.as_deref()
    }
}

/// FastExcel sheet selection by one-based index or name.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum SheetSelector {
    /// One-based sheet position, like `sheet(1)`.
    Index(usize),
    /// Exact worksheet name, like `sheet("Orders")`.
    Name(String),
}

impl From<usize> for SheetSelector {
    fn from(value: usize) -> Self {
        Self::Index(value)
    }
}
impl From<String> for SheetSelector {
    fn from(value: String) -> Self {
        Self::Name(value)
    }
}
impl From<&str> for SheetSelector {
    fn from(value: &str) -> Self {
        Self::Name(value.into())
    }
}

/// FastExcel per-column export conversion.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ColumnFormat {
    /// Convert scalar values to text.
    String,
    /// Convert numeric text to a number.
    Number,
}

/// FastExcel automatic column width configuration.
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub struct AutoSizeConfig {
    /// Whether to estimate column widths.
    pub enabled: bool,
    /// Upper bound in character units.
    pub max_width: f64,
    /// Lower bound in character units.
    pub min_width: f64,
}

impl Default for AutoSizeConfig {
    fn default() -> Self {
        Self {
            enabled: false,
            max_width: 60.0,
            min_width: 8.0,
        }
    }
}

/// One FastExcel export row, accepting raw OpenSpout-style cells.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum RowInput {
    /// Named cells in worksheet order.
    Named(Vec<(String, Cell)>),
    /// Positional row with optional per-cell and row styles.
    Positional(Row),
    /// A callback chose to skip the row.
    Skip,
}

impl RowInput {
    /// Creates an associative row of styled or unstyled cells.
    pub fn named<C: Into<Cell>>(cells: impl IntoIterator<Item = (impl Into<String>, C)>) -> Self {
        Self::Named(
            cells
                .into_iter()
                .map(|(key, cell)| (key.into(), cell.into()))
                .collect(),
        )
    }

    /// Creates a positional row of styled or unstyled cells.
    pub fn positional<C: Into<Cell>>(cells: impl IntoIterator<Item = C>) -> Self {
        Self::Positional(Row::new(cells.into_iter().map(Into::into).collect()))
    }
}

impl From<NamedRow> for RowInput {
    fn from(row: NamedRow) -> Self {
        Self::named(row.into_vec())
    }
}

impl From<Row> for RowInput {
    fn from(row: Row) -> Self {
        Self::Positional(row)
    }
}

impl<T: Into<RowInput>> From<Option<T>> for RowInput {
    fn from(row: Option<T>) -> Self {
        row.map_or(Self::Skip, Into::into)
    }
}

/// A FastExcel `SheetCollection` entry.
#[derive(Debug, Clone)]
pub struct ExportSheet<I = Vec<RowInput>> {
    /// Explicit name, or `None` to generate a positional sheet name.
    pub name: Option<String>,
    /// Source rows, supplied as a collection or an iterator.
    pub rows: I,
}

impl<I> ExportSheet<I> {
    /// Creates a sheet keyed by name, like a named `SheetCollection` entry.
    pub fn named(name: impl Into<String>, rows: I) -> Self {
        Self {
            name: Some(name.into()),
            rows,
        }
    }

    /// Creates a sheet with a generated Excel title.
    pub fn positional(rows: I) -> Self {
        Self { name: None, rows }
    }
}

/// A FastExcel `importSheets` result.
#[derive(Debug, Clone, PartialEq)]
pub struct ImportedSheet<T = NamedRow> {
    /// Worksheet title when `with_sheets_names` is enabled.
    pub name: Option<String>,
    /// Imported rows in worksheet order.
    pub rows: Vec<T>,
}

/// Ordered FastExcel `importSheets` results.
pub type ImportedSheets<T = NamedRow> = Vec<ImportedSheet<T>>;

#[derive(Clone, Default)]
enum Columns {
    #[default]
    All,
    Through(usize),
    Only(Vec<usize>),
}

/// A framework-free FastExcel importer and exporter.
///
/// For example, `FastExcelEngine::new().without_headers()` imports positional rows.
#[derive(Clone)]
pub struct FastExcelEngine {
    selector: SheetSelector,
    headers: bool,
    named_sheets: bool,
    transpose: bool,
    start_row: usize,
    header_row: Option<usize>,
    row_limit: Option<usize>,
    columns: Columns,
    escape_formulas: bool,
    csv_read: CsvReadOptions,
    csv_write: CsvWriteOptions,
    xlsx_read: XlsxReadOptions,
    xlsx_write: XlsxWriteOptions,
    hidden_prefix: Option<String>,
    string_values: bool,
    formats: HashMap<String, ColumnFormat>,
    header_style: Style,
    row_style: Style,
    header_column_styles: HashMap<usize, Style>,
    column_styles: HashMap<usize, Style>,
    auto_size: AutoSizeConfig,
    rtl: Option<bool>,
}

impl Default for FastExcelEngine {
    fn default() -> Self {
        Self {
            selector: SheetSelector::Index(1),
            headers: true,
            named_sheets: false,
            transpose: false,
            start_row: 1,
            header_row: None,
            row_limit: None,
            columns: Columns::All,
            escape_formulas: true,
            csv_read: CsvReadOptions::default(),
            csv_write: CsvWriteOptions::default(),
            xlsx_read: XlsxReadOptions::default(),
            xlsx_write: XlsxWriteOptions::default(),
            hidden_prefix: None,
            string_values: false,
            formats: HashMap::new(),
            header_style: Style::default(),
            row_style: Style::default(),
            header_column_styles: HashMap::new(),
            column_styles: HashMap::new(),
            auto_size: AutoSizeConfig::default(),
            rtl: None,
        }
    }
}

impl FastExcelEngine {
    /// Creates a FastExcel engine with formula neutralization enabled.
    pub fn new() -> Self {
        Self::default()
    }

    /// Selects the sheet, like FastExcel `sheet`.
    pub fn sheet(mut self, selector: impl Into<SheetSelector>) -> Self {
        self.selector = selector.into();
        self
    }

    /// Disables headers, like FastExcel `withoutHeaders`.
    pub fn without_headers(mut self) -> Self {
        self.headers = false;
        self
    }

    /// Returns sheet names with `import_sheets`, like FastExcel `withSheetsNames`.
    pub fn with_sheets_names(mut self) -> Self {
        self.named_sheets = true;
        self
    }

    /// Offers FastExcel's `withSheetContext` calling convention.
    ///
    /// Rust sheet callbacks already receive the worksheet name as their first argument.
    pub fn with_sheet_context(self) -> Self {
        self
    }

    /// Sets the first one-based import position, like FastExcel `startRow`.
    pub fn start_row(mut self, row: usize) -> Self {
        self.start_row = row.max(1);
        self
    }

    /// Selects a custom one-based header row, like FastExcel `headerRow`.
    pub fn header_row(mut self, row: Option<usize>) -> Self {
        self.header_row = row.filter(|n| *n > 0);
        self
    }

    /// Limits data rows per sheet, like FastExcel `limitRows`.
    pub fn limit_rows(mut self, limit: Option<usize>) -> Self {
        self.row_limit = limit;
        self
    }

    /// Takes columns up to an inclusive letter or index, like FastExcel `limitColumns`.
    pub fn limit_columns(mut self, column: Option<&str>) -> Result<Self> {
        if let Some(column) = column {
            self.columns = Columns::Through(column_ref_to_index(column, self.xlsx_read.limits.max_columns)?);
        } else if matches!(self.columns, Columns::Through(_)) {
            self.columns = Columns::All;
        }
        Ok(self)
    }

    /// Selects and orders specific columns, like FastExcel `onlyColumns`.
    pub fn only_columns(mut self, columns: Option<&[&str]>) -> Result<Self> {
        if let Some(columns) = columns {
            if columns.is_empty() {
                return Err(ExcelError::InvalidArgument("empty column selection".into()));
            }
            let mut seen = HashSet::new();
            let indexes = columns
                .iter()
                .map(|column| {
                    let index = column_ref_to_index(column, self.xlsx_read.limits.max_columns)?;
                    if !seen.insert(index) {
                        return Err(ExcelError::InvalidArgument(format!("duplicate column: {column}")));
                    }
                    Ok(index)
                })
                .collect::<Result<Vec<_>>>()?;
            self.columns = Columns::Only(indexes);
        } else if matches!(self.columns, Columns::Only(_)) {
            self.columns = Columns::All;
        }
        Ok(self)
    }

    /// Transposes eager imports and exports, like FastExcel `transpose`.
    pub fn transpose(mut self) -> Self {
        self.transpose = true;
        self
    }

    /// Sets separator, enclosure, import encoding and export BOM, like `configureCsv`.
    pub fn configure_csv(
        mut self,
        delimiter: u8,
        enclosure: u8,
        encoding: impl Into<String>,
        bom: bool,
    ) -> Self {
        self.csv_read.delimiter = delimiter;
        self.csv_read.enclosure = enclosure;
        self.csv_read.encoding = encoding.into();
        self.csv_write.delimiter = delimiter;
        self.csv_write.enclosure = enclosure;
        self.csv_write.should_add_bom = bom;
        self
    }

    /// Hides matching named export columns, like FastExcel `hideColumnsPrefixedWith`.
    ///
    /// Pass `"_"` for the PHP default prefix.
    pub fn hide_columns_prefixed_with(mut self, prefix: impl Into<String>) -> Self {
        self.hidden_prefix = Some(prefix.into());
        self
    }

    /// Converts scalar export values to strings, like FastExcel `stringValues`.
    pub fn string_values(mut self, enabled: bool) -> Self {
        self.string_values = enabled;
        self
    }

    /// Configures named export column conversions, like FastExcel `setColumnFormat`.
    pub fn set_column_format(
        mut self,
        values: impl IntoIterator<Item = (impl Into<String>, ColumnFormat)>,
    ) -> Self {
        self.formats = values
            .into_iter()
            .map(|(key, format)| (key.into(), format))
            .collect();
        self
    }

    /// Sets the default header style, like FastExcel `headerStyle`.
    pub fn header_style(mut self, style: Style) -> Self {
        self.header_style = style;
        self
    }

    /// Sets the default data row style, like FastExcel `rowsStyle`.
    pub fn rows_style(mut self, style: Style) -> Self {
        self.row_style = style;
        self
    }

    /// Sets header styles by zero-based column, like FastExcel `setHeaderColumnStyles`.
    pub fn set_header_column_styles(mut self, values: impl IntoIterator<Item = (usize, Style)>) -> Self {
        self.header_column_styles = values.into_iter().collect();
        self
    }

    /// Sets data styles by zero-based column, like FastExcel `setColumnStyles`.
    pub fn set_column_styles(mut self, values: impl IntoIterator<Item = (usize, Style)>) -> Self {
        self.column_styles = values.into_iter().collect();
        self
    }

    /// Estimates column widths, like FastExcel `autoSizeColumns`.
    pub fn auto_size_columns(mut self, enabled: bool, max_width: f64, min_width: f64) -> Self {
        self.auto_size = AutoSizeConfig {
            enabled,
            max_width,
            min_width,
        };
        self
    }

    /// Sets sheet direction, like FastExcel `rightToLeft`.
    pub fn right_to_left(mut self, enabled: bool) -> Self {
        self.rtl = Some(enabled);
        self
    }

    /// Configures OpenSpout options, like FastExcel `configureOptionsUsing`.
    pub fn configure_xlsx_write_options(mut self, configure: impl FnOnce(&mut XlsxWriteOptions)) -> Self {
        configure(&mut self.xlsx_write);
        self
    }

    /// Configures OpenSpout XLSX reader options.
    pub fn configure_xlsx_read_options(mut self, configure: impl FnOnce(&mut XlsxReadOptions)) -> Self {
        configure(&mut self.xlsx_read);
        self
    }

    /// Configures OpenSpout CSV reader options.
    pub fn configure_csv_read_options(mut self, configure: impl FnOnce(&mut CsvReadOptions)) -> Self {
        configure(&mut self.csv_read);
        self
    }

    /// Configures OpenSpout CSV writer options.
    pub fn configure_csv_write_options(mut self, configure: impl FnOnce(&mut CsvWriteOptions)) -> Self {
        configure(&mut self.csv_write);
        self
    }

    /// Sets resource limits for untrusted CSV and XLSX input.
    pub fn limits(mut self, limits: ReaderLimits) -> Self {
        self.xlsx_read.limits = limits;
        self.csv_read.limits = limits;
        self
    }

    /// Controls automatic formula handling, like FastExcel `escapeFormulas`.
    ///
    /// Disable only for trusted text. Explicit XLSX formula cells remain formulas.
    pub fn escape_formulas(mut self, enabled: bool) -> Self {
        self.escape_formulas = enabled;
        self
    }
}

/// FastExcel lazy import stream.
pub type LazyRows<'a> = Box<dyn Iterator<Item = Result<NamedRow>> + 'a>;

type RawRows<'a> = Box<dyn Iterator<Item = Result<Row>> + 'a>;

impl FastExcelEngine {
    /// Imports a local spreadsheet, like FastExcel `import`.
    pub fn import_path(&self, path: impl AsRef<Path>) -> Result<Vec<NamedRow>> {
        let path = path.as_ref();
        self.collect_import(open_regular_file(path, true)?, suffix(path), None)
    }

    /// Imports a stream, sniffing bytes and optional extension and MIME hints.
    pub fn import_reader<R: Read + Seek>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
    ) -> Result<Vec<NamedRow>> {
        self.collect_import(reader, extension, mime)
    }

    /// Imports a stream and applies a FastExcel callback to each resulting row.
    pub fn import_reader_with<R: Read + Seek, T>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
        callback: impl FnMut(NamedRow) -> Option<T>,
    ) -> Result<Vec<T>> {
        if self.transpose {
            return Ok(self
                .import_reader(reader, extension, mime)?
                .into_iter()
                .filter_map(callback)
                .collect());
        }
        let mut callback = callback;
        let mut budget = MaterializedBudget::new(self.xlsx_read.limits);
        self.selected_rows(reader, extension, mime, Some(&mut budget))?
            .filter_map(|row| match row {
                Ok(row) => callback(row).map(Ok),
                Err(error) => Some(Err(error)),
            })
            .collect()
    }

    fn collect_import<R: Read + Seek>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
    ) -> Result<Vec<NamedRow>> {
        let mut budget = MaterializedBudget::new(self.xlsx_read.limits);
        let rows = self
            .selected_rows(reader, extension, mime, Some(&mut budget))?
            .collect::<Result<Vec<_>>>()?;
        self.transpose_import(rows, &mut budget)
    }

    /// Opens a streaming import, like FastExcel `importLazy`.
    pub fn import_lazy_path(&self, path: impl AsRef<Path>) -> Result<LazyRows<'static>> {
        let path = path.as_ref();
        self.import_lazy_reader(open_regular_file(path, true)?, suffix(path), None)
    }

    /// Opens a streaming import using bytes and optional filename and MIME hints.
    pub fn import_lazy_reader<'a, R: Read + Seek + 'a>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
    ) -> Result<LazyRows<'a>> {
        if self.transpose {
            return Err(ExcelError::UnsupportedFeature("transposing a lazy import".into()));
        }
        self.selected_rows(reader, extension, mime, None)
    }

    /// Lazily applies a FastExcel callback and skips `None` results.
    pub fn import_lazy_reader_with<'a, R: Read + Seek + 'a, T: 'a>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
        mut callback: impl FnMut(NamedRow) -> Option<T> + 'a,
    ) -> Result<impl Iterator<Item = Result<T>> + 'a> {
        Ok(self
            .import_lazy_reader(reader, extension, mime)?
            .filter_map(move |row| match row {
                Ok(row) => callback(row).map(Ok),
                Err(error) => Some(Err(error)),
            }))
    }

    /// Imports a workbook's sheets, like FastExcel `importSheets`.
    pub fn import_sheets_path(&self, path: impl AsRef<Path>) -> Result<Vec<ImportedSheet>> {
        let path = path.as_ref();
        self.import_sheets_reader(open_regular_file(path, true)?, suffix(path), None)
    }

    /// Imports all sheets from a stream in their original order.
    pub fn import_sheets_reader<R: Read + Seek>(
        &self,
        reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
    ) -> Result<Vec<ImportedSheet>> {
        self.import_sheets_reader_with(reader, extension, mime, |_, row| Some(row))
    }

    /// Maps FastExcel `importSheets` rows with their worksheet name, skipping `None`.
    ///
    /// For example, `|sheet, row| Some((sheet.to_owned(), row))` retains sheet context.
    pub fn import_sheets_reader_with<R: Read + Seek, T>(
        &self,
        mut reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
        mut callback: impl FnMut(&str, NamedRow) -> Option<T>,
    ) -> Result<ImportedSheets<T>> {
        let format = self.detect(&mut reader, extension, mime)?;
        let mut budget = MaterializedBudget::new(self.limits_for(format));
        let mut collect = |rows, name: &str| -> Result<ImportedSheet<T>> {
            budget.charge(0, size_of::<ImportedSheet<T>>() + name.len())?;
            let rows = self
                .map_rows(rows, Some(&mut budget))
                .collect::<Result<Vec<_>>>()?;
            let rows = self.transpose_import(rows, &mut budget)?;
            Ok(ImportedSheet {
                name: self.named_sheets.then(|| name.into()),
                rows: rows.into_iter().filter_map(|row| callback(name, row)).collect(),
            })
        };
        match format {
            SpreadsheetFormat::Csv => {
                let rows = CsvReader::new(reader, self.csv_read.clone())?;
                Ok(vec![collect(Box::new(rows) as RawRows<'_>, "Sheet1")?])
            }
            SpreadsheetFormat::Xlsx => {
                let mut workbook = XlsxReader::new(reader, self.xlsx_read.clone())?;
                let mut sheets = Vec::new();
                for index in 0..workbook.sheets().len() {
                    let sheet = workbook.open_sheet(index, false)?;
                    let name = sheet.metadata().name.clone();
                    sheets.push(collect(Box::new(sheet), &name)?);
                }
                Ok(sheets)
            }
            SpreadsheetFormat::Ods => Err(unsupported_ods()),
        }
    }

    /// Maps the sheets in a local workbook, like FastExcel `importSheets($path, $callback)`.
    pub fn import_sheets_path_with<T>(
        &self,
        path: impl AsRef<Path>,
        callback: impl FnMut(&str, NamedRow) -> Option<T>,
    ) -> Result<ImportedSheets<T>> {
        let path = path.as_ref();
        self.import_sheets_reader_with(open_regular_file(path, true)?, suffix(path), None, callback)
    }

    fn transpose_import(
        &self,
        rows: Vec<NamedRow>,
        budget: &mut MaterializedBudget,
    ) -> Result<Vec<NamedRow>> {
        if !self.transpose {
            return Ok(rows);
        }
        let mut indexes = HashMap::new();
        let mut transposed: Vec<(Vec<String>, Vec<CellValue>, String)> = Vec::new();
        for (i, row) in rows.into_iter().enumerate() {
            let position = i.to_string();
            for (key, value) in row.keys.iter().zip(row.values) {
                let index = if let Some(&index) = indexes.get(key) {
                    index
                } else {
                    budget.charge(0, size_of::<NamedRow>() + size_of::<String>() + 2 * key.len())?;
                    let index = transposed.len();
                    indexes.insert(key.clone(), index);
                    transposed.push((Vec::new(), Vec::new(), key.clone()));
                    index
                };
                budget.charge(
                    1,
                    size_of::<CellValue>() + 2 * size_of::<String>() + position.len(),
                )?;
                transposed[index].0.push(position.clone());
                transposed[index].1.push(value);
            }
        }
        Ok(transposed
            .into_iter()
            .map(|(keys, values, label)| NamedRow {
                keys: keys.into(),
                values,
                label: Some(label),
            })
            .collect())
    }

    fn limits_for(&self, format: SpreadsheetFormat) -> ReaderLimits {
        match format {
            SpreadsheetFormat::Csv => self.csv_read.limits,
            _ => self.xlsx_read.limits,
        }
    }

    fn detect<R: Read + Seek>(
        &self,
        reader: &mut R,
        extension: Option<&str>,
        mime: Option<&str>,
    ) -> Result<SpreadsheetFormat> {
        let format = detect_with_limits(reader, extension, mime, self.xlsx_read.limits)?;
        reader.rewind()?;
        Ok(format)
    }

    fn selected_rows<'a, R: Read + Seek + 'a>(
        &self,
        mut reader: R,
        extension: Option<&str>,
        mime: Option<&str>,
        mut budget: Option<&'a mut MaterializedBudget>,
    ) -> Result<LazyRows<'a>> {
        let format = self.detect(&mut reader, extension, mime)?;
        if let Some(budget) = budget.as_deref_mut() {
            budget.limits = self.limits_for(format);
        }
        let raw: RawRows<'a> = match format {
            SpreadsheetFormat::Csv => {
                self.selected_index(["Sheet1"].into_iter())?;
                Box::new(CsvReader::new(reader, self.csv_read.clone())?)
            }
            SpreadsheetFormat::Xlsx => {
                let mut workbook = XlsxReader::new(reader, self.xlsx_read.clone())?;
                let index = self.selected_index(workbook.sheets().iter().map(|s| s.name.as_str()))?;
                Box::new(workbook.open_sheet(index, false)?)
            }
            SpreadsheetFormat::Ods => return Err(unsupported_ods()),
        };
        Ok(self.map_rows(raw, budget))
    }

    fn selected_index<'a>(&self, mut names: impl Iterator<Item = &'a str>) -> Result<usize> {
        match &self.selector {
            SheetSelector::Index(index) => index
                .checked_sub(1)
                .filter(|i| names.nth(*i).is_some())
                .ok_or_else(|| ExcelError::SheetNotFound(index.to_string())),
            SheetSelector::Name(name) => names
                .position(|n| n == name)
                .ok_or_else(|| ExcelError::SheetNotFound(name.clone())),
        }
    }

    fn map_rows<'a>(&self, rows: RawRows<'a>, budget: Option<&'a mut MaterializedBudget>) -> LazyRows<'a> {
        Box::new(ImportRows {
            rows,
            columns: self.columns.clone(),
            header_index: self.headers.then_some(self.header_row.unwrap_or(self.start_row)),
            start: self.start_row,
            headers: None,
            row_limit: self.row_limit,
            seen: 0,
            emitted: 0,
            budget,
            finished: false,
        })
    }
}

fn suffix(path: &Path) -> Option<&str> {
    path.extension().and_then(|s| s.to_str())
}

fn unsupported_ods() -> ExcelError {
    ExcelError::UnsupportedFeature("OpenDocument spreadsheet".into())
}

struct MaterializedBudget {
    limits: ReaderLimits,
    bytes: u64,
    cells: u64,
}

impl MaterializedBudget {
    fn new(limits: ReaderLimits) -> Self {
        Self {
            limits,
            bytes: 0,
            cells: 0,
        }
    }

    fn charge(&mut self, cells: usize, bytes: usize) -> Result<()> {
        self.cells = self.cells.saturating_add(cells as u64);
        self.bytes = self.bytes.saturating_add(bytes as u64);
        check(
            LimitKind::MaxMaterializedCells,
            self.cells,
            self.limits.max_materialized_cells,
        )?;
        check(
            LimitKind::MaxMaterializedBytes,
            self.bytes,
            self.limits.max_materialized_bytes,
        )
    }
}

struct Headers {
    indexes: Vec<usize>,
    keys: Arc<[String]>,
}

struct ImportRows<'a> {
    rows: RawRows<'a>,
    columns: Columns,
    header_index: Option<usize>,
    start: usize,
    headers: Option<Headers>,
    row_limit: Option<usize>,
    seen: usize,
    emitted: usize,
    budget: Option<&'a mut MaterializedBudget>,
    finished: bool,
}

impl Columns {
    fn positions(&self, len: usize) -> impl ExactSizeIterator<Item = usize> + Clone + '_ {
        let (len, indexes) = match self {
            Self::All => (len, None),
            Self::Through(max) => (len.min(*max), None),
            Self::Only(indexes) => (indexes.len(), Some(indexes)),
        };
        (0..len).map(move |i| indexes.map_or(i, |indexes| indexes[i] - 1))
    }
}

fn imported_value(value: CellValue) -> CellValue {
    match value {
        CellValue::Formula { computed, .. } => computed.map(|value| *value).unwrap_or_default(),
        value => value,
    }
}

fn text_bytes(value: &CellValue) -> usize {
    match value {
        CellValue::String(text) | CellValue::Error(text) => text.capacity(),
        CellValue::Formula { computed, .. } => computed.as_deref().map_or(0, text_bytes),
        _ => 0,
    }
}

fn normalize_headers(
    mut cells: Vec<Cell>,
    positions: impl ExactSizeIterator<Item = usize>,
    mut budget: Option<&mut MaterializedBudget>,
) -> Result<Headers> {
    if let Some(budget) = budget.as_deref_mut() {
        let slots = size_of::<usize>() + 4 * size_of::<String>();
        budget.charge(positions.len(), positions.len().saturating_mul(slots))?;
    }
    let mut used = HashSet::new();
    let mut suffixes = HashMap::new();
    let mut indexes = Vec::new();
    let mut keys = Vec::new();
    for index in positions {
        let value = take_cell(&mut cells, index);
        let name = match value {
            CellValue::String(text) | CellValue::Error(text) => text,
            other => other.to_string(),
        };
        let name = if name.is_empty() {
            format!("column_{}", index + 1)
        } else {
            name
        };
        if let Some(budget) = budget.as_deref_mut() {
            budget.charge(0, name.capacity())?;
        }
        let mut key = name.as_str();
        let mut unique = String::new();
        if used.contains(key) {
            if let Some(budget) = budget.as_deref_mut() {
                budget.charge(0, name.len())?;
            }
            let suffix = suffixes.entry(name.clone()).or_insert(2_usize);
            loop {
                // Check before allocating a potentially long duplicate header and suffix.
                let digits = suffix.ilog10() as usize + 1;
                if let Some(budget) = budget.as_deref_mut() {
                    budget.charge(0, name.len() + digits + 1)?;
                }
                unique = String::with_capacity(name.len() + digits + 1);
                unique.push_str(&name);
                unique.push('_');
                unique.push_str(&suffix.to_string());
                *suffix += 1;
                if !used.contains(unique.as_str()) {
                    break;
                }
            }
            key = &unique;
        }
        if let Some(budget) = budget.as_deref_mut() {
            budget.charge(0, key.len())?;
        }
        used.insert(key.to_owned());
        keys.push(if unique.is_empty() { name } else { unique });
        indexes.push(index);
    }
    Ok(Headers {
        indexes,
        keys: keys.into(),
    })
}

fn take_cell(cells: &mut [Cell], index: usize) -> CellValue {
    imported_value(
        cells
            .get_mut(index)
            .map(|cell| std::mem::take(&mut cell.value))
            .unwrap_or_default(),
    )
}

fn selected_values(
    mut cells: Vec<Cell>,
    positions: impl ExactSizeIterator<Item = usize> + Clone,
    headers: Option<&Headers>,
    budget: Option<&mut MaterializedBudget>,
) -> Result<NamedRow> {
    let count = positions.len();
    if let Some(budget) = budget {
        let text = positions
            .clone()
            .filter_map(|index| cells.get(index))
            .fold(0_usize, |bytes, cell| {
                bytes.saturating_add(text_bytes(&cell.value))
            });
        let positional_keys = if headers.is_none() {
            let digits = count.max(1).ilog10() as usize + 1;
            count.saturating_mul(2 * size_of::<String>() + digits)
        } else {
            0
        };
        budget.charge(
            count,
            size_of::<NamedRow>()
                .saturating_add(count.saturating_mul(size_of::<CellValue>()))
                .saturating_add(text)
                .saturating_add(positional_keys),
        )?;
    }
    let keys = headers.map_or_else(
        || (0..count).map(|i| i.to_string()).collect(),
        |headers| Arc::clone(&headers.keys),
    );
    let values = positions.map(|index| take_cell(&mut cells, index)).collect();
    Ok(NamedRow {
        keys,
        values,
        label: None,
    })
}

impl ImportRows<'_> {
    fn next_row(&mut self) -> Result<Option<NamedRow>> {
        if self.row_limit.is_some_and(|limit| self.emitted >= limit) {
            return Ok(None);
        }
        for row in &mut self.rows {
            let row = row?;
            self.seen += 1;
            let positions = self.columns.positions(row.cells.len());
            if self.header_index == Some(self.seen) {
                self.headers = Some(normalize_headers(
                    row.cells,
                    positions,
                    self.budget.as_deref_mut(),
                )?);
                continue;
            }
            if self.seen < self.start || self.header_index.is_some_and(|index| self.seen < index) {
                continue;
            }
            let budget = self.budget.as_deref_mut();
            let row = match &self.headers {
                Some(headers) => {
                    selected_values(row.cells, headers.indexes.iter().copied(), Some(headers), budget)
                }
                None => selected_values(row.cells, positions, None, budget),
            }?;
            self.emitted += 1;
            return Ok(Some(row));
        }
        Ok(None)
    }
}

impl Iterator for ImportRows<'_> {
    type Item = Result<NamedRow>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.finished {
            return None;
        }
        match self.next_row() {
            Ok(row) => row.map(Ok),
            Err(error) => {
                self.finished = true;
                Some(Err(error))
            }
        }
    }
}

impl FastExcelEngine {
    /// Exports rows to a filename, like FastExcel `export`.
    pub fn export_path<I>(&self, path: impl AsRef<Path>, rows: I) -> Result<()>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        let path = path.as_ref();
        let format = detect_format_from_path(path)?;
        write_path(path, |file| self.export_writer(file, format, rows))
    }

    /// Exports rows to a stream using the selected format.
    ///
    /// An iterator of `Option<RowInput>` skips `None` results from a callback.
    pub fn export_writer<W, I>(&self, writer: W, format: SpreadsheetFormat, rows: I) -> Result<W>
    where
        W: Write + Seek,
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        self.export_all(
            writer,
            format,
            std::iter::once(ExportSheet::positional(rows)),
            false,
        )
    }

    /// Exports a FastExcel `SheetCollection` to a filename.
    pub fn export_sheets_path<I>(
        &self,
        path: impl AsRef<Path>,
        sheets: impl IntoIterator<Item = ExportSheet<I>>,
    ) -> Result<()>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        let path = path.as_ref();
        let format = detect_format_from_path(path)?;
        write_path(path, |file| self.export_sheets_writer(file, format, sheets))
    }

    /// Exports a FastExcel `SheetCollection` to a stream.
    pub fn export_sheets_writer<W, I>(
        &self,
        writer: W,
        format: SpreadsheetFormat,
        sheets: impl IntoIterator<Item = ExportSheet<I>>,
    ) -> Result<W>
    where
        W: Write + Seek,
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        self.export_all(writer, format, sheets, true)
    }

    fn export_all<W, I>(
        &self,
        writer: W,
        format: SpreadsheetFormat,
        sheets: impl IntoIterator<Item = ExportSheet<I>>,
        collection: bool,
    ) -> Result<W>
    where
        W: Write + Seek,
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        self.validate_autosize()?;
        let mut sheets = sheets.into_iter();
        match format {
            SpreadsheetFormat::Csv => {
                let first = sheets.next();
                if sheets.next().is_some() {
                    return Err(ExcelError::UnsupportedFeature("multiple sheets in CSV".into()));
                }
                let mut options = self.csv_write.clone();
                options.escape_formulas = self.escape_formulas;
                let mut writer = CsvWriter::new(writer, options)?;
                if let Some(sheet) = first {
                    self.write_rows(sheet.rows, false, false, |row| writer.write_row(row))?;
                }
                writer.finish()
            }
            SpreadsheetFormat::Xlsx => {
                let mut writer = XlsxWriter::new(writer, self.xlsx_write.clone());
                for (index, sheet) in sheets.enumerate() {
                    let mut metadata =
                        SheetMetadata::new(sheet.name.unwrap_or_else(|| format!("Sheet{}", index + 1)));
                    metadata.view = self.xlsx_write.sheet_view.clone();
                    if let Some(rtl) = self.rtl {
                        metadata.view.right_to_left = rtl;
                    }
                    metadata.columns = self.xlsx_write.columns.clone();
                    writer.start_sheet(metadata)?;
                    let widths =
                        self.write_rows(sheet.rows, true, collection, |row| writer.write_row(row))?;
                    if let Some(metadata) = writer.sheet_metadata_mut() {
                        apply_widths(&mut metadata.columns, widths);
                    }
                }
                writer.finish()
            }
            SpreadsheetFormat::Ods => Err(unsupported_ods()),
        }
    }

    fn validate_autosize(&self) -> Result<()> {
        let cfg = self.auto_size;
        if !(cfg.max_width > 0.0
            && cfg.max_width <= 255.0
            && cfg.min_width >= 0.0
            && cfg.min_width <= cfg.max_width)
        {
            return Err(ExcelError::InvalidArgument(
                "invalid automatic column width bounds".into(),
            ));
        }
        Ok(())
    }

    fn write_rows<I>(
        &self,
        rows: I,
        xlsx: bool,
        placeholder: bool,
        mut write: impl FnMut(&Row) -> Result<()>,
    ) -> Result<BTreeMap<u32, f64>>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        let rows = rows
            .into_iter()
            .map(Into::into)
            .filter(|row| !matches!(row, RowInput::Skip))
            .take(self.row_limit.unwrap_or(usize::MAX));
        let mut widths = BTreeMap::new();
        let mut first = true;
        let mut output = |mut row: Row, header: bool| {
            self.style_export(&mut row, header);
            if xlsx && self.auto_size.enabled {
                self.measure_widths(&row, &mut widths);
            }
            if xlsx {
                wrap_multiline(&mut row);
            }
            write(&row)
        };
        if self.transpose {
            let mut columns: Vec<Vec<Cell>> = Vec::new();
            let mut count = 0;
            for input in rows {
                let (_, row) = self.export_input(input, xlsx);
                let mut cells = row.cells.into_iter();
                for column in &mut columns {
                    column.push(cells.next().unwrap_or_default());
                }
                for cell in cells {
                    let mut column = vec![Cell::default(); count];
                    column.push(cell);
                    columns.push(column);
                }
                count += 1;
            }
            if count > 0 {
                first = false;
                if self.headers {
                    output(
                        Row::from_values((0..count).map(|n| CellValue::Int(n as i64))),
                        true,
                    )?;
                }
                for column in columns {
                    output(Row::new(column), false)?;
                }
            }
        } else {
            for input in rows {
                let (keys, row) = self.export_input(input, xlsx);
                if first && self.headers {
                    let headers = keys.map_or_else(
                        || (0..row.cells.len()).map(|n| CellValue::Int(n as i64)).collect(),
                        |keys| keys.into_iter().map(CellValue::String).collect::<Vec<_>>(),
                    );
                    output(Row::from_values(headers), true)?;
                }
                first = false;
                output(row, false)?;
            }
        }
        if first && placeholder {
            output(Row::from_values([CellValue::String(" ".into())]), false)?;
        }
        Ok(widths)
    }

    fn export_input(&self, input: RowInput, xlsx: bool) -> (Option<Vec<String>>, Row) {
        match input {
            RowInput::Named(fields) => {
                let (keys, cells) = fields
                    .into_iter()
                    .filter(|(key, _)| {
                        !self
                            .hidden_prefix
                            .as_ref()
                            .is_some_and(|prefix| key.starts_with(prefix))
                    })
                    .map(|(key, mut cell)| {
                        self.convert(&mut cell, self.formats.get(&key).copied(), xlsx);
                        (key, cell)
                    })
                    .unzip();
                (Some(keys), Row::new(cells))
            }
            RowInput::Positional(mut row) => {
                for (index, cell) in row.cells.iter_mut().enumerate() {
                    let format = (!self.formats.is_empty())
                        .then(|| self.formats.get(&index.to_string()).copied())
                        .flatten();
                    self.convert(cell, format, xlsx);
                }
                (None, row)
            }
            RowInput::Skip => (None, Row::default()),
        }
    }

    fn convert(&self, cell: &mut Cell, format: Option<ColumnFormat>, xlsx: bool) {
        match &mut cell.value {
            value @ (CellValue::Int(_) | CellValue::Float(_) | CellValue::Bool(_))
                if format == Some(ColumnFormat::String) || (format.is_none() && self.string_values) =>
            {
                *value = CellValue::String(value.to_string());
            }
            value if matches!(value, CellValue::String(_)) => {
                let CellValue::String(text) = value else {
                    return;
                };
                if format == Some(ColumnFormat::Number) {
                    if let Ok(value_number) = text.trim().parse::<i64>() {
                        *value = CellValue::Int(value_number);
                        return;
                    }
                    if let Ok(value_number) = text.trim().parse::<f64>()
                        && value_number.is_finite()
                    {
                        *value = CellValue::Float(value_number);
                        return;
                    }
                }
                if xlsx && !self.escape_formulas && text.starts_with('=') {
                    *value = CellValue::Formula {
                        formula: std::mem::take(text),
                        computed: None,
                    };
                }
            }
            _ => {}
        }
    }

    fn style_export(&self, row: &mut Row, header: bool) {
        let (base, columns) = if header {
            (&self.header_style, &self.header_column_styles)
        } else {
            (&self.row_style, &self.column_styles)
        };
        let row_style = row
            .style
            .as_ref()
            .map_or_else(|| base.clone(), |style| base.clone().overlay(style));
        for (index, cell) in row.cells.iter_mut().enumerate() {
            if let Some(style) = cell.style.as_ref().or_else(|| columns.get(&index)) {
                cell.style = Some(row_style.clone().overlay(style));
            }
        }
        row.style = (row_style != Style::default()).then_some(row_style);
    }

    fn measure_widths(&self, row: &Row, widths: &mut BTreeMap<u32, f64>) {
        for (index, cell) in row.cells.iter().enumerate() {
            let style = cell.style.as_ref().or(row.style.as_ref());
            if style.and_then(|s| s.wrap_text).unwrap_or(false) {
                continue;
            }
            let value = cell.value.to_string();
            let length = value
                .lines()
                .map(|line| line.chars().count())
                .max()
                .unwrap_or_default();
            if length == 0 {
                continue;
            }
            let bold = style.and_then(|s| s.font_bold).unwrap_or(false);
            let font = f64::from(style.and_then(|s| s.font_size).unwrap_or(12));
            let scale = font / 12.0 * if bold { 1.08 } else { 1.0 };
            let width = ((length as f64 * scale + 2.0)
                .clamp(self.auto_size.min_width, self.auto_size.max_width)
                * 100.0)
                .round()
                / 100.0;
            widths
                .entry(index as u32 + 1)
                .and_modify(|previous| *previous = previous.max(width))
                .or_insert(width);
        }
    }
}

fn wrap_multiline(row: &mut Row) {
    for cell in &mut row.cells {
        if matches!(&cell.value, CellValue::String(text) if text.contains('\n')) {
            let style = cell
                .style
                .get_or_insert_with(|| row.style.clone().unwrap_or_default());
            if style.wrap_text.is_none() {
                style.wrap_text = Some(true);
            }
        }
    }
}

fn apply_widths(columns: &mut Vec<ColumnSpec>, widths: BTreeMap<u32, f64>) {
    if widths.is_empty() {
        return;
    }
    // Explicit widths win. Split existing ranges when another property must be preserved.
    let mut specs = BTreeMap::new();
    for spec in columns.drain(..) {
        for col in spec.min..=spec.max {
            let mut copy = spec.clone();
            copy.min = col;
            copy.max = col;
            specs.insert(col, copy);
        }
    }
    for (col, width) in widths {
        let spec = specs
            .entry(col)
            .or_insert_with(|| ColumnSpec::new(col, col, None));
        if spec.width.is_none() {
            spec.width = Some(width);
        }
    }
    *columns = specs.into_values().collect();
}

fn write_path(path: &Path, write: impl FnOnce(&mut File) -> Result<&mut File>) -> Result<()> {
    let directory = path
        .parent()
        .filter(|dir| !dir.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let mut temporary = tempfile::NamedTempFile::new_in(directory)?;
    write(temporary.as_file_mut())?;
    temporary.persist(path).map_err(|error| error.error)?;
    Ok(())
}
