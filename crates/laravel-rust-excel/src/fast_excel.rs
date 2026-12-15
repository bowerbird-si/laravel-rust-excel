use std::{
    fs::File,
    path::{Path, PathBuf},
};

use laravel::http::{Download, UploadedFile};
use laravel_rust_excel_core::{
    FastExcelEngine,
    format::detect_format_from_path,
    fs_guard::{open_regular_file, sanitize_download_filename},
};

use crate::{
    ColumnFormat, ConfigError, ExcelConfig, ExcelError, ExportSheet, ImportedSheets, LazyRows, NamedRow,
    ReaderLimits, Result, RowInput, SheetSelector, SpreadsheetFormat, download::DownloadFile, style::Style,
    xlsx::XlsxWriteOptions,
};

const XLSX_MIME: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const ODS_MIME: &str = "application/vnd.oasis.opendocument.spreadsheet";

/// Laravel's FastExcel importer and exporter, corresponding to PHP's `FastExcel` class.
///
/// Supply the source rows when calling `export` or `download`. Call `import_lazy` to
/// read rows as an iterator.
#[derive(Clone, Default)]
pub struct FastExcel {
    engine: FastExcelEngine,
    limits: ReaderLimits,
}

impl FastExcel {
    /// Creates a FastExcel builder with formula neutralization enabled.
    pub fn new() -> Self {
        Self::default()
    }

    /// Creates a FastExcel builder using validated application defaults.
    pub fn from_config(config: &ExcelConfig) -> std::result::Result<Self, ConfigError> {
        let (delimiter, enclosure) = config.validated_csv()?;
        Ok(Self::new()
            .configure_csv(delimiter, enclosure, &config.csv_encoding, config.csv_bom)
            .escape_formulas(config.escape_formulas)
            .limits(config.reader_limits()))
    }

    /// Selects the sheet, like FastExcel `sheet`.
    pub fn sheet(mut self, selector: impl Into<SheetSelector>) -> Self {
        self.engine = self.engine.sheet(selector);
        self
    }

    /// Disables headers, like FastExcel `withoutHeaders`.
    pub fn without_headers(mut self) -> Self {
        self.engine = self.engine.without_headers();
        self
    }

    /// Returns sheet names with `import_sheets`, like FastExcel `withSheetsNames`.
    pub fn with_sheets_names(mut self) -> Self {
        self.engine = self.engine.with_sheets_names();
        self
    }

    /// Uses FastExcel's `withSheetContext` convention.
    ///
    /// Rust sheet callbacks already receive the worksheet name as their first argument.
    pub fn with_sheet_context(mut self) -> Self {
        self.engine = self.engine.with_sheet_context();
        self
    }

    /// Sets the first one-based import position, like FastExcel `startRow`.
    pub fn start_row(mut self, row: usize) -> Self {
        self.engine = self.engine.start_row(row);
        self
    }

    /// Selects a custom one-based header row, like FastExcel `headerRow`.
    pub fn header_row(mut self, row: Option<usize>) -> Self {
        self.engine = self.engine.header_row(row);
        self
    }

    /// Limits data rows per sheet, like FastExcel `limitRows`.
    pub fn limit_rows(mut self, limit: Option<usize>) -> Self {
        self.engine = self.engine.limit_rows(limit);
        self
    }

    /// Takes columns up to an inclusive letter or index, like FastExcel `limitColumns`.
    pub fn limit_columns(mut self, column: Option<&str>) -> Result<Self> {
        self.engine = self.engine.limit_columns(column)?;
        Ok(self)
    }

    /// Selects and orders specific columns, like FastExcel `onlyColumns`.
    pub fn only_columns(mut self, columns: Option<&[&str]>) -> Result<Self> {
        self.engine = self.engine.only_columns(columns)?;
        Ok(self)
    }

    /// Transposes eager imports and exports, like FastExcel `transpose`.
    pub fn transpose(mut self) -> Self {
        self.engine = self.engine.transpose();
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
        self.engine = self.engine.configure_csv(delimiter, enclosure, encoding, bom);
        self
    }

    /// Hides matching named export columns, like FastExcel `hideColumnsPrefixedWith`.
    ///
    /// Pass `"_"` for the PHP default prefix.
    pub fn hide_columns_prefixed_with(mut self, prefix: impl Into<String>) -> Self {
        self.engine = self.engine.hide_columns_prefixed_with(prefix);
        self
    }

    /// Converts scalar export values to strings, like FastExcel `stringValues`.
    pub fn string_values(mut self, enabled: bool) -> Self {
        self.engine = self.engine.string_values(enabled);
        self
    }

    /// Configures named export column conversions, like FastExcel `setColumnFormat`.
    pub fn set_column_format(
        mut self,
        values: impl IntoIterator<Item = (impl Into<String>, ColumnFormat)>,
    ) -> Self {
        self.engine = self.engine.set_column_format(values);
        self
    }

    /// Controls automatic formula handling, like FastExcel `escapeFormulas`.
    ///
    /// Disable only for trusted text. Explicit XLSX formula cells remain formulas.
    pub fn escape_formulas(mut self, enabled: bool) -> Self {
        self.engine = self.engine.escape_formulas(enabled);
        self
    }

    /// Sets the default header style, like FastExcel `headerStyle`.
    pub fn header_style(mut self, style: Style) -> Self {
        self.engine = self.engine.header_style(style);
        self
    }

    /// Sets the default data row style, like FastExcel `rowsStyle`.
    pub fn rows_style(mut self, style: Style) -> Self {
        self.engine = self.engine.rows_style(style);
        self
    }

    /// Sets header styles by zero-based column, like FastExcel `setHeaderColumnStyles`.
    pub fn set_header_column_styles(mut self, values: impl IntoIterator<Item = (usize, Style)>) -> Self {
        self.engine = self.engine.set_header_column_styles(values);
        self
    }

    /// Sets data styles by zero-based column, like FastExcel `setColumnStyles`.
    pub fn set_column_styles(mut self, values: impl IntoIterator<Item = (usize, Style)>) -> Self {
        self.engine = self.engine.set_column_styles(values);
        self
    }

    /// Estimates column widths, like FastExcel `autoSizeColumns`.
    pub fn auto_size_columns(mut self, enabled: bool, max_width: f64, min_width: f64) -> Self {
        self.engine = self.engine.auto_size_columns(enabled, max_width, min_width);
        self
    }

    /// Sets sheet direction, like FastExcel `rightToLeft`.
    pub fn right_to_left(mut self, enabled: bool) -> Self {
        self.engine = self.engine.right_to_left(enabled);
        self
    }

    /// Configures OpenSpout options, like FastExcel `configureOptionsUsing`.
    pub fn configure_xlsx_write_options(mut self, configure: impl FnOnce(&mut XlsxWriteOptions)) -> Self {
        self.engine = self.engine.configure_xlsx_write_options(configure);
        self
    }

    /// Caps OpenSpout reader resources and the generated download's size in bytes.
    pub fn limits(mut self, limits: ReaderLimits) -> Self {
        self.engine = self.engine.limits(limits);
        self.limits = limits;
        self
    }

    /// Imports rows from a filesystem path, like FastExcel `import`.
    pub fn import(&self, path: impl AsRef<Path>) -> Result<Vec<NamedRow>> {
        self.engine.import_path(path)
    }

    /// Maps FastExcel `import` rows with a callback, skipping `None` results.
    pub fn import_with<T>(
        &self,
        path: impl AsRef<Path>,
        callback: impl FnMut(NamedRow) -> Option<T>,
    ) -> Result<Vec<T>> {
        let path = path.as_ref();
        self.engine.import_reader_with(
            open_regular_file(path, true)?,
            path.extension().and_then(|extension| extension.to_str()),
            None,
            callback,
        )
    }

    /// Imports a Laravel upload, like FastExcel `import($uploadedFile)`.
    pub fn import_uploaded(&self, file: &UploadedFile) -> Result<Vec<NamedRow>> {
        let (reader, extension, mime) = upload_source(file)?;
        self.engine.import_reader(reader, extension, mime)
    }

    /// Maps uploaded FastExcel `import` rows with a callback, skipping `None` results.
    pub fn import_uploaded_with<T>(
        &self,
        file: &UploadedFile,
        callback: impl FnMut(NamedRow) -> Option<T>,
    ) -> Result<Vec<T>> {
        let (reader, extension, mime) = upload_source(file)?;
        self.engine.import_reader_with(reader, extension, mime, callback)
    }

    /// Streams rows from a filesystem path, like FastExcel `importLazy`.
    pub fn import_lazy(&self, path: impl AsRef<Path>) -> Result<LazyRows<'static>> {
        self.engine.import_lazy_path(path)
    }

    /// Streams rows from a Laravel upload, like FastExcel `importLazy($uploadedFile)`.
    pub fn import_lazy_uploaded(&self, file: &UploadedFile) -> Result<LazyRows<'static>> {
        let (reader, extension, mime) = upload_source(file)?;
        self.engine.import_lazy_reader(reader, extension, mime)
    }

    /// Imports every worksheet from a filesystem path, like FastExcel `importSheets`.
    pub fn import_sheets(&self, path: impl AsRef<Path>) -> Result<ImportedSheets> {
        self.engine.import_sheets_path(path)
    }

    /// Imports every worksheet from a Laravel upload, like FastExcel `importSheets($uploadedFile)`.
    pub fn import_sheets_uploaded(&self, file: &UploadedFile) -> Result<ImportedSheets> {
        let (reader, extension, mime) = upload_source(file)?;
        self.engine.import_sheets_reader(reader, extension, mime)
    }

    /// Maps FastExcel `importSheets` rows with a callback, skipping `None` results.
    pub fn import_sheets_with<T>(
        &self,
        path: impl AsRef<Path>,
        callback: impl FnMut(&str, NamedRow) -> Option<T>,
    ) -> Result<ImportedSheets<T>> {
        self.engine.import_sheets_path_with(path, callback)
    }

    /// Maps uploaded FastExcel `importSheets` rows with a callback, skipping `None` results.
    pub fn import_sheets_uploaded_with<T>(
        &self,
        file: &UploadedFile,
        callback: impl FnMut(&str, NamedRow) -> Option<T>,
    ) -> Result<ImportedSheets<T>> {
        let (reader, extension, mime) = upload_source(file)?;
        self.engine
            .import_sheets_reader_with(reader, extension, mime, callback)
    }

    /// Writes rows to an XLSX or CSV path, like FastExcel `export`.
    pub fn export<I>(&self, path: impl AsRef<Path>, rows: I) -> Result<PathBuf>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        let path = path.as_ref();
        self.engine.export_path(path, rows)?;
        Ok(canonical_path(path))
    }

    /// Maps source rows for FastExcel `export`. A callback may return `None` to skip a row.
    pub fn export_with<I, R>(
        &self,
        path: impl AsRef<Path>,
        rows: I,
        callback: impl FnMut(I::Item) -> R,
    ) -> Result<PathBuf>
    where
        I: IntoIterator,
        R: Into<RowInput>,
    {
        self.export(path, rows.into_iter().map(callback))
    }

    /// Exports a FastExcel `SheetCollection` and returns the output path.
    pub fn export_sheets<I>(
        &self,
        path: impl AsRef<Path>,
        sheets: impl IntoIterator<Item = ExportSheet<I>>,
    ) -> Result<PathBuf>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        let path = path.as_ref();
        self.engine.export_sheets_path(path, sheets)?;
        Ok(canonical_path(path))
    }

    /// Creates a streamed attachment, like FastExcel `download`.
    ///
    /// The attachment is written to a temporary file before it is sent. Its size is
    /// capped by [`ReaderLimits::max_archive_bytes`].
    pub fn download<I>(&self, filename: impl AsRef<str>, rows: I) -> Result<Download>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        self.download_using(filename.as_ref(), |engine, file, format| {
            engine.export_writer(file, format, rows).map(|_| ())
        })
    }

    /// Maps source rows for FastExcel `download`. A callback may return `None` to skip a row.
    pub fn download_with<I, R>(
        &self,
        filename: impl AsRef<str>,
        rows: I,
        callback: impl FnMut(I::Item) -> R,
    ) -> Result<Download>
    where
        I: IntoIterator,
        R: Into<RowInput>,
    {
        self.download(filename, rows.into_iter().map(callback))
    }

    /// Creates a streamed FastExcel `download` for a `SheetCollection`.
    pub fn download_sheets<I>(
        &self,
        filename: impl AsRef<str>,
        sheets: impl IntoIterator<Item = ExportSheet<I>>,
    ) -> Result<Download>
    where
        I: IntoIterator,
        I::Item: Into<RowInput>,
    {
        self.download_using(filename.as_ref(), |engine, file, format| {
            engine.export_sheets_writer(file, format, sheets).map(|_| ())
        })
    }

    fn download_using(
        &self,
        filename: &str,
        write: impl FnOnce(&FastExcelEngine, &mut DownloadFile, SpreadsheetFormat) -> Result<()>,
    ) -> Result<Download> {
        let filename = sanitize_download_filename(filename);
        let format = detect_format_from_path(Path::new(&filename))?;
        let mime = match format {
            SpreadsheetFormat::Xlsx => XLSX_MIME,
            SpreadsheetFormat::Csv => "text/csv; charset=utf-8",
            _ => {
                return Err(ExcelError::UnsupportedFeature(
                    "spreadsheet download format".into(),
                ));
            }
        };
        let mut file = DownloadFile::new(self.limits.max_archive_bytes())?;
        let engine = self.engine.clone().configure_xlsx_write_options(|options| {
            let limit = self.limits.max_total_uncompressed_bytes();
            options.max_staging_bytes = Some(options.max_staging_bytes.map_or(limit, |cap| cap.min(limit)));
        });
        let result = write(&engine, &mut file, format);
        file.into_download(result, filename, mime)
    }
}

/// Creates a FastExcel builder, like PHP's global `fastexcel()` helper.
///
/// ```
/// use laravel_rust_excel::fastexcel;
///
/// let excel = fastexcel().without_headers();
/// ```
pub fn fastexcel() -> FastExcel {
    FastExcel::new()
}

fn upload_source(file: &UploadedFile) -> Result<(File, Option<&str>, Option<&str>)> {
    let reader = open_regular_file(file.path(), true)?;
    let mime = file
        .content_type()
        .filter(|kind| matches!(*kind, XLSX_MIME | ODS_MIME))
        .or_else(|| file.client_content_type());
    Ok((reader, file.client_extension(), mime))
}

fn canonical_path(path: &Path) -> PathBuf {
    path.canonicalize().unwrap_or_else(|_| path.to_path_buf())
}
