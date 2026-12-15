use crate::{ExportSheet, RowInput};

/// Ordered worksheets for export, like PHP's `SheetCollection`.
///
/// ```
/// use laravel_rust_excel::{CellValue, RowInput, SheetCollection};
///
/// let sheets = SheetCollection::from_named([("Orders", vec![RowInput::named([("Id", CellValue::Int(1))])])]);
/// assert_eq!(sheets.len(), 1);
/// ```
#[derive(Debug, Clone)]
pub struct SheetCollection<I = Vec<RowInput>>(Vec<ExportSheet<I>>);

impl<I> Default for SheetCollection<I> {
    fn default() -> Self {
        Self::new()
    }
}

impl<I> SheetCollection<I> {
    /// Creates an empty FastExcel `SheetCollection`.
    pub fn new() -> Self {
        Self(Vec::new())
    }

    /// Appends a named or positional worksheet to the FastExcel `SheetCollection`.
    pub fn push(&mut self, sheet: ExportSheet<I>) {
        self.0.push(sheet);
    }

    /// Appends a FastExcel `SheetCollection` entry with an explicit worksheet name.
    pub fn push_named(&mut self, name: impl Into<String>, rows: I) {
        self.push(ExportSheet::named(name, rows));
    }

    /// Builds a FastExcel `SheetCollection` from ordered name and row-source pairs.
    pub fn from_named(sheets: impl IntoIterator<Item = (impl Into<String>, I)>) -> Self {
        Self(
            sheets
                .into_iter()
                .map(|(name, rows)| ExportSheet::named(name, rows))
                .collect(),
        )
    }

    /// Returns every FastExcel `SheetCollection` entry in insertion order.
    pub fn into_sheets(self) -> Vec<ExportSheet<I>> {
        self.0
    }

    /// Counts the sheets, like PHP `SheetCollection::count()`.
    pub fn len(&self) -> usize {
        self.0.len()
    }

    /// Checks whether there are sheets, like PHP `SheetCollection::isEmpty()`.
    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }
}

impl<I> IntoIterator for SheetCollection<I> {
    type Item = ExportSheet<I>;
    type IntoIter = std::vec::IntoIter<Self::Item>;

    fn into_iter(self) -> Self::IntoIter {
        self.into_sheets().into_iter()
    }
}
