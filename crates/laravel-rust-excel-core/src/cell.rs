use std::fmt;

use crate::style::Style;

/// Timezone-independent calendar date and time stored in a spreadsheet cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct ExcelDateTime {
    year: i32,
    month: u8,
    day: u8,
    hour: u8,
    minute: u8,
    second: u8,
}

impl ExcelDateTime {
    /// Creates a validated calendar date and time.
    ///
    /// Returns `None` if any component is out of range for the Gregorian calendar.
    pub fn from_ymd_hms(year: i32, month: u8, day: u8, hour: u8, minute: u8, second: u8) -> Option<Self> {
        if !(1..=12).contains(&month) || hour >= 24 || minute >= 60 || second >= 60 {
            return None;
        }
        let max_day = days_in_month(year, month);
        if day == 0 || day > max_day {
            return None;
        }
        Some(Self {
            year,
            month,
            day,
            hour,
            minute,
            second,
        })
    }

    /// Creates a validated calendar date at midnight (`00:00:00`).
    pub fn from_ymd(year: i32, month: u8, day: u8) -> Option<Self> {
        Self::from_ymd_hms(year, month, day, 0, 0, 0)
    }

    /// Year (proleptic Gregorian).
    pub fn year(self) -> i32 {
        self.year
    }

    /// Month (`1..=12`).
    pub fn month(self) -> u8 {
        self.month
    }

    /// Day of month (`1..=31`).
    pub fn day(self) -> u8 {
        self.day
    }

    /// Hour of day (`0..=23`).
    pub fn hour(self) -> u8 {
        self.hour
    }

    /// Minute of hour (`0..=59`).
    pub fn minute(self) -> u8 {
        self.minute
    }

    /// Second of minute (`0..=59`).
    pub fn second(self) -> u8 {
        self.second
    }

    /// Returns `(is_pm, hour_12)` in `1..=12`.
    pub fn hour12(self) -> (bool, u8) {
        let pm = self.hour >= 12;
        let h = match self.hour % 12 {
            0 => 12,
            n => n,
        };
        (pm, h)
    }

    /// Formats as ISO-8601 `YYYY-MM-DDTHH:MM:SS`.
    pub fn to_iso8601(self) -> String {
        format!(
            "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
            self.year, self.month, self.day, self.hour, self.minute, self.second
        )
    }

    /// Returns days since Unix epoch (`1970-01-01`).
    pub(crate) fn days_since_unix_epoch(self) -> i64 {
        days_from_civil(self.year, self.month, self.day)
    }

    /// Constructs from days since Unix epoch (`1970-01-01`) and time of day.
    pub(crate) fn from_unix_days_hms(days: i64, hour: u8, minute: u8, second: u8) -> Option<Self> {
        let (year, month, day) = civil_from_days(days)?;
        Self::from_ymd_hms(year, month, day, hour, minute, second)
    }

    /// Returns weekday index (`0 = Sun, 1 = Mon, ..., 6 = Sat`).
    pub(crate) fn weekday_sun0(self) -> usize {
        (self.days_since_unix_epoch() + 4).rem_euclid(7) as usize
    }
}

impl fmt::Display for ExcelDateTime {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            out,
            "{:04}-{:02}-{:02} {:02}:{:02}:{:02}",
            self.year, self.month, self.day, self.hour, self.minute, self.second
        )
    }
}

fn is_leap_year(year: i32) -> bool {
    (year % 4 == 0 && year % 100 != 0) || year % 400 == 0
}

fn days_in_month(year: i32, month: u8) -> u8 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if is_leap_year(year) => 29,
        2 => 28,
        _ => 0,
    }
}

/// Howard Hinnant's civil-to-days algorithm (days since 1970-01-01).
fn days_from_civil(year: i32, month: u8, day: u8) -> i64 {
    let y = i64::from(year) - i64::from(month <= 2);
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let m = i64::from(month);
    let doy = (153 * (m + if m > 2 { -3 } else { 9 }) + 2) / 5 + i64::from(day) - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

/// Howard Hinnant's days-to-civil algorithm (inverse of `days_from_civil`).
fn civil_from_days(z: i64) -> Option<(i32, u8, u8)> {
    let z = z.checked_add(719_468)?;
    let era = z.div_euclid(146_097);
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = mp + if mp < 10 { 3 } else { -9 };
    let year = i32::try_from(y + i64::from(m <= 2)).ok()?;
    Some((year, m as u8, d as u8))
}

/// Typed value of an OpenSpout cell.
#[derive(Debug, Default, Clone, PartialEq)]
#[non_exhaustive]
pub enum CellValue {
    /// No value.
    #[default]
    Empty,
    /// Literal text.
    String(String),
    /// Integral number.
    Int(i64),
    /// Fractional number.
    Float(f64),
    /// Boolean.
    Bool(bool),
    /// Timezone-independent date and time.
    DateTime(ExcelDateTime),
    /// Elapsed time.
    DateInterval(ExcelDuration),
    /// Formula and optional cached result.
    Formula {
        /// Formula text including its leading equals sign.
        formula: String,
        /// Result stored in the spreadsheet.
        computed: Option<Box<CellValue>>,
    },
    /// An Excel error such as `#DIV/0!`.
    Error(String),
}

impl fmt::Display for CellValue {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Empty => Ok(()),
            Self::String(s) | Self::Error(s) => out.write_str(s),
            Self::Int(n) => n.fmt(out),
            Self::Float(n) => n.fmt(out),
            Self::Bool(b) => out.write_str(if *b { "1" } else { "" }),
            Self::DateTime(d) => d.fmt(out),
            Self::DateInterval(d) => d.fmt(out),
            Self::Formula { formula, .. } => out.write_str(formula),
        }
    }
}

/// Excel elapsed time, represented as signed whole seconds.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub struct ExcelDuration {
    seconds: i64,
}

impl ExcelDuration {
    /// Creates an elapsed time from total seconds, for example `3600` for one hour.
    pub fn from_seconds(seconds: i64) -> Self {
        Self { seconds }
    }

    /// Returns the total signed seconds.
    pub fn total_seconds(self) -> i64 {
        self.seconds
    }

    /// Formats the interval as OpenSpout's ISO-8601 duration.
    pub fn to_iso8601(self) -> String {
        self.to_string()
    }
}

impl fmt::Display for ExcelDuration {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        let n = self.seconds.unsigned_abs();
        let sign = if self.seconds < 0 { "-" } else { "" };
        write!(out, "{sign}P0Y0M0DT{}H{}M{}S", n / 3600, n % 3600 / 60, n % 60)
    }
}

/// An OpenSpout cell with an optional cell-specific style.
#[derive(Debug, Default, Clone, PartialEq)]
pub struct Cell {
    /// Typed value.
    pub value: CellValue,
    /// Style overriding the row style.
    pub style: Option<Style>,
}

impl Cell {
    /// Creates a cell like OpenSpout's `Cell::fromValue`.
    pub fn new(value: CellValue) -> Self {
        Self { value, style: None }
    }

    /// Creates text or optionally detects a leading equals sign, like `Cell::fromValue`.
    pub fn from_string(s: impl Into<String>, detect_formulas: bool) -> Self {
        let s = s.into();
        if detect_formulas && s.starts_with('=') {
            Self::formula(s)
        } else if s.is_empty() {
            Self::default()
        } else {
            Self::new(CellValue::String(s))
        }
    }

    /// Creates an intentional OpenSpout formula cell without a cached value.
    pub fn formula(s: impl Into<String>) -> Self {
        let mut formula = s.into();
        if !formula.starts_with('=') {
            formula.insert(0, '=');
        }
        Self::new(CellValue::Formula {
            formula,
            computed: None,
        })
    }

    /// Sets a style, like OpenSpout's `Cell::setStyle`.
    pub fn with_style(mut self, style: Style) -> Self {
        self.style = Some(style);
        self
    }
}

impl From<CellValue> for Cell {
    fn from(value: CellValue) -> Self {
        Self::new(value)
    }
}

/// An OpenSpout row and its optional formatting.
#[derive(Debug, Default, Clone, PartialEq)]
pub struct Row {
    /// Ordered cells.
    pub cells: Vec<Cell>,
    /// Style applied to cells without their own style.
    pub style: Option<Style>,
    /// Optional height in points.
    pub height: Option<f64>,
}

impl Row {
    /// Creates a row like OpenSpout's `Row::fromValues`.
    pub fn new(cells: Vec<Cell>) -> Self {
        Self {
            cells,
            ..Self::default()
        }
    }

    /// Creates a row from unstyled values.
    pub fn from_values(values: impl IntoIterator<Item = CellValue>) -> Self {
        Self::new(values.into_iter().map(Cell::new).collect())
    }

    /// Returns whether all cells have empty values.
    pub fn is_empty(&self) -> bool {
        self.cells
            .iter()
            .all(|cell| matches!(cell.value, CellValue::Empty))
    }
}
