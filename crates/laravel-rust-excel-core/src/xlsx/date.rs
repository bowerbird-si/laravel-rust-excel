use crate::{ExcelDateTime, ExcelDuration, ExcelError, Result};

const SECONDS_PER_DAY_I64: i64 = 86_400;
const SECONDS_PER_DAY: f64 = 86_400.0;

fn base(date_1904: bool, writer: bool) -> Result<ExcelDateTime> {
    let (year, month, day) = if date_1904 {
        (1904, 1, 1)
    } else {
        (1899, 12, if writer { 31 } else { 30 })
    };
    ExcelDateTime::from_ymd(year, month, day).ok_or_else(invalid_date)
}

fn invalid_date() -> ExcelError {
    ExcelError::InvalidFormat("invalid Excel date".into())
}

/// Reads a date serial using the OpenSpout 1900 or 1904 epoch.
pub fn serial_to_datetime(serial: f64, date_1904: bool) -> Result<ExcelDateTime> {
    if !serial.is_finite() || serial < -1_000_000.0 || serial > 3_000_000.0 {
        return Err(invalid_date());
    }
    let whole_days = serial.trunc() as i64;
    let frac_secs = (serial.fract() * SECONDS_PER_DAY).round() as i64;
    let base_days = base(date_1904, false)?.days_since_unix_epoch();
    let total_secs = base_days
        .checked_add(whole_days)
        .and_then(|d| d.checked_mul(SECONDS_PER_DAY_I64))
        .and_then(|s| s.checked_add(frac_secs))
        .ok_or_else(invalid_date)?;
    let days = total_secs.div_euclid(SECONDS_PER_DAY_I64);
    let secs_of_day = total_secs.rem_euclid(SECONDS_PER_DAY_I64) as u32;
    let hour = (secs_of_day / 3600) as u8;
    let minute = ((secs_of_day % 3600) / 60) as u8;
    let second = (secs_of_day % 60) as u8;
    ExcelDateTime::from_unix_days_hms(days, hour, minute, second).ok_or_else(invalid_date)
}

/// Writes an Excel date serial, including the reserved 1900 leap-day slot.
pub fn datetime_to_serial(value: ExcelDateTime, date_1904: bool) -> Result<f64> {
    let late = (value.year(), value.month(), value.day()) >= (1900, 3, 1);
    let base_days = base(date_1904, !late)?.days_since_unix_epoch();
    let day_diff = value
        .days_since_unix_epoch()
        .checked_sub(base_days)
        .ok_or_else(invalid_date)?;
    let secs = i64::from(value.hour()) * 3600 + i64::from(value.minute()) * 60 + i64::from(value.second());
    Ok(day_diff as f64 + secs as f64 / SECONDS_PER_DAY)
}

/// Reads an OpenSpout elapsed-time value from fractional days.
pub fn serial_to_duration(serial: f64) -> Result<ExcelDuration> {
    let seconds = (serial * SECONDS_PER_DAY).round();
    if !seconds.is_finite() || !(i64::MIN as f64..-(i64::MIN as f64)).contains(&seconds) {
        return Err(invalid_date());
    }
    Ok(ExcelDuration::from_seconds(seconds as i64))
}

/// Writes an OpenSpout elapsed-time value in fractional days.
pub fn duration_to_serial(value: ExcelDuration) -> f64 {
    value.total_seconds() as f64 / SECONDS_PER_DAY
}

/// Parses the ISO-8601 value of an OOXML `t="d"` cell.
pub fn parse_iso_date(value: &str) -> Result<ExcelDateTime> {
    let trimmed = value.trim();
    let (date_part, time_part) = match trimmed.split_once('T').or_else(|| trimmed.split_once(' ')) {
        Some((d, t)) => (d, Some(t)),
        None => (trimmed, None),
    };
    let mut d_parts = date_part.split('-');
    let year: i32 = d_parts
        .next()
        .and_then(|s| s.parse().ok())
        .ok_or_else(invalid_date)?;
    let month: u8 = d_parts
        .next()
        .and_then(|s| s.parse().ok())
        .ok_or_else(invalid_date)?;
    let day: u8 = d_parts
        .next()
        .and_then(|s| s.parse().ok())
        .ok_or_else(invalid_date)?;
    if d_parts.next().is_some() {
        return Err(invalid_date());
    }
    let (hour, minute, second) = match time_part {
        None => (0, 0, 0),
        Some(raw_time) => {
            let core = raw_time
                .strip_suffix('Z')
                .or_else(|| raw_time.strip_suffix('z'))
                .unwrap_or_else(|| raw_time.find(['+', '-']).map_or(raw_time, |idx| &raw_time[..idx]));
            let core = core.split('.').next().unwrap_or(core);
            let mut t_parts = core.split(':');
            let h: u8 = t_parts
                .next()
                .and_then(|s| s.parse().ok())
                .ok_or_else(invalid_date)?;
            let m: u8 = t_parts
                .next()
                .and_then(|s| s.parse().ok())
                .ok_or_else(invalid_date)?;
            let s: u8 = match t_parts.next() {
                Some(sec) => sec.parse().map_err(|_| invalid_date())?,
                None => 0,
            };
            if t_parts.next().is_some() {
                return Err(invalid_date());
            }
            (h, m, s)
        }
    };
    ExcelDateTime::from_ymd_hms(year, month, day, hour, minute, second).ok_or_else(invalid_date)
}

pub(super) fn builtin_format(id: u32) -> Option<&'static str> {
    Some(match id {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 | 27 | 30 | 36 | 50 | 57 => "m/d/yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        28 | 29 | 31 | 34 | 35 | 51 | 52 | 53 | 54 | 58 => "yyyy/m/d",
        32 | 55 => "h:mm",
        33 | 56 => "h:mm:ss",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum FormatToken {
    Field(u8, u16),
    Elapsed(u8, u16),
    AmPm(bool),
    Literal { start: u16, len: u16 },
}

fn tokens(code: &str) -> impl Iterator<Item = FormatToken> + '_ {
    let mut format = code;
    std::iter::from_fn(move || {
        loop {
            let first = format.chars().next()?;
            let rest = &format[first.len_utf8()..];
            let start = (code.len() - format.len()) as u16;
            let prefix = |marker: &str| {
                format
                    .get(..marker.len())
                    .is_some_and(|s| s.eq_ignore_ascii_case(marker))
            };
            if prefix("am/pm") || prefix("a/p") {
                let long = prefix("am/pm");
                format = &format[if long { 5 } else { 3 }..];
                return Some(FormatToken::AmPm(long));
            }
            format = rest;
            match first.to_ascii_lowercase() {
                ';' => {
                    format = "";
                    return None;
                }
                '"' => {
                    let end = rest.find('"').unwrap_or(rest.len());
                    format = rest.get(end + 1..).unwrap_or_default();
                    return Some(FormatToken::Literal {
                        start: start + 1,
                        len: end as u16,
                    });
                }
                '\\' | '_' | '*' => {
                    if let Some(ch) = rest.chars().next() {
                        format = &rest[ch.len_utf8()..];
                        if first == '\\' {
                            return Some(FormatToken::Literal {
                                start: start + 1,
                                len: ch.len_utf8() as u16,
                            });
                        }
                    }
                }
                '[' => {
                    let end = rest.find(']').unwrap_or(rest.len());
                    let value = &rest[..end];
                    format = rest.get(end + 1..).unwrap_or_default();
                    if let Some(&symbol) = value.as_bytes().first()
                        && matches!(symbol.to_ascii_lowercase(), b'h' | b'm' | b's')
                        && value.bytes().all(|b| b.eq_ignore_ascii_case(&symbol))
                    {
                        return Some(FormatToken::Elapsed(
                            symbol.to_ascii_lowercase(),
                            value.len() as u16,
                        ));
                    }
                }
                c @ ('y' | 'm' | 'd' | 'h' | 's') => {
                    let n = 1 + rest
                        .bytes()
                        .take_while(|b| b.to_ascii_lowercase() == c as u8)
                        .count();
                    format = &rest[n - 1..];
                    return Some(FormatToken::Field(c as u8, n as u16));
                }
                _ => {
                    return Some(FormatToken::Literal {
                        start,
                        len: first.len_utf8() as u16,
                    });
                }
            }
        }
    })
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum DateFormat {
    DateTime,
    Duration,
    Other,
}

pub(super) const MAX_FORMAT_CODE_BYTES: u64 = 1024;

pub(super) struct FormatCode {
    pub(super) code: std::borrow::Cow<'static, str>,
    pub(super) kind: DateFormat,
    pattern: Option<FormatPattern>,
}

struct FormatPattern {
    tokens: Vec<FormatToken>,
    twelve_hour: bool,
}

impl FormatCode {
    pub(super) fn new(code: impl Into<std::borrow::Cow<'static, str>>, render: bool) -> Self {
        let code = code.into();
        let mut kind = DateFormat::Other;
        let mut pattern = render.then(|| FormatPattern {
            tokens: Vec::new(),
            twelve_hour: false,
        });
        for token in tokens(&code) {
            match token {
                FormatToken::Elapsed(..) => kind = DateFormat::Duration,
                FormatToken::Field(..) | FormatToken::AmPm(_) if kind == DateFormat::Other => {
                    kind = DateFormat::DateTime;
                }
                _ => {}
            }
            if let Some(pattern) = &mut pattern {
                pattern.twelve_hour |= matches!(token, FormatToken::AmPm(_));
                pattern.tokens.push(token);
            }
        }
        Self { code, kind, pattern }
    }

    pub(super) fn render(&self, date: ExcelDateTime) -> String {
        self.pattern
            .as_ref()
            .map_or_else(|| date.to_string(), |pattern| render(date, &self.code, pattern))
    }
}

const WEEKDAYS_SHORT: [&str; 7] = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const WEEKDAYS_LONG: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];
const MONTHS_SHORT: [&str; 12] = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];
const MONTHS_LONG: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

fn render(date: ExcelDateTime, format: &str, pattern: &FormatPattern) -> String {
    use std::fmt::Write as _;
    let mut next = pattern.tokens.iter().copied();
    let mut previous = 0;
    let mut out = String::new();
    while let Some(token) = next.next() {
        let (letter, count) = match token {
            FormatToken::Literal { start, len } => {
                out.push_str(&format[usize::from(start)..usize::from(start) + usize::from(len)]);
                continue;
            }
            FormatToken::AmPm(long) => {
                let (pm, _) = date.hour12();
                out.push_str(match (pm, long) {
                    (true, true) => "PM",
                    (true, false) => "P",
                    (false, true) => "AM",
                    (false, false) => "A",
                });
                continue;
            }
            FormatToken::Field(letter, count) | FormatToken::Elapsed(letter, count) => (letter, count),
        };
        let number = match letter {
            b'y' if count <= 2 => date.year().rem_euclid(100),
            b'y' => date.year(),
            b'd' if count >= 3 => {
                let idx = date.weekday_sun0();
                out.push_str(if count == 3 {
                    WEEKDAYS_SHORT[idx]
                } else {
                    WEEKDAYS_LONG[idx]
                });
                previous = letter;
                continue;
            }
            b'd' => i32::from(date.day()),
            b'h' if pattern.twelve_hour => i32::from(date.hour12().1),
            b'h' => i32::from(date.hour()),
            b's' => i32::from(date.second()),
            b'm' if previous == b'h'
                || matches!(
                    next.clone().find(|t| !matches!(t, FormatToken::Literal { .. })),
                    Some(FormatToken::Field(b's', _))
                ) =>
            {
                i32::from(date.minute())
            }
            b'm' if count >= 3 => {
                let idx = usize::from(date.month().saturating_sub(1)).min(11);
                let month = if count == 3 {
                    MONTHS_SHORT[idx]
                } else {
                    MONTHS_LONG[idx]
                };
                if count == 5 {
                    out.extend(month.chars().take(1));
                } else {
                    out.push_str(month);
                }
                previous = letter;
                continue;
            }
            b'm' => i32::from(date.month()),
            _ => continue,
        };
        let width = if letter == b'y' && count > 2 {
            4
        } else if count > 1 {
            2
        } else {
            1
        };
        let _ = write!(out, "{number:0width$}");
        previous = letter;
    }
    out
}
