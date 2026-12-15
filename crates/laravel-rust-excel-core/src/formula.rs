use std::borrow::Cow;

/// Detects spreadsheet formula triggers, including after leading ASCII whitespace or BOMs.
///
/// For example, `"  =1+1"` triggers protection.
pub fn is_formula_trigger(s: &str) -> bool {
    for ch in s.chars() {
        match ch {
            '=' | '+' | '-' | '@' | '\t' | '\r' => return true,
            ' ' | '\n' | '\x0C' | '\u{FEFF}' => {}
            _ => return false,
        }
    }
    false
}

/// Prefixes potentially executable CSV text with an apostrophe.
///
/// For example, `"=1+1"` becomes `"'=1+1"`.
pub fn escape_csv_formula(s: &str) -> Cow<'_, str> {
    if is_formula_trigger(s) {
        Cow::Owned(format!("'{s}"))
    } else {
        Cow::Borrowed(s)
    }
}
