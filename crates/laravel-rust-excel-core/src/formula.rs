use std::borrow::Cow;

/// Detects spreadsheet formula triggers, including after leading ASCII whitespace.
///
/// For example, `"  =1+1"` triggers protection.
pub fn is_formula_trigger(s: &str) -> bool {
    for byte in s.bytes() {
        match byte {
            b'=' | b'+' | b'-' | b'@' | b'\t' | b'\r' => return true,
            b' ' | b'\n' => {}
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
