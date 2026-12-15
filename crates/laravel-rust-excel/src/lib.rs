//! Rust port of rap2hpoutre/fast-excel: streaming XLSX and CSV import and export for Laravel.
//!
//! Upstream: <https://github.com/rap2hpoutre/fast-excel>
//!
//! ```
//! assert_eq!(laravel_rust_excel::version(), env!("CARGO_PKG_VERSION"));
//! ```
#![forbid(unsafe_code)]
#![deny(missing_docs)]

/// The version of this crate.
///
/// ```
/// assert!(!laravel_rust_excel::version().is_empty());
/// ```
pub fn version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

#[cfg(test)]
mod tests {
    #[test]
    fn version_is_set() {
        assert_eq!(super::version(), env!("CARGO_PKG_VERSION"));
    }
}
