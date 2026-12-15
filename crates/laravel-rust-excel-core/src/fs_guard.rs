use std::{
    fs::{File, OpenOptions},
    path::Path,
};

use crate::{ExcelError, Result};

/// Opens a regular file. Set `no_follow` for untrusted upload paths.
pub fn open_regular_file(path: &Path, no_follow: bool) -> Result<File> {
    let mut options = OpenOptions::new();
    options.read(true);
    #[cfg(unix)]
    {
        use std::os::unix::fs::OpenOptionsExt;
        options.custom_flags(libc::O_NONBLOCK | if no_follow { libc::O_NOFOLLOW } else { 0 });
    }
    #[cfg(not(unix))]
    if no_follow && path.symlink_metadata()?.file_type().is_symlink() {
        return Err(ExcelError::InvalidArgument("symbolic link input".into()));
    }
    let file = options.open(path)?;
    if !file.metadata()?.is_file() {
        return Err(ExcelError::InvalidArgument("input must be a regular file".into()));
    }
    Ok(file)
}

/// Returns a basename suitable for the framework adapter's `download` filename.
///
/// Removes path components, control characters, and quotes. For example,
/// `"some/path/report.xlsx"` becomes `"report.xlsx"`.
pub fn sanitize_download_filename(filename: &str) -> String {
    let basename = filename.rsplit(['/', '\\']).next().unwrap_or_default();
    let clean: String = basename
        .chars()
        .filter(|c| !c.is_control() && !matches!(c, '"' | '\''))
        .collect();
    let clean = clean.trim();
    if matches!(clean, "" | "." | "..") {
        "spreadsheet".into()
    } else {
        clean.into()
    }
}
