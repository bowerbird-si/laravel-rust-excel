use std::{
    fs::File,
    io::{self, Seek, SeekFrom, Write},
};

use laravel::{axum::body::Bytes, http::Download, stream::try_stream};
use tokio::io::AsyncReadExt;

use crate::{ExcelError, LimitKind, Result};

const CHUNK_BYTES: usize = 64 * 1024;

pub(crate) struct DownloadFile {
    file: File,
    limit: u64,
    position: u64,
    exceeded: bool,
}

impl DownloadFile {
    pub(crate) fn new(limit: u64) -> Result<Self> {
        Ok(Self {
            file: tempfile::tempfile()?,
            limit,
            position: 0,
            exceeded: false,
        })
    }

    pub(crate) fn into_download(
        mut self,
        result: Result<()>,
        filename: String,
        mime: &str,
    ) -> Result<Download> {
        if let Err(error @ ExcelError::LimitExceeded { .. }) = result {
            return Err(error);
        }
        if self.exceeded {
            return Err(ExcelError::LimitExceeded {
                kind: LimitKind::ArchiveBytes,
                limit: self.limit,
            });
        }
        result?;
        self.file.rewind()?;

        let chunks = try_stream! {
            let mut file = tokio::fs::File::from_std(self.file);
            loop {
                let mut chunk = vec![0; CHUNK_BYTES];
                let count = file.read(&mut chunk).await.map_err(|error| laravel::Error::new(500, error))?;
                if count == 0 {
                    break;
                }
                chunk.truncate(count);
                yield Bytes::from(chunk);
            }
        };
        Ok(Download::try_stream::<_, _, laravel::Error>(filename, chunks).content_type(mime))
    }
}

impl Write for DownloadFile {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        if buf.len() as u64 > self.limit.saturating_sub(self.position) {
            self.exceeded = true;
            return Err(io::Error::other("spreadsheet download size limit exceeded"));
        }
        let written = self.file.write(buf)?;
        self.position += written as u64;
        Ok(written)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.file.flush()
    }
}

impl Seek for DownloadFile {
    fn seek(&mut self, position: SeekFrom) -> io::Result<u64> {
        self.position = self.file.seek(position)?;
        Ok(self.position)
    }
}
