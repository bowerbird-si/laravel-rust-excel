use std::io::{self, BufReader, Read, Seek, SeekFrom};

use crc32fast::Hasher;
use flate2::bufread::DeflateDecoder;
use quick_xml::events::Event;
use zip::{
    CompressionMethod, ZipArchive,
    read::{ArchiveOffset, Config, ZipFile},
};

use super::xml_guard::XmlGuard;

use crate::{ExcelError, LimitKind, ReaderLimits, Result, error::check};

pub(crate) const OLE_MAGIC: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

fn safe_path(path: &[u8]) -> Result<()> {
    let bad_segment = |segment: &[u8]| {
        segment == b".." || (segment.get(1) == Some(&b':') && segment[0].is_ascii_alphabetic())
    };
    if path.is_empty()
        || path.starts_with(b"/")
        || path.contains(&0)
        || path.contains(&b'\\')
        || path.split(|&b| b == b'/').any(bad_segment)
    {
        return Err(ExcelError::PathTraversal(
            String::from_utf8_lossy(path).into_owned(),
        ));
    }
    Ok(())
}

pub(super) fn resolve_target(part: &str, target: &str, mode: Option<&str>) -> Result<String> {
    if mode.is_some_and(|s| s.eq_ignore_ascii_case("external"))
        || target.contains([':', '%', '#', '?'])
        || target.contains("//")
    {
        return Err(ExcelError::PathTraversal(target.into()));
    }
    let (directory, target) = match target.strip_prefix('/') {
        Some(rooted) => ("", rooted),
        None => (part.rsplit_once('/').map_or("", |(dir, _)| dir), target),
    };
    safe_path(target.as_bytes())?;
    let joined = [directory, target].join("/");
    let resolved = joined
        .split('/')
        .filter(|s| !matches!(*s, "." | ""))
        .collect::<Vec<_>>()
        .join("/");
    safe_path(resolved.as_bytes())?;
    Ok(resolved)
}

pub(super) fn relationship_part(part: &str) -> String {
    part.rsplit_once('/').map_or_else(
        || format!("_rels/{part}.rels"),
        |(directory, name)| format!("{directory}/_rels/{name}.rels"),
    )
}

pub(crate) struct GuardedZipArchive<R> {
    inner: ZipArchive<R>,
    limits: ReaderLimits,
}

impl<R: Read + Seek> GuardedZipArchive<R> {
    pub(crate) fn new(mut source: R, limits: ReaderLimits) -> Result<Self> {
        source.rewind()?;
        let mut prefix = Vec::new();
        (&mut source).take(8).read_to_end(&mut prefix)?;
        if prefix == OLE_MAGIC {
            return Err(ExcelError::UnsupportedFeature(
                "encrypted or legacy Excel workbook".into(),
            ));
        }
        let length = source.seek(SeekFrom::End(0))?;
        check(LimitKind::ArchiveBytes, length, limits.max_archive_bytes)?;
        // Limit central-directory metadata before asking zip to allocate its index.
        precheck_entry_count(&mut source, length, limits.max_zip_entries)?;
        let mut inner = ZipArchive::with_config(
            Config {
                archive_offset: ArchiveOffset::Known(0),
            },
            source,
        )?;
        check(LimitKind::ZipEntries, inner.len() as u64, limits.max_zip_entries)?;
        for path in inner.file_names_raw() {
            safe_path(path)?;
        }
        for path in inner.file_names() {
            safe_path(path?.as_bytes())?;
        }
        inner.validate_header_consistency()?;
        Ok(Self { inner, limits })
    }

    pub(crate) fn contains(&self, path: &str) -> bool {
        self.inner.index_for_name(path).is_some()
    }

    pub(crate) fn entry(&mut self, path: &str) -> Result<GuardedEntry<'_, R>> {
        safe_path(path.as_bytes())?;
        let index = self
            .inner
            .index_for_name(path)
            .ok_or(zip::result::ZipError::FileNotFound)?;
        let file = self.inner.by_index_raw(index)?;
        GuardedEntry::new(file, self.limits, 0)
    }

    pub(super) fn validate_payloads(&mut self) -> Result<()> {
        let mut total = 0_u64;
        for index in 0..self.inner.len() {
            let file = self.inner.by_index_raw(index)?;
            let name = file.name()?.to_ascii_lowercase();
            let is_xml = [".xml", ".rels", ".vml"]
                .iter()
                .any(|extension| name.ends_with(extension));
            let mut reader = GuardedEntry::new(file, self.limits, total)?;
            if is_xml {
                let mut xml = XmlGuard::new(BufReader::new(&mut reader), self.limits);
                while !matches!(xml.next()?, Event::Eof) {}
            } else {
                io::copy(&mut reader, &mut io::sink()).map_err(from_io)?;
            }
            total = total.saturating_add(reader.read);
        }
        Ok(())
    }
}

fn precheck_entry_count<R: Read + Seek>(source: &mut R, length: u64, limit: u64) -> Result<()> {
    // Cover zip 9.9.0's full 65,572-byte EOCD search range (in-memory struct size + 65,535 max comment).
    const WINDOW: u64 = 65_536 + 64;
    let start = length.saturating_sub(WINDOW);
    source.seek(SeekFrom::Start(start))?;
    let mut tail = Vec::new();
    source.take(WINDOW).read_to_end(&mut tail)?;

    let mut found = false;
    let mut ambiguous = false;
    for (offset, eocd) in tail.windows(22).enumerate().rev() {
        if !eocd.starts_with(b"PK\x05\x06") {
            continue;
        }
        let end = offset + 22 + usize::from(u16::from_le_bytes([eocd[20], eocd[21]]));
        if end > tail.len() {
            continue;
        }
        let position = start + offset as u64;
        let entries = u16::from_le_bytes([eocd[10], eocd[11]]);
        let size = u32::from_le_bytes([eocd[12], eocd[13], eocd[14], eocd[15]]);
        let directory = u32::from_le_bytes([eocd[16], eocd[17], eocd[18], eocd[19]]);
        let zip64 = entries == u16::MAX || size == u32::MAX || directory == u32::MAX;
        if zip64 {
            let Some(entries64) = zip64_entries(source, position)? else {
                // zip can fall back to ZIP32 when the locator is absent.
                if eocd[4..8] == [0; 4] && eocd[8..10] == eocd[10..12] {
                    check(LimitKind::ZipEntries, u64::from(entries), limit)?;
                }
                return Err(ExcelError::InvalidFormat("missing ZIP64 directory".into()));
            };
            check(LimitKind::ZipEntries, entries64, limit)?;
            if entries != u16::MAX {
                check(LimitKind::ZipEntries, u64::from(entries), limit)?;
            }
        } else {
            // zip only considers single-disk ZIP32 records whose directory can start here.
            if eocd[4..8] != [0; 4] || eocd[8..10] != eocd[10..12] {
                continue;
            }
            if entries == 0 {
                if u64::from(directory) > position {
                    continue;
                }
            } else {
                if u64::from(directory) + 4 > position {
                    continue;
                }
                source.seek(SeekFrom::Start(u64::from(directory)))?;
                let mut signature = [0; 4];
                source.read_exact(&mut signature)?;
                if signature != *b"PK\x01\x02" {
                    continue;
                }
            }
            check(LimitKind::ZipEntries, u64::from(entries), limit)?;
        }
        ambiguous |= found || end != tail.len();
        found = true;
    }
    if found && !ambiguous {
        Ok(())
    } else {
        Err(ExcelError::InvalidFormat(
            "missing or ambiguous ZIP directory".into(),
        ))
    }
}

fn zip64_entries(source: &mut (impl Read + Seek), eocd: u64) -> Result<Option<u64>> {
    let Some(locator_offset) = eocd.checked_sub(20) else {
        return Ok(None);
    };
    source.seek(SeekFrom::Start(locator_offset))?;
    let mut locator = [0; 20];
    source.read_exact(&mut locator)?;
    if !locator.starts_with(b"PK\x06\x07") {
        return Ok(None);
    }
    let invalid = || ExcelError::InvalidFormat("invalid ZIP64 directory".into());
    let offset = le_u64(&locator[8..16])?;
    if offset.checked_add(56).is_none_or(|end| end > locator_offset) {
        return Err(invalid());
    }
    source.seek(SeekFrom::Start(offset))?;
    let mut record = [0; 56];
    source.read_exact(&mut record)?;
    if !record.starts_with(b"PK\x06\x06") || le_u64(&record[4..12])? != locator_offset - offset - 12 {
        return Err(invalid());
    }
    Ok(Some(le_u64(&record[32..40])?))
}

fn le_u64(bytes: &[u8]) -> Result<u64> {
    Ok(u64::from_le_bytes(bytes.try_into().map_err(|_| {
        ExcelError::InvalidFormat("invalid ZIP64 field".into())
    })?))
}

enum EntryReader<'a, R: Read> {
    Stored(ZipFile<'a, R>),
    Deflated(Box<DeflateDecoder<BufReader<ZipFile<'a, R>>>>),
}

pub(crate) struct GuardedEntry<'a, R: Read> {
    inner: EntryReader<'a, R>,
    read: u64,
    prior_total: u64,
    compressed: u64,
    expected: u64,
    expected_crc: u32,
    crc: Hasher,
    limits: ReaderLimits,
    finished: bool,
}

impl<'a, R: Read> GuardedEntry<'a, R> {
    fn new(file: ZipFile<'a, R>, limits: ReaderLimits, prior_total: u64) -> Result<Self> {
        if file.encrypted() {
            return Err(ExcelError::UnsupportedFeature("encrypted ZIP entry".into()));
        }
        let compressed = file.compressed_size();
        let expected = file.size();
        let expected_crc = file.crc32();
        let inner = match file.compression() {
            CompressionMethod::Stored => EntryReader::Stored(file),
            CompressionMethod::Deflated => {
                EntryReader::Deflated(Box::new(DeflateDecoder::new(BufReader::new(file))))
            }
            _ => return Err(ExcelError::UnsupportedFeature("ZIP compression method".into())),
        };
        Ok(Self {
            inner,
            read: 0,
            prior_total,
            compressed,
            expected,
            expected_crc,
            crc: Hasher::new(),
            limits,
            finished: false,
        })
    }

    fn validate(&self) -> Result<()> {
        check(
            LimitKind::UncompressedEntryBytes,
            self.read,
            self.limits.max_uncompressed_entry_bytes,
        )?;
        check(
            LimitKind::TotalUncompressedBytes,
            self.prior_total.saturating_add(self.read),
            self.limits.max_total_uncompressed_bytes,
        )?;
        if self.read > 1024 * 1024
            && self.read
                > self
                    .compressed_consumed()
                    .saturating_mul(self.limits.max_compression_ratio)
        {
            return Err(ExcelError::ZipBomb);
        }
        if self.read > self.expected {
            return Err(ExcelError::InvalidFormat(
                "ZIP entry length differs from its header".into(),
            ));
        }
        Ok(())
    }

    fn compressed_consumed(&self) -> u64 {
        match &self.inner {
            EntryReader::Stored(_) => self.read,
            EntryReader::Deflated(decoder) => decoder.total_in(),
        }
    }

    fn validate_eof(&self) -> Result<()> {
        if self.read != self.expected || self.compressed_consumed() != self.compressed {
            return Err(ExcelError::InvalidFormat(
                "ZIP entry length differs from its header".into(),
            ));
        }
        if self.crc.clone().finalize() != self.expected_crc {
            return Err(ExcelError::InvalidFormat("ZIP entry checksum mismatch".into()));
        }
        Ok(())
    }
}

impl<R: Read> Read for GuardedEntry<'_, R> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        if buf.is_empty() || self.finished {
            return Ok(0);
        }
        let take = buf.len().min(8192);
        let bytes = match &mut self.inner {
            EntryReader::Stored(reader) => reader.read(&mut buf[..take])?,
            EntryReader::Deflated(reader) => reader.read(&mut buf[..take])?,
        };
        self.read = self.read.saturating_add(bytes as u64);
        self.validate().map_err(io::Error::other)?;
        if bytes == 0 {
            self.validate_eof().map_err(io::Error::other)?;
            self.finished = true;
        } else {
            self.crc.update(&buf[..bytes]);
        }
        Ok(bytes)
    }
}

pub(super) fn from_io(error: io::Error) -> ExcelError {
    if error.get_ref().is_some_and(|source| source.is::<ExcelError>()) {
        if let Some(source) = error.into_inner().and_then(|e| e.downcast::<ExcelError>().ok()) {
            return *source;
        }
        return ExcelError::InvalidFormat("ZIP input error".into());
    }
    ExcelError::Io(error)
}
