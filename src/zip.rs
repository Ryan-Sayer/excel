//! Just enough ZIP for Office packages: read the central directory, inflate a part whole or as a
//! stream, copy a part's compressed bytes unchanged, and write new parts, compressing big ones on
//! every core at once.

use std::collections::HashMap;
use std::io::Read;
use std::sync::atomic::{AtomicUsize, Ordering};

use flate2::{Compress, Compression, Decompress, FlushCompress, FlushDecompress, Status};

use crate::error::{Error, Result};

const LOCAL: u32 = 0x0403_4b50;
const CENTRAL: u32 = 0x0201_4b50;
const END: u32 = 0x0605_4b50;
const END64: u32 = 0x0606_4b50;
const END64_LOCATOR: u32 = 0x0706_4b50;

/// A part read whole may inflate to at most this. A part that inflates past it is a ZIP bomb, not a
/// workbook: a few megabytes of deflate can otherwise ask for many gigabytes. Sheets read row by row
/// are streamed and do not count against it.
pub(crate) const MAX_PART: usize = 1 << 30;

/// One file inside the package, as the central directory describes it.
#[derive(Debug, Clone)]
pub(crate) struct Entry {
    pub name: String,
    pub method: u16,
    pub flags: u16,
    pub crc: u32,
    pub compressed: u64,
    pub size: u64,
    pub header_offset: u64,
    pub dos_time: u16,
    pub dos_date: u16,
}

/// A ZIP package held in memory.
pub(crate) struct Archive {
    data: Vec<u8>,
    entries: Vec<Entry>,
    by_name: HashMap<String, usize>,
}

fn u16_at(b: &[u8], at: usize) -> Result<u16> {
    b.get(at..at + 2).map(|s| u16::from_le_bytes([s[0], s[1]])).ok_or_else(|| Error::Zip("cut short".into()))
}

fn u32_at(b: &[u8], at: usize) -> Result<u32> {
    b.get(at..at + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]])).ok_or_else(|| Error::Zip("cut short".into()))
}

fn u64_at(b: &[u8], at: usize) -> Result<u64> {
    b.get(at..at + 8).map(|s| u64::from_le_bytes(s.try_into().unwrap())).ok_or_else(|| Error::Zip("cut short".into()))
}

impl Archive {
    /// A package with nothing in it, for a workbook that is not one (`.xls`).
    pub fn empty() -> Self {
        Archive { data: Vec::new(), entries: Vec::new(), by_name: HashMap::new() }
    }

    pub fn new(data: Vec<u8>) -> Result<Self> {
        if data.starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) {
            // An OLE compound file: what Excel saves when a workbook has a password to open.
            return Err(Error::Encrypted);
        }
        let floor = data.len().saturating_sub(22 + 65_535);
        let end = (floor..=data.len().saturating_sub(22))
            .rev()
            .find(|&at| u32_at(&data, at).ok() == Some(END))
            .ok_or_else(|| Error::Zip("no end of central directory".into()))?;
        let mut count = u16_at(&data, end + 10)? as u64;
        let mut dir_offset = u32_at(&data, end + 16)? as u64;
        if (count == 0xFFFF || dir_offset == 0xFFFF_FFFF) && end >= 20 && u32_at(&data, end - 20)? == END64_LOCATOR {
            let end64 = u64_at(&data, end - 20 + 8)? as usize;
            if u32_at(&data, end64)? != END64 {
                return Err(Error::Zip("damaged ZIP64 directory".into()));
            }
            count = u64_at(&data, end64 + 32)?;
            dir_offset = u64_at(&data, end64 + 48)?;
        }
        let mut entries = Vec::with_capacity(count.min(100_000) as usize);
        let mut at = dir_offset as usize;
        for _ in 0..count {
            if u32_at(&data, at)? != CENTRAL {
                return Err(Error::Zip("damaged central directory".into()));
            }
            let flags = u16_at(&data, at + 8)?;
            let method = u16_at(&data, at + 10)?;
            let dos_time = u16_at(&data, at + 12)?;
            let dos_date = u16_at(&data, at + 14)?;
            let crc = u32_at(&data, at + 16)?;
            let mut compressed = u32_at(&data, at + 20)? as u64;
            let mut size = u32_at(&data, at + 24)? as u64;
            let name_len = u16_at(&data, at + 28)? as usize;
            let extra_len = u16_at(&data, at + 30)? as usize;
            let comment_len = u16_at(&data, at + 32)? as usize;
            let mut header_offset = u32_at(&data, at + 42)? as u64;
            let name_bytes = data.get(at + 46..at + 46 + name_len).ok_or_else(|| Error::Zip("cut short".into()))?;
            let name = String::from_utf8_lossy(name_bytes).replace('\\', "/");
            // Some writers add a leading `/` or `./` to part names.
            let mut name = name.as_str();
            while let Some(rest) = name.strip_prefix('/').or_else(|| name.strip_prefix("./")) {
                name = rest;
            }
            let name = name.to_string();
            // ZIP64: the real sizes and offset sit in an extra field, in this order, for each one that overflowed.
            let mut extra = at + 46 + name_len;
            let extra_end = extra + extra_len;
            while extra + 4 <= extra_end {
                let id = u16_at(&data, extra)?;
                let len = u16_at(&data, extra + 2)? as usize;
                if id == 1 {
                    let mut p = extra + 4;
                    if size == 0xFFFF_FFFF {
                        size = u64_at(&data, p)?;
                        p += 8;
                    }
                    if compressed == 0xFFFF_FFFF {
                        compressed = u64_at(&data, p)?;
                        p += 8;
                    }
                    if header_offset == 0xFFFF_FFFF {
                        header_offset = u64_at(&data, p)?;
                    }
                }
                extra += 4 + len;
            }
            entries.push(Entry { name, method, flags, crc, compressed, size, header_offset, dos_time, dos_date });
            at = extra_end + comment_len;
        }
        let by_name = entries.iter().enumerate().map(|(i, e)| (e.name.to_ascii_lowercase(), i)).collect();
        Ok(Archive { data, entries, by_name })
    }

    pub fn entries(&self) -> &[Entry] {
        &self.entries
    }

    /// The entry for a part name such as `xl/workbook.xml` (Office treats part names case-insensitively).
    pub fn entry(&self, name: &str) -> Option<&Entry> {
        let name = name.trim_start_matches('/');
        self.by_name.get(&name.to_ascii_lowercase()).map(|&i| &self.entries[i])
    }

    pub fn contains(&self, name: &str) -> bool {
        self.entry(name).is_some()
    }

    /// The compressed bytes of an entry, exactly as stored.
    pub fn raw(&self, entry: &Entry) -> Result<&[u8]> {
        let at = entry.header_offset as usize;
        if u32_at(&self.data, at)? != LOCAL {
            return Err(Error::Zip(format!("{}: damaged local header", entry.name)));
        }
        let start = at + 30 + u16_at(&self.data, at + 26)? as usize + u16_at(&self.data, at + 28)? as usize;
        self.data.get(start..start + entry.compressed as usize).ok_or_else(|| Error::Zip(format!("{}: cut short", entry.name)))
    }

    /// The whole uncompressed contents of a part.
    pub fn read(&self, name: &str) -> Result<Vec<u8>> {
        let entry = self.entry(name).ok_or_else(|| Error::MissingPart(name.to_string()))?;
        self.read_entry(entry)
    }

    /// A part of XML as UTF-8: parts saved as UTF-16 (with a byte order mark, which the package
    /// format allows) are converted, a UTF-8 mark is dropped.
    pub fn read_xml(&self, name: &str) -> Result<Vec<u8>> {
        let bytes = self.read(name)?;
        Ok(match bytes.as_slice() {
            [0xFF, 0xFE, rest @ ..] => utf16_to_utf8(rest, u16::from_le_bytes),
            [0xFE, 0xFF, rest @ ..] => utf16_to_utf8(rest, u16::from_be_bytes),
            [0xEF, 0xBB, 0xBF, rest @ ..] => rest.to_vec(),
            _ => bytes,
        })
    }

    pub fn read_entry(&self, entry: &Entry) -> Result<Vec<u8>> {
        let raw = self.raw(entry)?;
        match entry.method {
            0 => Ok(raw.to_vec()),
            8 => {
                // The declared size is a hint only: never trust it for more than a sensible first allocation.
                let mut out = Vec::with_capacity((entry.size as usize).min(64 << 20));
                let mut inflater = Decompress::new(false);
                loop {
                    let before_in = inflater.total_in() as usize;
                    if out.len() == out.capacity() {
                        out.reserve(out.capacity().max(1 << 16));
                    }
                    let status = inflater
                        .decompress_vec(&raw[before_in..], &mut out, FlushDecompress::Finish)
                        .map_err(|e| Error::Zip(format!("{}: {e}", entry.name)))?;
                    if out.len() > MAX_PART {
                        return Err(Error::Zip(format!("{}: inflates past {} MiB", entry.name, MAX_PART >> 20)));
                    }
                    match status {
                        Status::StreamEnd => break,
                        _ if inflater.total_in() as usize == raw.len() && out.len() < out.capacity() => {
                            return Err(Error::Zip(format!("{}: compressed data cut short", entry.name)));
                        }
                        _ => {}
                    }
                }
                Ok(out)
            }
            m => Err(Error::Zip(format!("{}: compression method {m} is not supported", entry.name))),
        }
    }

    /// A reader that inflates a part as it is read, so a huge sheet never sits in memory whole.
    pub fn stream(&self, name: &str) -> Result<PartReader<'_>> {
        let entry = self.entry(name).ok_or_else(|| Error::MissingPart(name.to_string()))?;
        let raw = self.raw(entry)?;
        match entry.method {
            0 => Ok(PartReader::Stored(raw)),
            8 => Ok(PartReader::Deflated(Box::new(flate2::bufread::DeflateDecoder::new(raw)))),
            m => Err(Error::Zip(format!("{}: compression method {m} is not supported", entry.name))),
        }
    }
}

fn utf16_to_utf8(bytes: &[u8], unit: fn([u8; 2]) -> u16) -> Vec<u8> {
    let units = bytes.as_chunks::<2>().0.iter().map(|c| unit(*c));
    char::decode_utf16(units).map(|c| c.unwrap_or('\u{FFFD}')).collect::<String>().into_bytes()
}

/// A part being inflated as it is read.
pub(crate) enum PartReader<'a> {
    Stored(&'a [u8]),
    Deflated(Box<flate2::bufread::DeflateDecoder<&'a [u8]>>),
}

impl Read for PartReader<'_> {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        match self {
            PartReader::Stored(s) => s.read(buf),
            PartReader::Deflated(d) => d.read(buf),
        }
    }
}

/// A part to write: its contents are the chunks one after another. Big parts come in several chunks
/// so they can be compressed in parallel.
pub(crate) struct NewPart {
    pub name: String,
    pub chunks: Vec<Chunk>,
}

/// A piece of a part: bytes still to compress, or bytes already compressed by [`deflate_piece`] (so
/// the uncompressed bytes need not be kept until the package is written).
pub(crate) enum Chunk {
    Raw(Vec<u8>),
    Deflated(Deflated),
}

/// A piece compressed ahead of time: not the end of its part's stream, so pieces join one after another.
pub(crate) struct Deflated {
    crc: crc32fast::Hasher,
    size: u64,
    data: Vec<u8>,
}

/// Compresses a piece that is not the end of its part (the part's last chunk must come after it).
pub(crate) fn deflate_piece(bytes: &[u8], level: u32) -> Deflated {
    let mut crc = crc32fast::Hasher::new();
    crc.update(bytes);
    Deflated { crc, size: bytes.len() as u64, data: deflate(bytes, level, false) }
}

impl NewPart {
    pub fn whole(name: impl Into<String>, bytes: Vec<u8>) -> Self {
        NewPart { name: name.into(), chunks: vec![Chunk::Raw(bytes)] }
    }
}

/// What goes into the package, in order.
pub(crate) enum Item<'a> {
    New(NewPart),
    /// An entry copied byte for byte from an existing package.
    Copy(&'a Archive, &'a Entry),
}

/// Splits chunks bigger than this so one big part still uses every core.
const CHUNK: usize = 1 << 20;

fn deflate(input: &[u8], level: u32, last: bool) -> Vec<u8> {
    // Every chunk but the last ends on a full flush: it is byte-aligned and needs no history, so the
    // chunks, compressed separately, join into one valid stream (the way pigz does it).
    let mut c = Compress::new(Compression::new(level), false);
    let mut out = Vec::with_capacity(input.len() / 3 + 128);
    let flush = if last { FlushCompress::Finish } else { FlushCompress::Full };
    loop {
        let done_in = c.total_in() as usize;
        let status = c.compress_vec(&input[done_in..], &mut out, flush).expect("deflate never fails on valid input");
        let all_in = c.total_in() as usize == input.len();
        if (last && status == Status::StreamEnd) || (!last && all_in && out.len() < out.capacity()) {
            // Pieces are kept until the package is written; give back the room they didn't use.
            if out.capacity() - out.len() > out.len() / 8 {
                out.shrink_to_fit();
            }
            return out;
        }
        out.reserve(out.capacity().max(1 << 14));
    }
}

/// Runs `f` over `0..n` on every core and returns the results in order.
pub(crate) fn par_map<R: Send>(n: usize, f: impl Fn(usize) -> R + Sync) -> Vec<R> {
    let threads = std::thread::available_parallelism().map(|n| n.get()).unwrap_or(1).min(n.max(1));
    if threads <= 1 {
        return (0..n).map(f).collect();
    }
    let next = AtomicUsize::new(0);
    let mut results: Vec<(usize, R)> = std::thread::scope(|s| {
        let handles: Vec<_> = (0..threads)
            .map(|_| {
                s.spawn(|| {
                    let mut mine = Vec::new();
                    loop {
                        let i = next.fetch_add(1, Ordering::Relaxed);
                        if i >= n {
                            return mine;
                        }
                        mine.push((i, f(i)));
                    }
                })
            })
            .collect();
        handles.into_iter().flat_map(|h| h.join().expect("worker panicked")).collect()
    });
    results.sort_unstable_by_key(|(i, _)| *i);
    results.into_iter().map(|(_, r)| r).collect()
}

struct Packed<'a> {
    crc: u32,
    size: u64,
    /// The compressed stream, in pieces (joined only as they are written out).
    data: Vec<std::borrow::Cow<'a, [u8]>>,
}

impl Packed<'_> {
    fn len(&self) -> usize {
        self.data.iter().map(|d| d.len()).sum()
    }
}

fn pack_all<'a>(parts: &[&'a NewPart], level: u32) -> Vec<Packed<'a>> {
    use std::borrow::Cow;
    // Every raw piece is a task (big chunks are cut into 1 MB pieces); pieces compressed already pass
    // through. A part's very last piece ends the stream, so a part ending on a compressed piece gets
    // an empty last piece to do that.
    enum Slot<'a> {
        Task(usize),
        Ready(&'a Deflated),
    }
    let mut tasks: Vec<(&'a [u8], bool)> = Vec::new();
    let mut slots: Vec<Vec<Slot<'a>>> = Vec::with_capacity(parts.len());
    for part in parts {
        let mut mine: Vec<Slot<'a>> = Vec::new();
        for chunk in &part.chunks {
            match chunk {
                Chunk::Raw(bytes) => {
                    for piece in bytes.chunks(CHUNK) {
                        mine.push(Slot::Task(tasks.len()));
                        tasks.push((piece, false));
                    }
                }
                Chunk::Deflated(d) => mine.push(Slot::Ready(d)),
            }
        }
        match mine.last() {
            Some(Slot::Task(t)) => tasks[*t].1 = true,
            _ => {
                mine.push(Slot::Task(tasks.len()));
                tasks.push((&[], true));
            }
        }
        slots.push(mine);
    }
    let mut done: Vec<Option<Deflated>> = par_map(tasks.len(), |t| {
        let (piece, last) = tasks[t];
        let mut crc = crc32fast::Hasher::new();
        crc.update(piece);
        Some(Deflated { crc, size: piece.len() as u64, data: deflate(piece, level, last) })
    });
    slots
        .into_iter()
        .map(|mine| {
            let mut hasher = crc32fast::Hasher::new();
            let mut packed = Packed { crc: 0, size: 0, data: Vec::with_capacity(mine.len()) };
            for slot in mine {
                let (crc, size, data) = match slot {
                    Slot::Task(t) => {
                        let d = done[t].take().expect("each task is used once");
                        (d.crc, d.size, Cow::Owned(d.data))
                    }
                    Slot::Ready(d) => (d.crc.clone(), d.size, Cow::Borrowed(d.data.as_slice())),
                };
                hasher.combine(&crc);
                packed.size += size;
                packed.data.push(data);
            }
            packed.crc = hasher.finalize();
            packed
        })
        .collect()
}

/// Seconds since 1970 (UTC), now.
pub(crate) fn unix_now() -> u64 {
    std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs()).unwrap_or(0)
}

/// The DOS date and time ZIP stores for a moment (UTC).
fn dos_at(secs: u64) -> (u16, u16) {
    let (y, m, d) = crate::date::civil_from_days((secs / 86_400) as i64);
    let rem = secs % 86_400;
    let time = ((rem / 3600) << 11 | (rem % 3600 / 60) << 5 | ((rem % 60) / 2)) as u16;
    let date = (((y - 1980).clamp(0, 127) as u16) << 9) | ((m as u16) << 5) | d as u16;
    (time, date)
}

/// Writes a package: new parts compressed in parallel, copied parts byte for byte. New parts are
/// dated `at` (seconds since 1970, UTC), or now.
pub(crate) fn write_package(items: Vec<Item<'_>>, level: u32, at: Option<u64>) -> Result<Vec<u8>> {
    let new_parts: Vec<&NewPart> = items
        .iter()
        .filter_map(|i| match i {
            Item::New(p) => Some(p),
            Item::Copy(..) => None,
        })
        .collect();
    let packed = pack_all(&new_parts, level).into_iter();
    let packed: Vec<Packed<'_>> = packed.collect();
    let total: usize = packed.iter().map(Packed::len).sum::<usize>()
        + items.iter().map(|i| if let Item::Copy(_, e) = i { e.compressed as usize } else { 0 }).sum::<usize>();
    let mut packed = packed.into_iter();
    let mut out: Vec<u8> = Vec::with_capacity(total + 64 * items.len() + 4096);
    let mut central: Vec<u8> = Vec::new();
    let (now_time, now_date) = dos_at(at.unwrap_or_else(unix_now));
    let mut count: u64 = 0;
    for item in &items {
        let (name, method, flags, crc, size, time, date): (&str, u16, u16, u32, u64, u16, u16);
        let data: Vec<&[u8]>;
        let packed_part;
        match item {
            Item::New(part) => {
                packed_part = packed.next().expect("one packed result per new part");
                name = &part.name;
                method = 8;
                flags = 0;
                crc = packed_part.crc;
                size = packed_part.size;
                data = packed_part.data.iter().map(|d| d.as_ref()).collect();
                time = now_time;
                date = now_date;
            }
            Item::Copy(archive, entry) => {
                name = &entry.name;
                method = entry.method;
                // Drop the data-descriptor flag: the sizes are written up front here.
                flags = entry.flags & !0x0008 & !0x0001;
                crc = entry.crc;
                size = entry.size;
                data = vec![archive.raw(entry)?];
                time = entry.dos_time;
                date = entry.dos_date;
            }
        }
        let offset = out.len() as u64;
        let data_len: usize = data.iter().map(|d| d.len()).sum();
        if offset > u32::MAX as u64 || size > u32::MAX as u64 || data_len as u64 > u32::MAX as u64 {
            return Err(Error::Unsupported("workbooks over 4 GB are not supported".into()));
        }
        let flags = if name.is_ascii() { flags } else { flags | 0x0800 };
        let mut header = Vec::with_capacity(30 + name.len());
        header.extend_from_slice(&LOCAL.to_le_bytes());
        header.extend_from_slice(&20u16.to_le_bytes());
        header.extend_from_slice(&flags.to_le_bytes());
        header.extend_from_slice(&method.to_le_bytes());
        header.extend_from_slice(&time.to_le_bytes());
        header.extend_from_slice(&date.to_le_bytes());
        header.extend_from_slice(&crc.to_le_bytes());
        header.extend_from_slice(&(data_len as u32).to_le_bytes());
        header.extend_from_slice(&(size as u32).to_le_bytes());
        header.extend_from_slice(&(name.len() as u16).to_le_bytes());
        header.extend_from_slice(&0u16.to_le_bytes());
        header.extend_from_slice(name.as_bytes());
        out.extend_from_slice(&header);
        for piece in &data {
            out.extend_from_slice(piece);
        }

        central.extend_from_slice(&CENTRAL.to_le_bytes());
        central.extend_from_slice(&20u16.to_le_bytes());
        central.extend_from_slice(&header[4..30]);
        central.extend_from_slice(&0u16.to_le_bytes()); // comment
        central.extend_from_slice(&0u16.to_le_bytes()); // disk
        central.extend_from_slice(&0u16.to_le_bytes()); // internal attributes
        central.extend_from_slice(&0u32.to_le_bytes()); // external attributes
        central.extend_from_slice(&(offset as u32).to_le_bytes());
        central.extend_from_slice(name.as_bytes());
        count += 1;
    }
    if count > 0xFFFF {
        return Err(Error::Unsupported("more than 65,535 parts in one package".into()));
    }
    let dir_offset = out.len() as u32;
    out.extend_from_slice(&central);
    out.extend_from_slice(&END.to_le_bytes());
    out.extend_from_slice(&[0, 0, 0, 0]);
    out.extend_from_slice(&(count as u16).to_le_bytes());
    out.extend_from_slice(&(count as u16).to_le_bytes());
    out.extend_from_slice(&(central.len() as u32).to_le_bytes());
    out.extend_from_slice(&dir_offset.to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn chunks_compressed_apart_read_back_as_one_part() {
        let text: Vec<u8> = (0..3_000_000u32).flat_map(|i| format!("<c r=\"A{i}\"><v>{}</v></c>", i % 977).into_bytes()).collect();
        let small = b"hello".to_vec();
        let bytes = write_package(
            vec![
                Item::New(NewPart {
                    name: "big.xml".into(),
                    chunks: vec![Chunk::Raw(text[..5_000_000].to_vec()), Chunk::Raw(text[5_000_000..].to_vec())],
                }),
                Item::New(NewPart::whole("small.txt", small.clone())),
                Item::New(NewPart::whole("empty", Vec::new())),
            ],
            6,
            None,
        )
        .unwrap();
        let archive = Archive::new(bytes).unwrap();
        assert_eq!(archive.read("big.xml").unwrap(), text);
        assert_eq!(archive.read("SMALL.txt").unwrap(), small);
        assert!(archive.read("empty").unwrap().is_empty());
        let mut streamed = Vec::new();
        archive.stream("big.xml").unwrap().read_to_end(&mut streamed).unwrap();
        assert_eq!(streamed, text);
        let mut crc = crc32fast::Hasher::new();
        crc.update(&text);
        assert_eq!(archive.entry("big.xml").unwrap().crc, crc.finalize());

        // Copying keeps the bytes exactly.
        let again = write_package(archive.entries().iter().map(|e| Item::Copy(&archive, e)).collect(), 6, None).unwrap();
        let copy = Archive::new(again).unwrap();
        assert_eq!(copy.read("big.xml").unwrap(), text);
        assert_eq!(copy.raw(copy.entry("big.xml").unwrap()).unwrap(), archive.raw(archive.entry("big.xml").unwrap()).unwrap());
    }
}
