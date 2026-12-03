//! Just enough of the OLE compound file format ([MS-CFB]) to take a stream out of one: the container an
//! Excel 97–2003 workbook (and a password-protected `.xlsx`) is saved in. Every read is bounds-checked
//! and every chain walk is bounded, so a damaged file is an error, never a panic or a loop.

use std::collections::HashSet;

use crate::error::{Error, Result};

const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const NO_ENTRY: u32 = 0xFFFF_FFFF;

/// True when the bytes start with the compound file signature.
pub(crate) fn is_compound(bytes: &[u8]) -> bool {
    bytes.starts_with(&SIGNATURE)
}

fn bad(why: &str) -> Error {
    Error::Unsupported(format!("not a readable .xls file: {why}"))
}

fn u16_at(b: &[u8], at: usize) -> Result<u16> {
    b.get(at..at + 2).map(|s| u16::from_le_bytes([s[0], s[1]])).ok_or_else(|| bad("cut short"))
}

fn u32_at(b: &[u8], at: usize) -> Result<u32> {
    b.get(at..at + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]])).ok_or_else(|| bad("cut short"))
}

struct Entry {
    name: String,
    kind: u8,
    start: u32,
    size: u64,
    left: u32,
    right: u32,
    child: u32,
}

/// A compound file held in memory.
pub(crate) struct Compound<'a> {
    bytes: &'a [u8],
    sector: usize,
    mini_sector: usize,
    mini_cutoff: u64,
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    mini_stream: Vec<u8>,
    entries: Vec<Entry>,
}

impl<'a> Compound<'a> {
    pub fn open(bytes: &'a [u8]) -> Result<Self> {
        if !is_compound(bytes) || bytes.len() < 512 {
            return Err(bad("no compound file header"));
        }
        let sector_shift = u16_at(bytes, 30)?;
        let mini_shift = u16_at(bytes, 32)?;
        if !(7..=16).contains(&sector_shift) || !(4..=12).contains(&mini_shift) {
            return Err(bad("unusable sector size"));
        }
        let sector = 1usize << sector_shift;
        let mini_sector = 1usize << mini_shift;
        let fat_count = u32_at(bytes, 44)?;
        let first_directory = u32_at(bytes, 48)?;
        let mini_cutoff = u64::from(u32_at(bytes, 56)?);
        let first_mini_fat = u32_at(bytes, 60)?;
        let mini_fat_count = u32_at(bytes, 64)?;
        let first_difat = u32_at(bytes, 68)?;
        let difat_count = u32_at(bytes, 72)?;

        // Where the allocation table lives: 109 sectors named in the header, the rest in a chain.
        let mut fat_sectors = Vec::new();
        for i in 0..109 {
            if fat_sectors.len() as u32 >= fat_count {
                break;
            }
            let s = u32_at(bytes, 76 + i * 4)?;
            if s >= END_OF_CHAIN {
                break;
            }
            fat_sectors.push(s);
        }
        let mut next = first_difat;
        let mut seen = 0;
        while next < END_OF_CHAIN && seen <= difat_count && (fat_sectors.len() as u32) < fat_count {
            let at = offset(bytes, sector, next)?;
            let per = sector / 4 - 1;
            for i in 0..per {
                if fat_sectors.len() as u32 >= fat_count {
                    break;
                }
                let s = u32_at(bytes, at + i * 4)?;
                if s < END_OF_CHAIN {
                    fat_sectors.push(s);
                }
            }
            next = u32_at(bytes, at + per * 4)?;
            seen += 1;
        }
        let mut fat = Vec::with_capacity(fat_sectors.len() * sector / 4);
        for s in fat_sectors {
            let at = offset(bytes, sector, s)?;
            for i in 0..sector / 4 {
                fat.push(u32_at(bytes, at + i * 4)?);
            }
        }

        let mut cf =
            Compound { bytes, sector, mini_sector, mini_cutoff, fat, mini_fat: Vec::new(), mini_stream: Vec::new(), entries: Vec::new() };
        let directory = cf.chain(first_directory, u64::MAX)?;
        cf.entries = directory
            .as_chunks::<128>()
            .0
            .iter()
            .map(|e| {
                let len = (u16_at(e, 64).unwrap_or(0) as usize).min(64);
                let units: Vec<u16> =
                    e[..len.saturating_sub(2)].as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
                Entry {
                    name: String::from_utf16_lossy(&units),
                    kind: e[66],
                    left: u32_at(e, 68).unwrap_or(NO_ENTRY),
                    right: u32_at(e, 72).unwrap_or(NO_ENTRY),
                    child: u32_at(e, 76).unwrap_or(NO_ENTRY),
                    start: u32_at(e, 116).unwrap_or(END_OF_CHAIN),
                    size: e[120..128].try_into().map(u64::from_le_bytes).unwrap_or(0),
                }
            })
            .collect();
        let root = cf.entries.first().ok_or_else(|| bad("empty directory"))?;
        let (root_start, root_size) = (root.start, root.size);
        if mini_fat_count > 0 && first_mini_fat < END_OF_CHAIN {
            let raw = cf.chain(first_mini_fat, u64::from(mini_fat_count) * sector as u64)?;
            cf.mini_fat = raw.as_chunks::<4>().0.iter().map(|c| u32::from_le_bytes([c[0], c[1], c[2], c[3]])).collect();
        }
        if root_size > 0 {
            cf.mini_stream = cf.chain(root_start, root_size)?;
        }
        Ok(cf)
    }

    /// A stream directly inside the root storage, by name (case-insensitive, as the format says).
    pub fn root_stream(&self, name: &str) -> Result<Option<Vec<u8>>> {
        let Some(root) = self.entries.first() else { return Ok(None) };
        // The root's children are a binary tree; walk it rather than trusting the flat list, which also
        // holds streams of embedded objects.
        let mut pending = vec![root.child];
        let mut seen = HashSet::new();
        while let Some(id) = pending.pop() {
            if id == NO_ENTRY || !seen.insert(id) {
                continue;
            }
            let Some(entry) = self.entries.get(id as usize) else { continue };
            if entry.kind == 2 && entry.name.eq_ignore_ascii_case(name) {
                return self.stream(entry).map(Some);
            }
            pending.push(entry.left);
            pending.push(entry.right);
        }
        Ok(None)
    }

    fn stream(&self, entry: &Entry) -> Result<Vec<u8>> {
        if entry.size == 0 {
            return Ok(Vec::new());
        }
        if entry.size >= self.mini_cutoff {
            return self.chain(entry.start, entry.size);
        }
        // The size comes from the file: never let it pick the allocation, only the mini stream can.
        let mut out = Vec::with_capacity((entry.size as usize).min(self.mini_stream.len()));
        let mut s = entry.start;
        let mut steps = 0;
        while s < END_OF_CHAIN && (out.len() as u64) < entry.size {
            steps += 1;
            if steps > self.mini_fat.len() + 1 {
                return Err(bad("a mini sector chain does not end"));
            }
            let at = s as usize * self.mini_sector;
            let take = ((entry.size - out.len() as u64) as usize).min(self.mini_sector);
            let piece = self.mini_stream.get(at..at + take).ok_or_else(|| bad("mini stream cut short"))?;
            out.extend_from_slice(piece);
            s = *self.mini_fat.get(s as usize).unwrap_or(&END_OF_CHAIN);
        }
        Ok(out)
    }

    fn chain(&self, first: u32, size: u64) -> Result<Vec<u8>> {
        let mut out = Vec::new();
        let mut s = first;
        let mut steps = 0;
        while s < END_OF_CHAIN && (out.len() as u64) < size {
            steps += 1;
            if steps > self.fat.len() + 1 {
                return Err(bad("a sector chain does not end"));
            }
            let at = offset(self.bytes, self.sector, s)?;
            let take = ((size - out.len() as u64).min(self.sector as u64)) as usize;
            out.extend_from_slice(&self.bytes[at..at + take]);
            s = *self.fat.get(s as usize).unwrap_or(&END_OF_CHAIN);
        }
        Ok(out)
    }
}

fn offset(bytes: &[u8], sector: usize, s: u32) -> Result<usize> {
    let at = sector as u64 + u64::from(s) * sector as u64;
    if at + sector as u64 <= bytes.len() as u64 { Ok(at as usize) } else { Err(bad("a sector is past the end of the file")) }
}
