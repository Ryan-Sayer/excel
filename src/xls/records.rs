//! Reading the records of a BIFF stream: the record and its CONTINUE parts, a cursor over them that
//! knows how Excel cuts text across CONTINUEs, and the small readers every part of the `.xls` reader uses.

use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::read::Slot;

pub(super) const CONTINUE: u16 = 0x003C;

pub(super) fn bad(why: impl std::fmt::Display) -> Error {
    Error::Unsupported(format!("not a readable .xls file: {why}"))
}

/// One record, with the CONTINUE records that carry on from it.
pub(super) struct Record<'a> {
    pub kind: u16,
    first: [&'a [u8]; 1],
    /// Every part, the first included, but only when a CONTINUE follows: almost every record is one
    /// part, and not allocating for those keeps reading a sheet of cells fast.
    continued: Vec<&'a [u8]>,
}

impl<'a> Record<'a> {
    /// The record's first part, which is the whole body unless a CONTINUE follows.
    pub fn body(&self) -> &'a [u8] {
        self.first[0]
    }

    /// The record's parts: its body, then each CONTINUE's.
    pub fn parts(&self) -> &[&'a [u8]] {
        if self.continued.is_empty() { &self.first } else { &self.continued }
    }

    /// Every part joined, for records whose content is plain bytes (tokens, tables of numbers) and
    /// where a CONTINUE adds no restated text flag.
    pub fn joined(&self) -> std::borrow::Cow<'a, [u8]> {
        if self.continued.is_empty() { std::borrow::Cow::Borrowed(self.first[0]) } else { std::borrow::Cow::Owned(self.continued.concat()) }
    }
}

/// Reads the record at `at`, returning it and where the next one starts.
pub(super) fn record_at(stream: &[u8], at: usize) -> Option<(Record<'_>, usize)> {
    let head = stream.get(at..at + 4)?;
    let kind = u16::from_le_bytes([head[0], head[1]]);
    let len = u16::from_le_bytes([head[2], head[3]]) as usize;
    let body = stream.get(at + 4..at + 4 + len)?;
    let mut continued = Vec::new();
    let mut next = at + 4 + len;
    while let Some(h) = stream.get(next..next + 4) {
        if u16::from_le_bytes([h[0], h[1]]) != CONTINUE {
            break;
        }
        let l = u16::from_le_bytes([h[2], h[3]]) as usize;
        let Some(b) = stream.get(next + 4..next + 4 + l) else { break };
        if continued.is_empty() {
            continued.push(body);
        }
        continued.push(b);
        next += 4 + l;
    }
    Some((Record { kind, first: [body], continued }, next))
}

/// A cursor over a record and its CONTINUE parts. Where text is cut by a CONTINUE, the next part starts
/// with a byte saying whether the rest of the characters are one byte or two.
pub(super) struct Cursor<'a, 'r> {
    parts: &'r [&'a [u8]],
    part: usize,
    pos: usize,
}

impl<'a, 'r> Cursor<'a, 'r> {
    pub fn new(parts: &'r [&'a [u8]]) -> Self {
        Cursor { parts, part: 0, pos: 0 }
    }

    fn current(&mut self) -> Option<&'a [u8]> {
        while self.part < self.parts.len() && self.pos >= self.parts[self.part].len() {
            self.part += 1;
            self.pos = 0;
        }
        self.parts.get(self.part).copied()
    }

    pub fn u8(&mut self) -> Result<u8> {
        let p = self.current().ok_or_else(|| bad("a record is cut short"))?;
        let b = p[self.pos];
        self.pos += 1;
        Ok(b)
    }

    pub fn u16(&mut self) -> Result<u16> {
        Ok(u16::from_le_bytes([self.u8()?, self.u8()?]))
    }

    pub fn u32(&mut self) -> Result<u32> {
        Ok(u32::from_le_bytes([self.u8()?, self.u8()?, self.u8()?, self.u8()?]))
    }

    pub fn skip(&mut self, mut n: usize) -> Result<()> {
        while n > 0 {
            let p = self.current().ok_or_else(|| bad("a record is cut short"))?;
            let take = n.min(p.len() - self.pos);
            self.pos += take;
            n -= take;
        }
        Ok(())
    }

    /// `count` characters, one or two bytes each, into `out`.
    pub fn chars(&mut self, count: usize, mut wide: bool, out: &mut String) -> Result<()> {
        let mut left = count;
        let mut units: Vec<u16> = Vec::new();
        while left > 0 {
            let in_part = self.parts.get(self.part).map_or(0, |p| p.len().saturating_sub(self.pos));
            if in_part == 0 {
                // The text goes on in the next CONTINUE, which restates its width.
                self.part += 1;
                self.pos = 0;
                if self.part >= self.parts.len() {
                    return Err(bad("a string is cut short"));
                }
                wide = self.u8()? & 1 != 0;
                continue;
            }
            let p = self.parts[self.part];
            if wide {
                let n = left.min(in_part / 2);
                if n == 0 {
                    return Err(bad("a string is split inside a character"));
                }
                units.extend(p[self.pos..self.pos + n * 2].as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes([c[0], c[1]])));
                self.pos += n * 2;
                left -= n;
            } else {
                let n = left.min(in_part);
                // One-byte characters are the low byte of UTF-16: Latin-1.
                units.extend(p[self.pos..self.pos + n].iter().map(|&b| u16::from(b)));
                self.pos += n;
                left -= n;
            }
        }
        out.extend(char::decode_utf16(units).map(|c| c.unwrap_or('\u{FFFD}')));
        Ok(())
    }

    /// An `XLUnicodeString`: a 16-bit length, flags, then the characters.
    pub fn unicode_string(&mut self, out: &mut String) -> Result<()> {
        let count = self.u16()? as usize;
        let flags = self.u8()?;
        self.chars(count, flags & 1 != 0, out)
    }

    /// A `ShortXLUnicodeString`: an 8-bit length, flags, then the characters.
    pub fn short_unicode_string(&mut self, out: &mut String) -> Result<()> {
        let count = self.u8()? as usize;
        let flags = self.u8()?;
        self.chars(count, flags & 1 != 0, out)
    }

    /// An `XLUnicodeRichExtendedString` (a shared string): rich-text runs and phonetic data skipped.
    pub fn rich_string(&mut self, out: &mut String) -> Result<()> {
        let count = self.u16()? as usize;
        let flags = self.u8()?;
        let runs = if flags & 0x08 != 0 { self.u16()? as usize } else { 0 };
        let ext = if flags & 0x04 != 0 { self.u32()? as usize } else { 0 };
        self.chars(count, flags & 1 != 0, out)?;
        self.skip(runs * 4)?;
        self.skip(ext)
    }
}

pub(super) fn u16_of(b: &[u8], at: usize) -> Result<u16> {
    b.get(at..at + 2).map(|s| u16::from_le_bytes([s[0], s[1]])).ok_or_else(|| bad("a record is cut short"))
}

pub(super) fn u32_of(b: &[u8], at: usize) -> Result<u32> {
    b.get(at..at + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]])).ok_or_else(|| bad("a record is cut short"))
}

pub(super) fn f64_of(b: &[u8], at: usize) -> Result<f64> {
    b.get(at..at + 8).map(|s| f64::from_le_bytes(s.try_into().unwrap_or([0; 8]))).ok_or_else(|| bad("a record is cut short"))
}

/// An RK number: a 30-bit integer or the top 30 bits of a double, perhaps hundredths.
pub(super) fn rk(v: u32) -> f64 {
    let n = if v & 2 != 0 { f64::from((v as i32) >> 2) } else { f64::from_bits(u64::from(v & 0xFFFF_FFFC) << 32) };
    if v & 1 != 0 { n / 100.0 } else { n }
}

/// The error for a BIFF error code.
pub(super) fn error_slot(code: u8) -> Slot {
    Slot::Error(match code {
        0x00 => CellError::Null,
        0x07 => CellError::Div0,
        0x0F => CellError::Value,
        0x17 => CellError::Ref,
        0x1D => CellError::Name,
        0x24 => CellError::Num,
        0x2A => CellError::NotAvailable,
        0x2B => CellError::GettingData,
        _ => CellError::Value,
    })
}
