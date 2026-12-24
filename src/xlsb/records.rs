//! The record layer of a binary part: a run of `id, length, body` records, read from anything that reads.

use std::io::Read;

use crate::error::{Error, Result};

/// The most a record body may hold. The format's own records are a few kilobytes (a formula is at most
/// 8,224 bytes, a string 32,767 characters); this is generous, and keeps a crafted length from asking
/// for a huge buffer.
const MAX_RECORD: usize = 1 << 24;
const CHUNK: usize = 1 << 18;

pub(super) fn bad(why: impl std::fmt::Display) -> Error {
    Error::Unsupported(format!("not a readable .xlsb file: {why}"))
}

/// Reads records one at a time, holding only a window of the part.
pub(super) struct Records<R> {
    src: R,
    /// The window: `buf[start..end]` is read but not yet handed out; past `end` is room to read into.
    buf: Vec<u8>,
    start: usize,
    end: usize,
    eof: bool,
    /// How much to read in next: small at first (a small part never pays for a big window), doubling
    /// up to `CHUNK`.
    grow: usize,
}

/// Less room than this at the end of the window, and the unread bytes move to the front first.
const MIN_ROOM: usize = 1 << 16;

impl<R: Read> Records<R> {
    pub fn new(src: R) -> Self {
        Records { src, buf: Vec::new(), start: 0, end: 0, eof: false, grow: 16 << 10 }
    }

    /// Makes sure `n` unread bytes are in the window; false if the part ends first. The buffer is
    /// zeroed only when it grows, and unread bytes move only when the room behind them runs low.
    fn ensure(&mut self, n: usize) -> Result<bool> {
        while self.end - self.start < n {
            if self.eof {
                return Ok(false);
            }
            let want = n - (self.end - self.start);
            if self.buf.len() - self.end < want.max(MIN_ROOM.min(self.grow)) {
                if self.start > 0 {
                    self.buf.copy_within(self.start..self.end, 0);
                    self.end -= self.start;
                    self.start = 0;
                }
                let room = self.end + want.max(self.grow);
                if self.buf.len() < room {
                    self.buf.resize(room, 0);
                }
                self.grow = (self.grow * 2).min(CHUNK);
            }
            let got = self.src.read(&mut self.buf[self.end..]).map_err(|e| Error::Zip(format!("a sheet could not be inflated: {e}")))?;
            self.end += got;
            if got == 0 {
                self.eof = true;
            }
        }
        Ok(true)
    }

    /// The next record: its id and body. `None` at the end of the part.
    pub fn next(&mut self) -> Result<Option<(u32, &[u8])>> {
        if !self.ensure(1)? {
            return Ok(None);
        }
        // The id: one byte, or two when the first has its high bit set; 7 bits of each. Positions are
        // counted from `start`, because `ensure` may move the window (and `start` with it).
        let mut off = 0usize;
        let b0 = self.buf[self.start];
        off += 1;
        let mut id = u32::from(b0 & 0x7F);
        if b0 & 0x80 != 0 {
            if !self.ensure(off + 1)? {
                return Err(bad("a record is cut short"));
            }
            id |= u32::from(self.buf[self.start + off] & 0x7F) << 7;
            off += 1;
        }
        // The length: up to four bytes of 7 bits each.
        let mut len = 0usize;
        for i in 0..4 {
            if !self.ensure(off + 1)? {
                return Err(bad("a record is cut short"));
            }
            let b = self.buf[self.start + off];
            off += 1;
            len |= usize::from(b & 0x7F) << (7 * i);
            if b & 0x80 == 0 {
                break;
            }
        }
        if len > MAX_RECORD {
            return Err(bad("a record is too big"));
        }
        if !self.ensure(off + len)? {
            return Err(bad("a record is cut short"));
        }
        let begin = self.start + off;
        self.start = begin + len;
        Ok(Some((id, &self.buf[begin..begin + len])))
    }
}

/// A cursor over one record's body. Every read is checked against what is left.
pub(super) struct Body<'a> {
    b: &'a [u8],
    at: usize,
}

impl<'a> Body<'a> {
    pub fn new(b: &'a [u8]) -> Self {
        Body { b, at: 0 }
    }

    pub fn left(&self) -> usize {
        self.b.len() - self.at
    }

    pub fn take(&mut self, n: usize) -> Result<&'a [u8]> {
        let s = self
            .b
            .get(self.at..self.at.checked_add(n).ok_or_else(|| bad("a record is cut short"))?)
            .ok_or_else(|| bad("a record is cut short"))?;
        self.at += n;
        Ok(s)
    }

    pub fn skip(&mut self, n: usize) -> Result<()> {
        self.take(n).map(|_| ())
    }

    pub fn u8(&mut self) -> Result<u8> {
        Ok(self.take(1)?[0])
    }

    pub fn u16(&mut self) -> Result<u16> {
        let s = self.take(2)?;
        Ok(u16::from_le_bytes([s[0], s[1]]))
    }

    pub fn u32(&mut self) -> Result<u32> {
        let s = self.take(4)?;
        Ok(u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }

    pub fn f64(&mut self) -> Result<f64> {
        let s = self.take(8)?;
        Ok(f64::from_le_bytes(s.try_into().unwrap_or([0; 8])))
    }

    /// An `XLWideString`: a 32-bit character count, then that many UTF-16 characters, appended to `out`.
    /// The count is checked against the bytes left, so a crafted one cannot ask for more than is there.
    pub fn wide_string(&mut self, out: &mut String) -> Result<()> {
        let n = self.u32()? as usize;
        self.utf16(n, out)
    }

    /// `n` UTF-16 characters, appended to `out`.
    pub fn utf16(&mut self, n: usize, out: &mut String) -> Result<()> {
        let bytes = self.take(n.checked_mul(2).ok_or_else(|| bad("a string is cut short"))?).map_err(|_| bad("a string is cut short"))?;
        out.extend(
            char::decode_utf16(bytes.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes([c[0], c[1]]))).map(|c| c.unwrap_or('\u{FFFD}')),
        );
        Ok(())
    }

    /// An `XLNullableWideString`: as `wide_string`, but a count of `0xFFFFFFFF` means "none".
    pub fn nullable_string(&mut self) -> Result<Option<String>> {
        let n = self.u32()?;
        if n == u32::MAX {
            return Ok(None);
        }
        let mut s = String::new();
        self.utf16(n as usize, &mut s)?;
        Ok(Some(s))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_one_and_two_byte_ids_and_lengths() {
        // id 2, length 1; id 145 (0x91 0x01), length 0; id 1, length 130 (0x82 0x01).
        let mut data = vec![2, 1, 7, 0x91, 0x01, 0, 1, 0x82, 0x01];
        data.extend(std::iter::repeat_n(9u8, 130));
        let mut r = Records::new(data.as_slice());
        assert_eq!(r.next().unwrap(), Some((2, [7u8].as_slice())));
        assert_eq!(r.next().unwrap(), Some((145, [].as_slice())));
        let (id, body) = r.next().unwrap().unwrap();
        assert_eq!((id, body.len()), (1, 130));
        assert!(r.next().unwrap().is_none());
    }

    /// Hands out a few bytes a read, so record headers land across window refills.
    struct Trickle<'a>(&'a [u8]);

    impl Read for Trickle<'_> {
        fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
            let n = self.0.len().min(out.len()).min(3);
            out[..n].copy_from_slice(&self.0[..n]);
            self.0 = &self.0[n..];
            Ok(n)
        }
    }

    #[test]
    fn headers_split_across_refills_are_read_right() {
        // Records with two-byte ids and lengths, so headers straddle the 3-byte reads.
        let mut data = Vec::new();
        for k in 0..2000u32 {
            data.extend([0x80 | (k % 128) as u8, 0x01, 0x82, 0x01]); // id 128 + k % 128, length 130
            data.extend(std::iter::repeat_n((k % 251) as u8, 130));
        }
        let mut r = Records::new(Trickle(&data));
        for k in 0..2000u32 {
            let (id, body) = r.next().unwrap().unwrap();
            assert_eq!((id, body.len(), body[0]), (128 + k % 128, 130, (k % 251) as u8), "record {k}");
        }
        assert!(r.next().unwrap().is_none());
    }

    #[test]
    fn crafted_lengths_are_errors_not_allocations() {
        // A record claiming 0x0FFFFFFF bytes.
        let data = [2u8, 0xFF, 0xFF, 0xFF, 0x7F, 1, 2, 3];
        assert!(Records::new(data.as_slice()).next().is_err());
        // A record cut short.
        assert!(Records::new([2u8, 5, 1].as_slice()).next().is_err());
        // A string longer than its record.
        let mut b = Body::new(&[0xFF, 0xFF, 0xFF, 0x7F, 0, 0]);
        assert!(b.wide_string(&mut String::new()).is_err());
    }
}
