//! Reading Excel 97–2003 workbooks (`.xls`, BIFF8). The file is a compound file holding one `Workbook`
//! stream of records: the workbook globals (shared strings, number formats, cell styles, sheet list)
//! and then each sheet's cells. A workbook is read whole when it is opened (an `.xls` is at most a few
//! megabytes), and its rows are then handed out through the same [`Rows`](crate::Rows) and
//! [`Range`](crate::Range) as an `.xlsx`.

pub(crate) mod cfb;
pub(crate) mod xml2003;

use std::collections::HashMap;

use crate::cell::Area;
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::package::{SheetInfo, SheetKind, Visibility};
use crate::read::{RawCell, SharedStrings, Slot, Styles};

pub(crate) use cfb::is_compound;

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const CONTINUE: u16 = 0x003C;
const FILEPASS: u16 = 0x002F;
const DATEMODE: u16 = 0x0022;
const FORMAT: u16 = 0x041E;
const XF: u16 = 0x00E0;
const BOUNDSHEET: u16 = 0x0085;
const SST: u16 = 0x00FC;
const NUMBER: u16 = 0x0203;
const RK: u16 = 0x027E;
const MULRK: u16 = 0x00BD;
const LABELSST: u16 = 0x00FD;
const LABEL: u16 = 0x0204;
const RSTRING: u16 = 0x00D6;
const BOOLERR: u16 = 0x0205;
const FORMULA: u16 = 0x0006;
const STRING: u16 = 0x0207;
const MERGEDCELLS: u16 = 0x00E5;

/// One row of an `.xls` sheet: its cells in column order.
pub(crate) struct XlsRow {
    pub index: u32,
    pub cells: Vec<RawCell>,
}

/// Every sheet's rows, with the text of cells that do not use the shared string table.
#[derive(Default)]
pub(crate) struct XlsSheets {
    pub rows: Vec<Vec<XlsRow>>,
    /// Each sheet's merged areas.
    pub merges: Vec<Vec<Area>>,
    pub text: String,
    /// Formula text, for the formats that have it (`.ods`); cells point into it.
    pub formulas: String,
}

/// What opening an `.xls` gives the [`Workbook`](crate::Workbook).
pub(crate) struct XlsBook {
    pub sheets: Vec<SheetInfo>,
    pub data: XlsSheets,
    pub strings: SharedStrings,
    pub styles: Styles,
    pub date1904: bool,
}

fn bad(why: impl std::fmt::Display) -> Error {
    Error::Unsupported(format!("not a readable .xls file: {why}"))
}

/// True when this compound file is a password-protected `.xlsx` rather than a workbook.
pub(crate) fn is_encrypted_package(bytes: &[u8]) -> bool {
    cfb::Compound::open(bytes).ok().and_then(|cf| cf.root_stream("EncryptedPackage").ok().flatten()).is_some()
}

/// What a compound file turned out to hold.
pub(crate) enum Opened {
    /// An `.xls` workbook.
    Book(XlsBook),
    /// A password-protected `.xlsx`, decrypted to its zip package.
    #[cfg_attr(not(feature = "encryption"), allow(dead_code))]
    Package(Vec<u8>),
}

/// Reads a whole `.xls`, or takes the zip package out of a password-protected `.xlsx`. With the
/// `encryption` feature, a locked file is opened with `password` (and Excel's default password);
/// without it, a locked file is [`Error::Encrypted`].
pub(crate) fn open(bytes: &[u8], password: Option<&str>) -> Result<Opened> {
    #[cfg(not(feature = "encryption"))]
    let _ = password;
    let cf = cfb::Compound::open(bytes)?;
    let stream = match cf.root_stream("Workbook")? {
        Some(s) => s,
        #[cfg(feature = "encryption")]
        None if crate::crypto::is_encrypted_package(&cf) => return crate::crypto::open_package(&cf, password).map(Opened::Package),
        #[cfg(not(feature = "encryption"))]
        None if cf.root_stream("EncryptedPackage")?.is_some() => return Err(Error::Encrypted),
        None if cf.root_stream("Book")?.is_some() => {
            return Err(Error::Unsupported("Excel 5.0/95 workbooks (BIFF5) are not supported; save it as .xlsx".into()));
        }
        None => return Err(bad("there is no Workbook stream")),
    };
    match parse(&stream) {
        #[cfg(feature = "encryption")]
        Err(Error::Encrypted) => parse(&crate::crypto::open_stream(&stream, password)?).map(Opened::Book),
        other => other.map(Opened::Book),
    }
}

/// One record, with the CONTINUE records that carry on from it.
struct Record<'a> {
    kind: u16,
    parts: Vec<&'a [u8]>,
}

/// Reads the record at `at`, returning it and where the next one starts.
fn record_at(stream: &[u8], at: usize) -> Option<(Record<'_>, usize)> {
    let head = stream.get(at..at + 4)?;
    let kind = u16::from_le_bytes([head[0], head[1]]);
    let len = u16::from_le_bytes([head[2], head[3]]) as usize;
    let body = stream.get(at + 4..at + 4 + len)?;
    let mut parts = vec![body];
    let mut next = at + 4 + len;
    while let Some(h) = stream.get(next..next + 4) {
        if u16::from_le_bytes([h[0], h[1]]) != CONTINUE {
            break;
        }
        let l = u16::from_le_bytes([h[2], h[3]]) as usize;
        let Some(b) = stream.get(next + 4..next + 4 + l) else { break };
        parts.push(b);
        next += 4 + l;
    }
    Some((Record { kind, parts }, next))
}

/// A cursor over a record and its CONTINUE parts. Where text is cut by a CONTINUE, the next part starts
/// with a byte saying whether the rest of the characters are one byte or two.
struct Cursor<'a, 'r> {
    parts: &'r [&'a [u8]],
    part: usize,
    pos: usize,
}

impl<'a, 'r> Cursor<'a, 'r> {
    fn new(parts: &'r [&'a [u8]]) -> Self {
        Cursor { parts, part: 0, pos: 0 }
    }

    fn current(&mut self) -> Option<&'a [u8]> {
        while self.part < self.parts.len() && self.pos >= self.parts[self.part].len() {
            self.part += 1;
            self.pos = 0;
        }
        self.parts.get(self.part).copied()
    }

    fn u8(&mut self) -> Result<u8> {
        let p = self.current().ok_or_else(|| bad("a record is cut short"))?;
        let b = p[self.pos];
        self.pos += 1;
        Ok(b)
    }

    fn u16(&mut self) -> Result<u16> {
        Ok(u16::from_le_bytes([self.u8()?, self.u8()?]))
    }

    fn u32(&mut self) -> Result<u32> {
        Ok(u32::from_le_bytes([self.u8()?, self.u8()?, self.u8()?, self.u8()?]))
    }

    fn skip(&mut self, mut n: usize) -> Result<()> {
        while n > 0 {
            let p = self.current().ok_or_else(|| bad("a record is cut short"))?;
            let take = n.min(p.len() - self.pos);
            self.pos += take;
            n -= take;
        }
        Ok(())
    }

    /// `count` characters, one or two bytes each, into `out`.
    fn chars(&mut self, count: usize, mut wide: bool, out: &mut String) -> Result<()> {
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
    fn unicode_string(&mut self, out: &mut String) -> Result<()> {
        let count = self.u16()? as usize;
        let flags = self.u8()?;
        self.chars(count, flags & 1 != 0, out)
    }

    /// An `XLUnicodeRichExtendedString` (a shared string): rich-text runs and phonetic data skipped.
    fn rich_string(&mut self, out: &mut String) -> Result<()> {
        let count = self.u16()? as usize;
        let flags = self.u8()?;
        let runs = if flags & 0x08 != 0 { self.u16()? as usize } else { 0 };
        let ext = if flags & 0x04 != 0 { self.u32()? as usize } else { 0 };
        self.chars(count, flags & 1 != 0, out)?;
        self.skip(runs * 4)?;
        self.skip(ext)
    }
}

fn u16_of(b: &[u8], at: usize) -> Result<u16> {
    b.get(at..at + 2).map(|s| u16::from_le_bytes([s[0], s[1]])).ok_or_else(|| bad("a record is cut short"))
}

fn u32_of(b: &[u8], at: usize) -> Result<u32> {
    b.get(at..at + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]])).ok_or_else(|| bad("a record is cut short"))
}

fn f64_of(b: &[u8], at: usize) -> Result<f64> {
    b.get(at..at + 8).map(|s| f64::from_le_bytes(s.try_into().unwrap_or([0; 8]))).ok_or_else(|| bad("a record is cut short"))
}

/// An RK number: a 30-bit integer or the top 30 bits of a double, perhaps hundredths.
fn rk(v: u32) -> f64 {
    let n = if v & 2 != 0 { f64::from((v as i32) >> 2) } else { f64::from_bits(u64::from(v & 0xFFFF_FFFC) << 32) };
    if v & 1 != 0 { n / 100.0 } else { n }
}

/// The error for a BIFF error code.
fn error_slot(code: u8) -> Slot {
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

struct Bound {
    name: String,
    offset: usize,
    visibility: Visibility,
    kind: SheetKind,
}

fn parse(stream: &[u8]) -> Result<XlsBook> {
    let (first, _) = record_at(stream, 0).ok_or_else(|| bad("the Workbook stream is empty"))?;
    if first.kind != BOF || u16_of(first.parts[0], 0)? != 0x0600 {
        return Err(Error::Unsupported("only Excel 97–2003 workbooks (BIFF8) can be read; save it as .xlsx".into()));
    }

    // The globals: everything up to the first EOF.
    let mut strings = SharedStrings::default();
    let mut custom: HashMap<u32, String> = HashMap::new();
    let mut xf_formats: Vec<u32> = Vec::new();
    let mut bound: Vec<Bound> = Vec::new();
    let mut date1904 = false;
    let mut at = 0;
    while let Some((rec, next)) = record_at(stream, at) {
        at = next;
        let body = rec.parts[0];
        match rec.kind {
            EOF => break,
            FILEPASS => return Err(Error::Encrypted),
            DATEMODE => date1904 = u16_of(body, 0)? == 1,
            FORMAT => {
                let mut c = Cursor::new(&rec.parts);
                let id = u32::from(c.u16()?);
                let mut code = String::new();
                c.unicode_string(&mut code)?;
                custom.insert(id, code);
            }
            XF => xf_formats.push(u32::from(u16_of(body, 2)?)),
            BOUNDSHEET => {
                let offset = u32_of(body, 0)? as usize;
                let state = body.get(4).copied().unwrap_or(0) & 3;
                let kind = body.get(5).copied().unwrap_or(0);
                let mut c = Cursor::new(&rec.parts);
                c.skip(6)?;
                let count = c.u8()? as usize;
                let flags = c.u8()?;
                let mut name = String::new();
                c.chars(count, flags & 1 != 0, &mut name)?;
                let visibility = match state {
                    0 => Visibility::Visible,
                    1 => Visibility::Hidden,
                    _ => Visibility::VeryHidden,
                };
                let kind = match kind {
                    0 => SheetKind::Worksheet,
                    1 => SheetKind::Macro,
                    2 => SheetKind::Chart,
                    _ => SheetKind::Module,
                };
                bound.push(Bound { name, offset, visibility, kind });
            }
            SST => {
                let mut c = Cursor::new(&rec.parts);
                c.skip(4)?;
                let unique = c.u32()? as usize;
                let mut s = String::new();
                for _ in 0..unique {
                    s.clear();
                    if c.rich_string(&mut s).is_err() {
                        break;
                    }
                    strings.push(&s);
                }
            }
            _ => {}
        }
    }
    let styles = Styles::from_formats(&custom, xf_formats);

    let mut data = XlsSheets::default();
    let mut sheets = Vec::with_capacity(bound.len());
    for (i, b) in bound.into_iter().enumerate() {
        let mut merges = Vec::new();
        let rows =
            if b.kind == SheetKind::Worksheet { read_sheet(stream, b.offset, &styles, &mut data.text, &mut merges)? } else { Vec::new() };
        data.rows.push(rows);
        data.merges.push(merges);
        sheets.push(SheetInfo { name: b.name, visibility: b.visibility, kind: b.kind, part: format!("xls:{i}") });
    }
    Ok(XlsBook { sheets, data, strings, styles, date1904 })
}

fn read_sheet(stream: &[u8], start: usize, styles: &Styles, text: &mut String, merges: &mut Vec<Area>) -> Result<Vec<XlsRow>> {
    let mut found: Vec<(u32, RawCell)> = Vec::new();
    let number = |n: f64, style: u32| if styles.is_date(style) { Slot::Date(n) } else { Slot::Number(n) };
    let push = |found: &mut Vec<(u32, RawCell)>, row: u16, col: u16, style: u16, slot: Slot| {
        found.push((u32::from(row), RawCell { col, slot, style: u32::from(style), formula: None }));
    };
    // A formula whose result is text: the text follows in a STRING record.
    let mut pending_text: Option<usize> = None;

    let mut at = start;
    let mut depth = 0;
    while let Some((rec, next)) = record_at(stream, at) {
        at = next;
        let b = rec.parts[0];
        match rec.kind {
            BOF => depth += 1,
            EOF => {
                depth -= 1;
                if depth <= 0 {
                    break;
                }
            }
            // Cell records inside a nested sub-stream (the cached values of an embedded chart) are not cells.
            NUMBER | RK | MULRK | LABELSST | LABEL | RSTRING | BOOLERR | FORMULA | STRING if depth > 1 => {}
            NUMBER => {
                let style = u16_of(b, 4)?;
                push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, style, number(f64_of(b, 6)?, u32::from(style)));
            }
            RK => {
                let style = u16_of(b, 4)?;
                push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, style, number(rk(u32_of(b, 6)?), u32::from(style)));
            }
            MULRK => {
                let row = u16_of(b, 0)?;
                let first = u16_of(b, 2)?;
                let n = b.len().saturating_sub(6) / 6;
                for i in 0..n {
                    let style = u16_of(b, 4 + i * 6)?;
                    let value = rk(u32_of(b, 6 + i * 6)?);
                    let Some(col) = u16::try_from(i).ok().and_then(|i| first.checked_add(i)) else { break };
                    push(&mut found, row, col, style, number(value, u32::from(style)));
                }
            }
            LABELSST => push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, u16_of(b, 4)?, Slot::Shared(u32_of(b, 6)?)),
            LABEL | RSTRING => {
                let mut c = Cursor::new(&rec.parts);
                c.skip(6)?;
                let start = text.len();
                c.unicode_string(text)?;
                let slot = Slot::Inline(start as u32, (text.len() - start) as u32);
                push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, u16_of(b, 4)?, slot);
            }
            BOOLERR => {
                let value = b.get(6).copied().unwrap_or(0);
                let slot = if b.get(7).copied().unwrap_or(0) == 1 { error_slot(value) } else { Slot::Bool(value != 0) };
                push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, u16_of(b, 4)?, slot);
            }
            FORMULA => {
                let (row, col, style) = (u16_of(b, 0)?, u16_of(b, 2)?, u16_of(b, 4)?);
                let result = b.get(6..14).ok_or_else(|| bad("a formula record is cut short"))?;
                let slot = if result[6] == 0xFF && result[7] == 0xFF {
                    match result[0] {
                        0 => {
                            pending_text = Some(found.len());
                            Slot::Inline(text.len() as u32, 0)
                        }
                        1 => Slot::Bool(result[2] != 0),
                        2 => error_slot(result[2]),
                        _ => Slot::Inline(text.len() as u32, 0),
                    }
                } else {
                    number(f64_of(b, 6)?, u32::from(style))
                };
                push(&mut found, row, col, style, slot);
            }
            STRING => {
                if let Some(i) = pending_text.take() {
                    let mut c = Cursor::new(&rec.parts);
                    let start = text.len();
                    c.unicode_string(text)?;
                    found[i].1.slot = Slot::Inline(start as u32, (text.len() - start) as u32);
                }
            }
            MERGEDCELLS => {
                let count = usize::from(u16_of(b, 0)?);
                for i in 0..count {
                    let at = 2 + i * 8;
                    let (r0, r1, c0, c1) = (u16_of(b, at)?, u16_of(b, at + 2)?, u16_of(b, at + 4)?, u16_of(b, at + 6)?);
                    merges.push(Area::new(u32::from(r0), c0, u32::from(r1), c1));
                }
            }
            _ => {}
        }
    }

    // Cells come in row blocks, nearly always in order; make sure, and let a later cell in the same
    // place win, as Excel does.
    found.sort_by_key(|(row, cell)| (*row, cell.col));
    let mut rows: Vec<XlsRow> = Vec::new();
    for (row, cell) in found {
        match rows.last_mut() {
            Some(last) if last.index == row => match last.cells.last_mut() {
                Some(prev) if prev.col == cell.col => *prev = cell,
                _ => last.cells.push(cell),
            },
            _ => rows.push(XlsRow { index: row, cells: vec![cell] }),
        }
    }
    Ok(rows)
}
