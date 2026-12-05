//! Turning a BIFF formula (a string of "ptg" tokens in reverse Polish order, [MS-XLS] 2.5.198) into the
//! text Excel stores in an `.xlsx`: A1 references, no leading `=`, and the `_xlfn.` prefix on functions
//! newer than Excel 2007.
//!
//! Every read is bounds-checked and the result is `None` for anything that cannot be turned into text
//! with certainty (a token this reader does not know, a damaged index, a stack that does not balance).
//! A `None` becomes a cell with no formula text; it is never a guess.

use super::codepage;
use super::functions::{self, USER_DEFINED};
use super::names::Globals;

/// A formula longer than this (in text) is not decoded: Excel itself stops at 8,192 characters.
const MAX_TEXT: usize = 1 << 20;

/// The most nested operands a formula may hold. Excel allows 64 levels of nesting.
const MAX_STACK: usize = 4096;

/// Where a formula sits, which relative references (`ptgRefN`) and local names need.
#[derive(Clone, Copy)]
pub(super) struct Place {
    pub row: u32,
    pub col: u16,
    /// The sheet the formula is on (an index into the workbook's sheets), or `None` for a defined name.
    pub sheet: Option<usize>,
}

/// Decodes `rgce` (the tokens) with `extra` (the array constants and other data that follow them).
pub(super) fn decode(g: &Globals, rgce: &[u8], extra: &[u8], place: Place) -> Option<String> {
    let mut d = Decoder { g, rgce, extra, at: 0, extra_at: 0, place, stack: Vec::new(), size: 0 };
    d.run()
}

/// If the formula is a single `ptgExp` (a member of a shared or array formula, or a data table), the
/// row and column of the cell that holds the formula's definition.
pub(super) fn exp_target(rgce: &[u8]) -> Option<(u32, u16)> {
    if rgce.len() == 5 && rgce[0] == 0x01 {
        Some((u32::from(u16::from_le_bytes([rgce[1], rgce[2]])), u16::from_le_bytes([rgce[3], rgce[4]])))
    } else {
        None
    }
}

struct Decoder<'a> {
    g: &'a Globals,
    rgce: &'a [u8],
    extra: &'a [u8],
    at: usize,
    extra_at: usize,
    place: Place,
    stack: Vec<String>,
    /// Bytes of text held on the stack, so a crafted formula cannot grow without bound.
    size: usize,
}

fn le16(b: &[u8]) -> u16 {
    u16::from_le_bytes([b[0], b[1]])
}

impl<'a> Decoder<'a> {
    fn take(&mut self, n: usize) -> Option<&'a [u8]> {
        let s = self.rgce.get(self.at..self.at.checked_add(n)?)?;
        self.at += n;
        Some(s)
    }

    fn take_extra(&mut self, n: usize) -> Option<&'a [u8]> {
        let s = self.extra.get(self.extra_at..self.extra_at.checked_add(n)?)?;
        self.extra_at += n;
        Some(s)
    }

    fn push(&mut self, text: String) -> Option<()> {
        self.size += text.len();
        if self.size > MAX_TEXT || self.stack.len() >= MAX_STACK {
            return None;
        }
        self.stack.push(text);
        Some(())
    }

    fn pop(&mut self) -> Option<String> {
        self.stack.pop()
    }

    fn pop_n(&mut self, n: usize) -> Option<Vec<String>> {
        let at = self.stack.len().checked_sub(n)?;
        Some(self.stack.split_off(at))
    }

    fn run(&mut self) -> Option<String> {
        while self.at < self.rgce.len() {
            let id = *self.take(1)?.first()?;
            if id & 0x80 != 0 {
                return None;
            }
            // The two high bits of a reference token say what class of value it wants; the text does not change.
            let id = if id < 0x20 { id } else { 0x20 | (id & 0x1F) };
            match id {
                0x03..=0x0E => {
                    let b = self.pop()?;
                    let a = self.pop()?;
                    let op = ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>"][usize::from(id - 0x03)];
                    self.push(format!("{a}{op}{b}"))?;
                }
                0x0F => {
                    let b = self.pop()?;
                    let a = self.pop()?;
                    self.push(format!("{a} {b}"))?;
                }
                0x10 => {
                    let b = self.pop()?;
                    let a = self.pop()?;
                    self.push(format!("{a},{b}"))?;
                }
                0x11 => {
                    let b = self.pop()?;
                    let a = self.pop()?;
                    self.push(format!("{a}:{b}"))?;
                }
                0x12 => {
                    let a = self.pop()?;
                    self.push(format!("+{a}"))?;
                }
                0x13 => {
                    let a = self.pop()?;
                    self.push(format!("-{a}"))?;
                }
                0x14 => {
                    let a = self.pop()?;
                    self.push(format!("{a}%"))?;
                }
                0x15 => {
                    let a = self.pop()?;
                    self.push(format!("({a})"))?;
                }
                0x16 => self.push(String::new())?,
                0x17 => {
                    let text = if self.g.biff5 {
                        // BIFF5: a length and one-byte characters, no flags.
                        let count = usize::from(self.take(1)?[0]);
                        let raw = self.take(count)?;
                        let mut s = String::new();
                        codepage::decode(self.g.codepage, raw, &mut s);
                        s
                    } else {
                        let head = self.take(2)?;
                        let (count, wide) = (usize::from(head[0]), head[1] & 1 != 0);
                        read_chars(self.take(count * if wide { 2 } else { 1 })?, wide)
                    };
                    self.push(quote_text(&text))?;
                }
                0x19 => self.attr()?,
                0x1C => {
                    let e = error_text(self.take(1)?[0])?;
                    self.push(e.to_string())?;
                }
                0x1D => {
                    let b = self.take(1)?[0] != 0;
                    self.push(if b { "TRUE" } else { "FALSE" }.to_string())?;
                }
                0x1E => {
                    let n = le16(self.take(2)?);
                    self.push(n.to_string())?;
                }
                0x1F => {
                    let n = f64::from_le_bytes(self.take(8)?.try_into().ok()?);
                    self.push(number_text(n)?)?;
                }
                0x20 => {
                    self.take(7)?;
                    let text = self.array_constant()?;
                    self.push(text)?;
                }
                0x21 => {
                    let n = le16(self.take(2)?);
                    let f = functions::by_number(n).filter(|f| f.0 != USER_DEFINED)?;
                    let count = usize::from(functions::fixed_args(f)?);
                    let args = self.pop_n(count)?;
                    self.push(format!("{}({})", f.1, args.join(",")))?;
                }
                0x22 => {
                    let head = self.take(3)?;
                    let count = usize::from(head[0] & 0x7F);
                    let n = le16(&head[1..]);
                    if n & 0x8000 != 0 {
                        return None; // a command, not a function
                    }
                    let mut args = self.pop_n(count)?;
                    if n == USER_DEFINED {
                        if args.is_empty() {
                            return None;
                        }
                        let name = future_name(&args.remove(0));
                        self.push(format!("{name}({})", args.join(",")))?;
                    } else {
                        let f = functions::by_number(n)?;
                        self.push(format!("{}({})", f.1, args.join(",")))?;
                    }
                }
                0x23 => {
                    let index = if self.g.biff5 {
                        let b = self.take(14)?;
                        usize::from(le16(b))
                    } else {
                        let b = self.take(4)?;
                        u32::from_le_bytes([b[0], b[1], b[2], b[3]]) as usize
                    };
                    let text = self.g.name_text(index, self.place.sheet)?;
                    self.push(text)?;
                }
                0x24 => {
                    let (row, col) = self.read_ref(false)?;
                    self.push(cell_text(u32::from(row), col))?;
                }
                0x25 => {
                    let (r1, r2, c1, c2) = self.read_area(false)?;
                    self.push(self.area(r1, r2, c1, c2))?;
                }
                0x26 => {
                    // The cached areas of a reference subexpression; the tokens that compute it follow.
                    if self.g.biff5 {
                        return None;
                    }
                    self.take(6)?;
                    let count = usize::from(le16(self.take_extra(2)?));
                    self.take_extra(count.checked_mul(8)?)?;
                }
                0x27 | 0x28 => {
                    self.take(6)?;
                }
                0x29 => {
                    self.take(2)?;
                }
                0x2A => {
                    self.take(if self.g.biff5 { 3 } else { 4 })?;
                    self.push("#REF!".into())?;
                }
                0x2B => {
                    self.take(if self.g.biff5 { 6 } else { 8 })?;
                    self.push("#REF!".into())?;
                }
                0x2C => {
                    let (row, col) = self.read_ref(true)?;
                    let text = self.relative_cell(row, col);
                    self.push(text)?;
                }
                0x2D => {
                    let (r1, r2, c1, c2) = self.read_area(true)?;
                    let text = self.relative_area(r1, r2, c1, c2);
                    self.push(text)?;
                }
                0x39 => {
                    if self.g.biff5 {
                        return None;
                    }
                    let b = self.take(6)?;
                    let index = u32::from_le_bytes([b[2], b[3], b[4], b[5]]) as usize;
                    let text = self.g.extern_name_text(usize::from(le16(b)), index)?;
                    self.push(text)?;
                }
                0x3A => {
                    let prefix = self.read_sheet_prefix()?;
                    let (row, col) = self.read_ref(false)?;
                    self.push(format!("{prefix}{}", cell_text(u32::from(row), col)))?;
                }
                0x3B => {
                    let prefix = self.read_sheet_prefix()?;
                    let (r1, r2, c1, c2) = self.read_area(false)?;
                    self.push(format!("{prefix}{}", self.area(r1, r2, c1, c2)))?;
                }
                0x3C => {
                    let prefix = self.read_sheet_prefix()?;
                    self.take(if self.g.biff5 { 3 } else { 4 })?;
                    self.push(format!("{prefix}#REF!"))?;
                }
                0x3D => {
                    let prefix = self.read_sheet_prefix()?;
                    self.take(if self.g.biff5 { 6 } else { 8 })?;
                    self.push(format!("{prefix}#REF!"))?;
                }
                _ => return None,
            }
        }
        if self.stack.len() == 1 { self.pop() } else { None }
    }

    /// A cell reference operand as a row and a column word (the top two bits of the column word say
    /// whether the row and column are relative). BIFF8 keeps the flags with the column, BIFF5 with the
    /// row; a relative row of a shared formula is a signed offset.
    fn read_ref(&mut self, offsets: bool) -> Option<(u16, u16)> {
        if self.g.biff5 {
            let b = self.take(3)?;
            return Some((biff5_row(le16(b), offsets), u16::from(b[2]) | (le16(b) & 0xC000)));
        }
        let b = self.take(4)?;
        Some((le16(b), le16(&b[2..])))
    }

    /// An area operand: first and last row, first and last column word.
    fn read_area(&mut self, offsets: bool) -> Option<(u16, u16, u16, u16)> {
        if self.g.biff5 {
            let b = self.take(6)?;
            let (w1, w2) = (le16(b), le16(&b[2..]));
            return Some((
                biff5_row(w1, offsets),
                biff5_row(w2, offsets),
                u16::from(b[4]) | (w1 & 0xC000),
                u16::from(b[5]) | (w2 & 0xC000),
            ));
        }
        let b = self.take(8)?;
        Some((le16(b), le16(&b[2..]), le16(&b[4..]), le16(&b[6..])))
    }

    /// The sheet a 3-D reference points into, with its `!`.
    fn read_sheet_prefix(&mut self) -> Option<String> {
        if self.g.biff5 {
            let b = self.take(14)?;
            // A negative index is a reference into this workbook, with the sheets numbered from 0.
            return self.g.sheet_prefix_biff5(le16(b) as i16, usize::from(le16(&b[10..])), usize::from(le16(&b[12..])));
        }
        let b = self.take(2)?;
        self.g.sheet_prefix(usize::from(le16(b)))
    }

    fn area(&self, r1: u16, r2: u16, c1: u16, c2: u16) -> String {
        // BIFF5 sheets stop at row 16384, so "every row" is a smaller number there.
        let r2 = if self.g.biff5 && r2 == 0x3FFF { 0xFFFF } else { r2 };
        area_text(r1, r2, c1, c2)
    }

    fn attr(&mut self) -> Option<()> {
        let b = self.take(3)?;
        let (flags, data) = (b[0], le16(&b[1..]));
        match flags {
            // Volatile marker, IF and GOTO jumps, spaces: none of them change the text.
            0x01 | 0x02 | 0x08 | 0x40 | 0x41 => Some(()),
            0x04 => {
                self.take((usize::from(data) + 1) * 2)?;
                Some(())
            }
            0x10 => {
                let a = self.pop()?;
                self.push(format!("SUM({a})"))
            }
            _ => None,
        }
    }

    /// A reference whose parts may be offsets from the formula's own cell (a shared formula).
    fn relative_cell(&self, row: u16, col: u16) -> String {
        let (row_rel, col_rel) = (col & 0x8000 != 0, col & 0x4000 != 0);
        let r = if row_rel { (self.place.row as i64 + i64::from(row as i16)).rem_euclid(0x1_0000) as u32 } else { u32::from(row) };
        let c =
            if col_rel { (i64::from(self.place.col) + i64::from((col & 0xFF) as u8 as i8)).rem_euclid(0x100) as u16 } else { col & 0x3FFF };
        cell_text(r, (col & 0xC000) | c)
    }

    fn relative_area(&self, r1: u16, r2: u16, c1: u16, c2: u16) -> String {
        let one = |row: u16, col: u16| {
            let (row_rel, col_rel) = (col & 0x8000 != 0, col & 0x4000 != 0);
            let r = if row_rel { (self.place.row as i64 + i64::from(row as i16)).rem_euclid(0x1_0000) as u16 } else { row };
            let c = if col_rel {
                (i64::from(self.place.col) + i64::from((col & 0xFF) as u8 as i8)).rem_euclid(0x100) as u16
            } else {
                col & 0x3FFF
            };
            (r, (col & 0xC000) | c)
        };
        let (ra, ca) = one(r1, c1);
        let (rb, cb) = one(r2, c2);
        area_text(ra, rb, ca, cb)
    }

    /// An array constant's values, read from the data after the tokens, as `{1,2;3,4}`.
    fn array_constant(&mut self) -> Option<String> {
        let head = self.take_extra(3)?;
        // BIFF8 stores the counts less one; Excel 5.0 stores them as they are (0 columns means 256).
        let (cols, rows) = if self.g.biff5 {
            (if head[0] == 0 { 256 } else { usize::from(head[0]) }, usize::from(le16(&head[1..])))
        } else {
            (usize::from(head[0]) + 1, usize::from(le16(&head[1..])) + 1)
        };
        // Every value takes at least one byte of data, so the counts cannot outrun the data.
        if rows.checked_mul(cols)? > self.extra.len() - self.extra_at.min(self.extra.len()) {
            return None;
        }
        let mut out = String::from("{");
        for r in 0..rows {
            if r > 0 {
                out.push(';');
            }
            for c in 0..cols {
                if c > 0 {
                    out.push(',');
                }
                let kind = self.take_extra(1)?[0];
                match kind {
                    0x00 => {
                        self.take_extra(8)?;
                    }
                    0x01 => {
                        let n = f64::from_le_bytes(self.take_extra(8)?.try_into().ok()?);
                        out.push_str(&number_text(n)?);
                    }
                    0x02 => {
                        let text = if self.g.biff5 {
                            let n = usize::from(self.take_extra(1)?[0]);
                            let mut s = String::new();
                            codepage::decode(self.g.codepage, self.take_extra(n)?, &mut s);
                            s
                        } else {
                            let head = self.take_extra(3)?;
                            let (count, wide) = (usize::from(le16(head)), head[2] & 1 != 0);
                            read_chars(self.take_extra(count.checked_mul(if wide { 2 } else { 1 })?)?, wide)
                        };
                        out.push_str(&quote_text(&text));
                    }
                    0x04 => {
                        let b = self.take_extra(8)?[0] != 0;
                        out.push_str(if b { "TRUE" } else { "FALSE" });
                    }
                    0x10 => {
                        let e = error_text(self.take_extra(8)?[0])?;
                        out.push_str(e);
                    }
                    _ => return None,
                }
            }
        }
        out.push('}');
        Some(out)
    }
}

/// A BIFF5 row word: 14 bits of row, or of signed offset in a shared formula (the flags are above them).
fn biff5_row(word: u16, offset: bool) -> u16 {
    if offset && word & 0x8000 != 0 { (((word & 0x3FFF) << 2) as i16 >> 2) as u16 } else { word & 0x3FFF }
}

/// The characters of `raw`, one byte (Latin-1) or two (UTF-16) each.
fn read_chars(raw: &[u8], wide: bool) -> String {
    if wide {
        char::decode_utf16(raw.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes(*c))).map(|c| c.unwrap_or('\u{FFFD}')).collect()
    } else {
        raw.iter().map(|&b| char::from(b)).collect()
    }
}

/// A text constant as it is written in a formula: in double quotes, quotes doubled.
fn quote_text(text: &str) -> String {
    format!("\"{}\"", text.replace('"', "\"\""))
}

fn error_text(code: u8) -> Option<&'static str> {
    Some(match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => return None,
    })
}

/// A number the way Excel stores it in an `.xlsx` formula: the shortest digits that read back the same,
/// never with an exponent (`0.00000015`, `100000000000000000000`).
fn number_text(n: f64) -> Option<String> {
    if !n.is_finite() {
        return None;
    }
    Some(format!("{n}"))
}

/// `A1`, with `$` for the parts that do not move. `col` carries the relative flags in its top two bits.
fn cell_text(row: u32, col: u16) -> String {
    let mut s = String::new();
    push_col(&mut s, col);
    if col & 0x8000 == 0 {
        s.push('$');
    }
    s.push_str(&(row + 1).to_string());
    s
}

fn push_col(s: &mut String, col: u16) {
    if col & 0x4000 == 0 {
        s.push('$');
    }
    s.push_str(&crate::cell::col_name(col & 0x3FFF));
}

/// `A1:B2`, or `A:B` for whole columns and `1:2` for whole rows. Flags are in the top bits of each column.
fn area_text(r1: u16, r2: u16, c1: u16, c2: u16) -> String {
    let (first, last) = (u32::from(r1), u32::from(r2));
    if first == 0 && last == 0xFFFF {
        let mut s = String::new();
        push_col(&mut s, c1);
        s.push(':');
        push_col(&mut s, c2);
        return s;
    }
    if c1 & 0x3FFF == 0 && c2 & 0x3FFF == 0xFF {
        let row = |r: u32, col: u16| format!("{}{}", if col & 0x8000 == 0 { "$" } else { "" }, r + 1);
        return format!("{}:{}", row(first, c1), row(last, c2));
    }
    format!("{}:{}", cell_text(first, c1), cell_text(last, c2))
}

/// A function name from an add-in or "future function" token: the `_xlfn.` Excel adds to functions
/// newer than 2007 is kept, and removed from functions that an `.xlsx` stores without it.
fn future_name(raw: &str) -> String {
    let bare = raw.strip_prefix("_xlfn.").unwrap_or(raw);
    if crate::formula::is_future_function(bare) { format!("_xlfn.{bare}") } else { bare.to_string() }
}

/// A sheet name as it appears before a `!`, in single quotes when it needs them.
pub(super) fn quote_sheet(name: &str) -> String {
    if sheet_needs_quotes(name) { format!("'{}'", name.replace('\'', "''")) } else { name.to_string() }
}

fn sheet_needs_quotes(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else { return true };
    if first.is_ascii_digit() || !(first.is_alphabetic() || first == '_' || first == '\\') {
        return true;
    }
    if name.chars().any(|c| !(c.is_alphanumeric() || c == '_' || c == '.')) {
        return true;
    }
    looks_like_reference(name)
}

/// `A1`, `XFD1048576`, `R1C1`, `R`, `C`: names Excel would read as references.
fn looks_like_reference(name: &str) -> bool {
    let upper = name.to_ascii_uppercase();
    if upper == "R" || upper == "C" {
        return true;
    }
    let letters = upper.bytes().take_while(u8::is_ascii_alphabetic).count();
    let rest = &upper[letters..];
    if (1..=3).contains(&letters) && !rest.is_empty() && rest.bytes().all(|b| b.is_ascii_digit()) {
        return true;
    }
    // R1C1 style: R<digits>C<digits>, either part optional.
    let b = upper.as_bytes();
    if b[0] == b'R' {
        let mut i = 1;
        while i < b.len() && b[i].is_ascii_digit() {
            i += 1;
        }
        if i == b.len() {
            return i > 1;
        }
        if b[i] == b'C' {
            let mut j = i + 1;
            while j < b.len() && b[j].is_ascii_digit() {
                j += 1;
            }
            return j == b.len();
        }
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;

    fn decode_plain(rgce: &[u8], extra: &[u8]) -> Option<String> {
        decode(&Globals::default(), rgce, extra, Place { row: 0, col: 0, sheet: None })
    }

    fn num(n: u16) -> Vec<u8> {
        let mut v = vec![0x1E];
        v.extend(n.to_le_bytes());
        v
    }

    #[test]
    fn operators_and_functions() {
        // 1+2*3 is 1 2 3 * +, and (1+2)*3 is 1 2 + paren 3 *.
        let t = [num(1), num(2), num(3), vec![0x05, 0x03]].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("1+2*3"));
        let t = [num(1), num(2), vec![0x03, 0x15], num(3), vec![0x05]].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("(1+2)*3"));
        // SUM(1,2) as ptgFuncVar, and ABS(-1) as ptgFunc.
        let t = [num(1), num(2), vec![0x22, 2, 4, 0]].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("SUM(1,2)"));
        let t = [num(1), vec![0x13, 0x21, 24, 0]].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("ABS(-1)"));
        // IF(1,,2): a missing argument is empty.
        let t = [num(1), vec![0x16], num(2), vec![0x22, 3, 1, 0]].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("IF(1,,2)"));
    }

    #[test]
    fn text_numbers_and_errors() {
        let mut t = vec![0x17, 3, 0, b'a', b'"', b'b'];
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("\"a\"\"b\""));
        t = vec![0x1F];
        t.extend(0.25f64.to_le_bytes());
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("0.25"));
        assert_eq!(decode_plain(&[0x1C, 0x2A], &[]).as_deref(), Some("#N/A"));
        assert_eq!(decode_plain(&[0x1D, 1], &[]).as_deref(), Some("TRUE"));
        assert_eq!(number_text(1e20).as_deref(), Some("100000000000000000000"));
        assert_eq!(number_text(1.5e-7).as_deref(), Some("0.00000015"));
    }

    #[test]
    fn references() {
        // A1 relative, $B$2 absolute.
        let t = [vec![0x24], 0u16.to_le_bytes().to_vec(), 0xC000u16.to_le_bytes().to_vec()].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("A1"));
        let t = [vec![0x24], 1u16.to_le_bytes().to_vec(), 1u16.to_le_bytes().to_vec()].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("$B$2"));
        // A1:B2 and the whole column A:A.
        let t = [vec![0x25], [0u16, 1, 0xC000, 0xC001].iter().flat_map(|v| v.to_le_bytes()).collect()].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("A1:B2"));
        let t = [vec![0x25], [0u16, 0xFFFF, 0xC000, 0xC000].iter().flat_map(|v| v.to_le_bytes()).collect()].concat();
        assert_eq!(decode_plain(&t, &[]).as_deref(), Some("A:A"));
    }

    #[test]
    fn relative_references_move_with_the_cell() {
        // ptgRefN, row offset +1, column offset -1, both relative, at C3 (row 2, col 2): B4.
        let t = [vec![0x2C], 1u16.to_le_bytes().to_vec(), (0xC000u16 | 0xFF).to_le_bytes().to_vec()].concat();
        let g = Globals::default();
        let got = decode(&g, &t, &[], Place { row: 2, col: 2, sheet: None });
        assert_eq!(got.as_deref(), Some("B4"));
    }

    #[test]
    fn array_constants() {
        // {1,"x";TRUE,#N/A}
        let mut extra = vec![1u8, 1, 0];
        extra.push(1);
        extra.extend(1f64.to_le_bytes());
        extra.extend([2, 1, 0, 0, b'x']);
        extra.extend([4, 1, 0, 0, 0, 0, 0, 0, 0]);
        extra.extend([0x10, 0x2A, 0, 0, 0, 0, 0, 0, 0]);
        let t = [vec![0x20], vec![0; 7]].concat();
        assert_eq!(decode_plain(&t, &extra).as_deref(), Some("{1,\"x\";TRUE,#N/A}"));
        // A crafted size with no data behind it is refused, not allocated.
        assert_eq!(decode_plain(&t, &[255, 255, 255]), None);
    }

    #[test]
    fn nonsense_is_none() {
        assert_eq!(decode_plain(&[0x03], &[]), None); // an operator with nothing to work on
        assert_eq!(decode_plain(&[0x24, 0], &[]), None); // a cut-short token
        assert_eq!(decode_plain(&[0xFF], &[]), None);
        assert_eq!(decode_plain(&[], &[]), None);
        assert_eq!(decode_plain(&[0x1E, 1, 0, 0x1E, 1, 0], &[]), None); // two results
        assert_eq!(decode_plain(&[0x21, 0xFF, 0x7F], &[]), None); // a function that does not exist
    }

    #[test]
    fn sheet_names_are_quoted_when_needed() {
        assert_eq!(quote_sheet("Sheet1"), "Sheet1");
        assert_eq!(quote_sheet("My Sheet"), "'My Sheet'");
        assert_eq!(quote_sheet("O'Brien"), "'O''Brien'");
        assert_eq!(quote_sheet("2024"), "'2024'");
        assert_eq!(quote_sheet("A1"), "'A1'");
        assert_eq!(quote_sheet("R1C1"), "'R1C1'");
        assert_eq!(quote_sheet("Data_2024"), "Data_2024");
    }
}
