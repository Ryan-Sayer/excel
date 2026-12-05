//! Turning a binary formula (a run of tokens, as in a cell's `Rgce`) into the text Excel shows, without
//! the leading `=`. A formula that uses something not handled here (array constants, table references,
//! add-in functions, references into other workbooks) is an error, and the cell simply has no formula text.

use std::fmt::Write;

use super::records::bad;
use super::{Ctx, ftab};
use crate::error::Result;

const MAX_ROW: u32 = 1_048_575;
const MAX_COL: u32 = 16_383;

fn col_letters(col: u32, out: &mut String) {
    let mut letters = [0u8; 4];
    let mut n = col + 1;
    let mut i = letters.len();
    while n > 0 {
        i -= 1;
        letters[i] = b'A' + ((n - 1) % 26) as u8;
        n = (n - 1) / 26;
    }
    out.push_str(std::str::from_utf8(&letters[i..]).unwrap_or(""));
}

/// A reader over the token bytes.
struct Tokens<'a> {
    b: &'a [u8],
    at: usize,
}

impl Tokens<'_> {
    fn take(&mut self, n: usize) -> Result<&[u8]> {
        let s = self.b.get(self.at..self.at + n).ok_or_else(|| bad("a formula is cut short"))?;
        self.at += n;
        Ok(s)
    }

    fn u8(&mut self) -> Result<u8> {
        Ok(self.take(1)?[0])
    }

    fn u16(&mut self) -> Result<u16> {
        let s = self.take(2)?;
        Ok(u16::from_le_bytes([s[0], s[1]]))
    }

    fn u32(&mut self) -> Result<u32> {
        let s = self.take(4)?;
        Ok(u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }
}

/// Where relative references (in shared formulas) are counted from.
#[derive(Clone, Copy)]
struct Origin {
    row: u32,
    col: u16,
}

/// One end of a reference: its row, and its column with the two "relative" flags.
fn cell_text(row: u32, colf: u16, rel: Option<Origin>, out: &mut String) {
    let col_rel = colf & 0x4000 != 0;
    let row_rel = colf & 0x8000 != 0;
    let mut col = u32::from(colf & 0x3FFF);
    let mut row = row;
    if let Some(o) = rel {
        if col_rel {
            // A 14-bit signed offset.
            let off = if col & 0x2000 != 0 { col as i32 - 0x4000 } else { col as i32 };
            col = (i32::from(o.col) + off).rem_euclid(0x4000) as u32;
        }
        if row_rel {
            row = (i64::from(o.row) + i64::from(row as i32)).rem_euclid(i64::from(MAX_ROW) + 1) as u32;
        }
    }
    if !col_rel {
        out.push('$');
    }
    col_letters(col, out);
    if !row_rel {
        out.push('$');
    }
    let _ = write!(out, "{}", u64::from(row) + 1);
}

fn area_text(r0: u32, r1: u32, c0: u16, c1: u16, rel: Option<Origin>, out: &mut String) {
    let whole_cols = r0 == 0 && r1 == MAX_ROW && rel.is_none();
    let whole_rows = u32::from(c0 & 0x3FFF) == 0 && u32::from(c1 & 0x3FFF) == MAX_COL && rel.is_none();
    let flag = |c: u16, out: &mut String| {
        if c & 0x4000 == 0 {
            out.push('$');
        }
    };
    if whole_cols && !whole_rows {
        flag(c0, out);
        col_letters(u32::from(c0 & 0x3FFF), out);
        out.push(':');
        flag(c1, out);
        col_letters(u32::from(c1 & 0x3FFF), out);
    } else if whole_rows && !whole_cols {
        let abs = |c: u16| if c & 0x8000 == 0 { "$" } else { "" };
        let _ = write!(out, "{}{}:{}{}", abs(c0), u64::from(r0) + 1, abs(c1), u64::from(r1) + 1);
    } else {
        cell_text(r0, c0, rel, out);
        out.push(':');
        cell_text(r1, c1, rel, out);
    }
}

fn sheet_prefix(ctx: &Ctx, ixti: u16, out: &mut String) -> Result<()> {
    let &(sup, first, last) = ctx.xti.get(usize::from(ixti)).ok_or_else(|| bad("a formula points at a missing sheet list"))?;
    if !ctx.sups.get(sup as usize).copied().unwrap_or(false) {
        return Err(bad("a formula points into another workbook"));
    }
    let name =
        |i: i32| usize::try_from(i).ok().and_then(|i| ctx.sheet_names.get(i)).ok_or_else(|| bad("a formula points at a missing sheet"));
    let put = |n: &str, out: &mut String| {
        let plain = !n.is_empty()
            && !n.starts_with(|c: char| c.is_ascii_digit())
            && n.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.')
            && !looks_like_cell(n);
        if plain {
            out.push_str(n);
        } else {
            out.push('\'');
            out.push_str(&n.replace('\'', "''"));
            out.push('\'');
        }
    };
    if first == last {
        put(name(first)?, out);
    } else {
        // A 3-D reference over several sheets is one quoted name: 'A:B'.
        let both = format!("{}:{}", name(first)?, name(last)?);
        out.push('\'');
        out.push_str(&both.replace('\'', "''"));
        out.push('\'');
    }
    out.push('!');
    Ok(())
}

/// Names like `A1` or `R1C1` need quoting as sheet names.
fn looks_like_cell(n: &str) -> bool {
    let letters = n.chars().take_while(char::is_ascii_alphabetic).count();
    letters > 0 && letters <= 3 && n.len() > letters && n[letters..].chars().all(|c| c.is_ascii_digit())
}

fn pop(stack: &mut Vec<String>) -> Result<String> {
    stack.pop().ok_or_else(|| bad("a formula is out of step"))
}

/// Appends the text of the formula `rgce` (with its extra data `rgcb`) for the cell at `row`, `col`.
pub(super) fn decode(ctx: &Ctx, rgce: &[u8], rgcb: &[u8], row: u32, col: u16, out: &mut String) -> Result<()> {
    let _ = rgcb;
    let origin = Origin { row, col };
    let mut t = Tokens { b: rgce, at: 0 };
    let mut stack: Vec<String> = Vec::new();
    // Guards a crafted formula that pushes without end.
    let mut steps = 0usize;
    while t.at < rgce.len() {
        steps += 1;
        if steps > 1 << 16 {
            return Err(bad("a formula is too long"));
        }
        let ptg = t.u8()?;
        let base = if ptg >= 0x20 { (ptg & 0x1F) | 0x20 } else { ptg };
        match base {
            0x03..=0x0F => {
                let b = pop(&mut stack)?;
                let a = pop(&mut stack)?;
                let op = match base {
                    0x03 => "+",
                    0x04 => "-",
                    0x05 => "*",
                    0x06 => "/",
                    0x07 => "^",
                    0x08 => "&",
                    0x09 => "<",
                    0x0A => "<=",
                    0x0B => "=",
                    0x0C => ">=",
                    0x0D => ">",
                    0x0E => "<>",
                    _ => " ",
                };
                stack.push(format!("{a}{op}{b}"));
            }
            0x10 | 0x11 => {
                let b = pop(&mut stack)?;
                let a = pop(&mut stack)?;
                stack.push(format!("{a}{}{b}", if base == 0x10 { "," } else { ":" }));
            }
            0x12 => {
                let a = pop(&mut stack)?;
                stack.push(format!("+{a}"));
            }
            0x13 => {
                let a = pop(&mut stack)?;
                stack.push(format!("-{a}"));
            }
            0x14 => {
                let a = pop(&mut stack)?;
                stack.push(format!("{a}%"));
            }
            0x15 => {
                let a = pop(&mut stack)?;
                stack.push(format!("({a})"));
            }
            0x16 => stack.push(String::new()),
            0x17 => {
                let n = usize::from(t.u16()?);
                let bytes = t.take(n * 2)?;
                let s: String = char::decode_utf16(bytes.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes([c[0], c[1]])))
                    .map(|c| c.unwrap_or('\u{FFFD}'))
                    .collect();
                stack.push(format!("\"{}\"", s.replace('"', "\"\"")));
            }
            0x19 => {
                let kind = t.u8()?;
                let data = t.u16()?;
                match kind {
                    0x10 => {
                        let a = pop(&mut stack)?;
                        stack.push(format!("SUM({a})"));
                    }
                    // CHOOSE lists its jump offsets after the header.
                    0x04 => {
                        t.take((usize::from(data) + 1) * 2)?;
                    }
                    // Jumps, spacing and the like say nothing about the text.
                    _ => {}
                }
            }
            0x1C => {
                let e = super::sheet::error_of(t.u8()?);
                stack.push(e.as_str().to_string());
            }
            0x1D => stack.push(if t.u8()? != 0 { "TRUE" } else { "FALSE" }.to_string()),
            0x1E => stack.push(t.u16()?.to_string()),
            0x1F => {
                let s = t.take(8)?;
                let n = f64::from_le_bytes(s.try_into().unwrap_or([0; 8]));
                stack.push(crate::Value::Number(n).to_text());
            }
            0x21 | 0x22 => {
                let (id, n) = if base == 0x21 {
                    let id = t.u16()?;
                    (id, ftab::fixed_args(id).ok_or_else(|| bad("a function whose argument count is unknown"))?)
                } else {
                    let n = usize::from(t.u8()? & 0x7F);
                    (t.u16()? & 0x7FFF, n)
                };
                if stack.len() < n {
                    return Err(bad("a formula is out of step"));
                }
                let args = stack.split_off(stack.len() - n);
                if id == 0xFF {
                    // A function Excel keeps as a name (newer ones, spelled `_xlfn.NAME`): the name comes first.
                    let (name, rest) = args.split_first().ok_or_else(|| bad("a function with no name"))?;
                    stack.push(format!("{name}({})", rest.join(",")));
                } else {
                    let name = ftab::name(id).ok_or_else(|| bad("a function this reader does not know"))?;
                    stack.push(format!("{name}({})", args.join(",")));
                }
            }
            0x23 => {
                let i = t.u32()? as usize;
                let name = i.checked_sub(1).and_then(|i| ctx.names.get(i)).ok_or_else(|| bad("a formula uses a missing name"))?;
                stack.push(name.clone());
            }
            0x24 | 0x2C => {
                let (r, c) = (t.u32()?, t.u16()?);
                let mut s = String::new();
                cell_text(r, c, (base == 0x2C).then_some(origin), &mut s);
                stack.push(s);
            }
            0x25 | 0x2D => {
                let (r0, r1, c0, c1) = (t.u32()?, t.u32()?, t.u16()?, t.u16()?);
                let mut s = String::new();
                area_text(r0, r1, c0, c1, (base == 0x2D).then_some(origin), &mut s);
                stack.push(s);
            }
            // Memory hints for Excel's calculation: the tokens that follow are the formula.
            0x26 | 0x28 => {
                t.take(6)?;
            }
            0x27 => {
                t.take(7)?;
            }
            0x29 => {
                t.take(2)?;
            }
            0x2A => {
                t.take(6)?;
                stack.push("#REF!".into());
            }
            0x2B => {
                t.take(12)?;
                stack.push("#REF!".into());
            }
            0x39 => {
                let ixti = usize::from(t.u16()?);
                if !ctx.xti.get(ixti).is_some_and(|x| ctx.sups.get(x.0 as usize) == Some(&true)) {
                    return Err(bad("a name in another workbook"));
                }
                let i = t.u32()? as usize;
                let name = i.checked_sub(1).and_then(|i| ctx.names.get(i)).ok_or_else(|| bad("a formula uses a missing name"))?;
                stack.push(name.clone());
            }
            0x3A | 0x3B => {
                let ixti = t.u16()?;
                let mut s = String::new();
                sheet_prefix(ctx, ixti, &mut s)?;
                if base == 0x3A {
                    let (r, c) = (t.u32()?, t.u16()?);
                    cell_text(r, c, None, &mut s);
                } else {
                    let (r0, r1, c0, c1) = (t.u32()?, t.u32()?, t.u16()?, t.u16()?);
                    area_text(r0, r1, c0, c1, None, &mut s);
                }
                stack.push(s);
            }
            0x3C | 0x3D => {
                t.take(if base == 0x3C { 8 } else { 14 })?;
                stack.push("#REF!".into());
            }
            _ => return Err(bad("a formula token this reader does not handle")),
        }
    }
    if stack.len() != 1 {
        return Err(bad("a formula is out of step"));
    }
    out.push_str(&stack[0]);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn text(rgce: &[u8], row: u32, col: u16) -> Result<String> {
        let mut out = String::new();
        decode(&Ctx::default(), rgce, &[], row, col, &mut out).map(|()| out)
    }

    #[test]
    fn spells_references_numbers_and_operators() {
        // $B$2:C3 + 1.5
        let mut t = vec![0x25];
        t.extend(1u32.to_le_bytes());
        t.extend(2u32.to_le_bytes());
        t.extend([1, 0, 2, 0xC0]);
        t.extend([0x1F]);
        t.extend(1.5f64.to_le_bytes());
        t.push(0x03);
        assert_eq!(text(&t, 0, 0).unwrap(), "$B$2:C3+1.5");
        // Whole columns and rows, and a reference at the very last row and column.
        let mut cols = vec![0x25];
        cols.extend(0u32.to_le_bytes());
        cols.extend(1_048_575u32.to_le_bytes());
        cols.extend([0, 0xC0, 1, 0xC0]);
        assert_eq!(text(&cols, 0, 0).unwrap(), "A:B");
        let mut last = vec![0x24];
        last.extend(u32::MAX.to_le_bytes());
        last.extend([0xFF, 0x3F]);
        assert_eq!(text(&last, 0, 0).unwrap(), "$XFD$4294967296");
    }

    #[test]
    fn nonsense_is_an_error_never_a_panic() {
        for bytes in [
            &[][..],
            &[0x03],
            &[0x17, 0xFF, 0xFF],
            &[0x1F, 1],
            &[0x22, 5, 4, 0],
            &[0x19, 0x04, 0xFF, 0xFF],
            &[0x39, 0, 0, 1, 0, 0, 0],
            &[0x7A, 9],
        ] {
            assert!(text(bytes, 0, 0).is_err(), "{bytes:02x?}");
        }
        // Every prefix of a real formula.
        let real = [0x44, 0, 0, 0, 0, 0, 0xC0, 0x1E, 5, 0, 0x0D, 0x19, 0x02, 0x0D, 0, 0x17, 3, 0, 0x62, 0, 0x69, 0, 0x67, 0, 0x42, 3, 1, 0];
        for n in 0..real.len() {
            let _ = text(&real[..n], 7, 3);
        }
    }
}
