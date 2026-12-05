//! Formulas between OpenFormula (what an `.ods` stores: `of:=SUM([.A1:.B2];[Sheet2.C3])`) and the A1
//! text Excel shows (`SUM(A1:B2,Sheet2!C3)`). Only the common forms are converted; anything else is
//! passed through as written.

use crate::cell::{MAX_COL, MAX_ROW};
use crate::error::{Error, Result};

/// Whether a byte can continue a name or a number.
fn word_byte(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.' || b >= 0x80
}

/// One end of a reference: a cell, a whole column or a whole row, with its `$` marks.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Part {
    Cell { col_abs: bool, col: u16, row_abs: bool, row: u32 },
    Col { abs: bool, col: u16 },
    Row { abs: bool, row: u32 },
}

impl Part {
    fn push(&self, out: &mut String) {
        let dollar = |out: &mut String, abs: bool| {
            if abs {
                out.push('$');
            }
        };
        match *self {
            Part::Cell { col_abs, col, row_abs, row } => {
                dollar(out, col_abs);
                out.push_str(&crate::cell::col_name(col));
                dollar(out, row_abs);
                out.push_str(&(row + 1).to_string());
            }
            Part::Col { abs, col } => {
                dollar(out, abs);
                out.push_str(&crate::cell::col_name(col));
            }
            Part::Row { abs, row } => {
                dollar(out, abs);
                out.push_str(&(row + 1).to_string());
            }
        }
    }

    fn same_kind(&self, other: &Part) -> bool {
        std::mem::discriminant(self) == std::mem::discriminant(other)
    }
}

/// Reads one reference end from the start of `s`; returns it and how many bytes it took.
fn parse_part(s: &[u8]) -> Option<(Part, usize)> {
    let mut i = 0;
    let col_abs = s.first() == Some(&b'$');
    if col_abs {
        i += 1;
    }
    let letters = i;
    let mut col: u32 = 0;
    while i < s.len() && s[i].is_ascii_alphabetic() {
        col = col.checked_mul(26)? + u32::from(s[i].to_ascii_uppercase() - b'A' + 1);
        i += 1;
        if i - letters > 3 {
            return None;
        }
    }
    let n_letters = i - letters;
    let row_abs = s.get(i) == Some(&b'$');
    let digits_at = i + usize::from(row_abs);
    let mut j = digits_at;
    while j < s.len() && s[j].is_ascii_digit() {
        j += 1;
    }
    let n_digits = j - digits_at;
    if n_digits > 7 {
        return None;
    }
    let row = std::str::from_utf8(&s[digits_at..j]).ok().and_then(|d| d.parse::<u32>().ok());
    match (n_letters, n_digits) {
        (l, d) if l > 0 && d > 0 => {
            let row = row?;
            if row == 0 || row - 1 > MAX_ROW || col - 1 > u32::from(MAX_COL) {
                return None;
            }
            Some((Part::Cell { col_abs, col: (col - 1) as u16, row_abs, row: row - 1 }, j))
        }
        (l, 0) if l > 0 && !row_abs => {
            if col - 1 > u32::from(MAX_COL) {
                return None;
            }
            Some((Part::Col { abs: col_abs, col: (col - 1) as u16 }, i))
        }
        (0, d) if d > 0 && !row_abs => {
            // For a row, the `$` was read as the column's.
            let row = row?;
            if row == 0 || row - 1 > MAX_ROW {
                return None;
            }
            Some((Part::Row { abs: col_abs, row: row - 1 }, j))
        }
        _ => None,
    }
}

/// Reads `A1`, `A1:B2`, `A:A` or `1:1` from the start of `s`: the first end, the second if there is
/// one, and the bytes taken.
fn parse_area(s: &[u8]) -> Option<(Part, Option<Part>, usize)> {
    let (first, used) = parse_part(s)?;
    if s.get(used) == Some(&b':')
        && let Some((second, more)) = parse_part(&s[used + 1..])
        && second.same_kind(&first)
    {
        return Some((first, Some(second), used + 1 + more));
    }
    // A lone column or row is not a reference.
    matches!(first, Part::Cell { .. }).then_some((first, None, used))
}

/// Excel's spelling of a sheet name in front of `!`: quoted unless it is a plain name.
fn excel_sheet(name: &str) -> String {
    let plain = !name.is_empty()
        && name.chars().all(|c| c.is_alphanumeric() || c == '_')
        && !name.starts_with(|c: char| c.is_ascii_digit())
        && crate::cell::parse_cell_bytes(name.as_bytes()).is_none();
    if plain { name.to_string() } else { format!("'{}'", name.replace('\'', "''")) }
}

/// A sheet name as OpenFormula and `.ods` addresses spell it.
pub(crate) fn sheet_prefix(name: &str) -> String {
    of_sheet(name)
}

/// The OpenFormula spelling of a sheet name in front of `.`.
fn of_sheet(name: &str) -> String {
    let plain =
        !name.is_empty() && name.chars().all(|c| c.is_alphanumeric() || c == '_') && !name.starts_with(|c: char| c.is_ascii_digit());
    if plain { name.to_string() } else { format!("'{}'", name.replace('\'', "''")) }
}

/// Reads a quoted name starting at the quote in `s[0]`; returns the name and the bytes taken.
fn quoted(s: &str) -> Option<(String, usize)> {
    let b = s.as_bytes();
    debug_assert_eq!(b.first(), Some(&b'\''));
    let mut out = String::new();
    let mut i = 1;
    loop {
        let q = i + memchr::memchr(b'\'', &b[i..])?;
        out.push_str(&s[i..q]);
        if b.get(q + 1) == Some(&b'\'') {
            out.push('\'');
            i = q + 2;
        } else {
            return Some((out, q + 1));
        }
    }
}

/// Excel A1 formula text (with or without the `=`) to OpenFormula, without the `of:=` prefix.
///
/// Errors for what has no OpenFormula spelling here: structured table references and references into
/// other workbooks.
pub(crate) fn to_openformula(formula: &str) -> Result<String> {
    let formula = formula.trim_start();
    let formula = formula.strip_prefix('=').unwrap_or(formula);
    let b = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut i = 0;
    let mut array_depth = 0usize;
    while i < b.len() {
        match b[i] {
            b'"' => {
                let mut j = i + 1;
                loop {
                    match memchr::memchr(b'"', &b[j..]) {
                        None => j = b.len(),
                        Some(k) if b.get(j + k + 1) == Some(&b'"') => {
                            j += k + 2;
                            continue;
                        }
                        Some(k) => j += k + 1,
                    }
                    break;
                }
                out.push_str(&formula[i..j]);
                i = j;
            }
            b'\'' => {
                let Some((sheet, used)) = quoted(&formula[i..]) else {
                    out.push_str(&formula[i..]);
                    break;
                };
                let after = i + used;
                if b.get(after) == Some(&b'!')
                    && let Some((first, second, taken)) = parse_area(&b[after + 1..])
                {
                    push_reference(&mut out, &sheet, first, second);
                    i = after + 1 + taken;
                } else {
                    out.push_str(&formula[i..after]);
                    i = after;
                }
            }
            b'[' => {
                return Err(Error::Unsupported(
                    "a formula with a table (structured) reference or a reference to another workbook cannot be written to an .ods".into(),
                ));
            }
            b'{' => {
                array_depth += 1;
                out.push('{');
                i += 1;
            }
            b'}' => {
                array_depth = array_depth.saturating_sub(1);
                out.push('}');
                i += 1;
            }
            b',' => {
                out.push(';');
                i += 1;
            }
            b';' => {
                out.push(if array_depth > 0 { '|' } else { ';' });
                i += 1;
            }
            c if word_byte(c) || c == b'$' => {
                let mut end = i;
                while end < b.len() && (word_byte(b[end]) || b[end] == b'$') {
                    end += 1;
                }
                // `Sheet2!A1`
                if b.get(end) == Some(&b'!')
                    && let Some((first, second, taken)) = parse_area(&b[end + 1..])
                {
                    push_reference(&mut out, &formula[i..end], first, second);
                    i = end + 1 + taken;
                    continue;
                }
                // A plain reference: not part of a longer name, and not a function call such as LOG10(.
                let preceded = i > 0 && (word_byte(b[i - 1]) || b[i - 1] == b'!');
                if !preceded && let Some((first, second, taken)) = parse_area(&b[i..]) {
                    let next = b.get(i + taken).copied();
                    let call = next == Some(b'(');
                    if !call && !next.is_some_and(|n| word_byte(n) || n == b'$' || n == b'[') {
                        push_reference(&mut out, "", first, second);
                        i += taken;
                        continue;
                    }
                }
                let word = &formula[i..end];
                let followed_by_call = b.get(end) == Some(&b'(');
                if !followed_by_call && (word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE")) {
                    out.push_str(&word.to_ascii_uppercase());
                    out.push_str("()");
                } else {
                    out.push_str(word);
                }
                i = end;
            }
            _ => {
                let ch = formula[i..].chars().next().unwrap_or(' ');
                out.push(ch);
                i += ch.len_utf8();
            }
        }
    }
    Ok(out)
}

fn push_reference(out: &mut String, sheet: &str, first: Part, second: Option<Part>) {
    out.push('[');
    if !sheet.is_empty() {
        out.push_str(&of_sheet(sheet));
    }
    out.push('.');
    first.push(out);
    if let Some(second) = second {
        out.push_str(":.");
        second.push(out);
    }
    out.push(']');
}

/// The sheet name and cell text of one end of an OpenFormula reference: `$Sheet1.$A$1`, `.B2`,
/// `'My Sheet'.C3`.
fn split_end(p: &str) -> Option<(Option<String>, &str)> {
    let p = p.strip_prefix('$').filter(|rest| !rest.starts_with(['$', '.'])).unwrap_or(p);
    if let Some(cell) = p.strip_prefix('.') {
        return Some((None, cell));
    }
    if p.starts_with('\'') {
        let (name, used) = quoted(p)?;
        let cell = p[used..].strip_prefix('.')?;
        return Some((Some(name), cell));
    }
    let dot = p.find('.')?;
    Some((Some(p[..dot].to_string()), &p[dot + 1..]))
}

/// A reference or range as OpenFormula writes it inside `[...]` (also a named range's address), to A1
/// text. `None` when it is not one this understands.
pub(crate) fn reference_to_a1(inner: &str) -> Option<String> {
    // Split on the colon that is not inside quotes.
    let mut split = None;
    let mut quote = false;
    for (i, c) in inner.char_indices() {
        match c {
            '\'' => quote = !quote,
            ':' if !quote => {
                split = Some(i);
                break;
            }
            _ => {}
        }
    }
    let (a, b) = match split {
        Some(i) => (&inner[..i], Some(&inner[i + 1..])),
        None => (inner, None),
    };
    let (sheet_a, cell_a) = split_end(a)?;
    if cell_a == "#REF!" {
        return Some("#REF!".to_string());
    }
    if !cell_a.bytes().all(|c| c.is_ascii_alphanumeric() || c == b'$') {
        return None;
    }
    let mut out = String::new();
    let mut sheet_b = None;
    let mut cell_b = None;
    if let Some(b) = b {
        let (s, c) = split_end(b)?;
        if !c.bytes().all(|c| c.is_ascii_alphanumeric() || c == b'$') {
            return None;
        }
        sheet_b = s;
        cell_b = Some(c);
    }
    if let Some(sheet) = &sheet_a {
        out.push_str(&excel_sheet(sheet));
        if let Some(other) = sheet_b.as_ref().filter(|o| *o != sheet) {
            // A range through several sheets: Sheet1:Sheet3!A1.
            out = format!("{}:{}", excel_sheet(sheet), excel_sheet(other));
        }
        out.push('!');
    }
    out.push_str(cell_a);
    if let Some(c) = cell_b {
        out.push(':');
        out.push_str(c);
    }
    Some(out)
}

/// A sheet-qualified area such as `Data!$A$1:$B$2` as an `.ods` named range's address
/// (`$Data.$A$1:.$B$2`). `None` when the text is anything but one such area.
pub(crate) fn area_address(text: &str) -> Option<String> {
    let text = text.trim();
    let (sheet, rest) = if text.starts_with('\'') {
        let (name, used) = quoted(text)?;
        (name, text[used..].strip_prefix('!')?)
    } else {
        let (name, rest) = text.split_once('!')?;
        (name.to_string(), rest)
    };
    if sheet.is_empty() {
        return None;
    }
    let (first, second, used) = parse_area(rest.as_bytes())?;
    if used != rest.len() {
        return None;
    }
    let absolute = |p: Part| match p {
        Part::Cell { col, row, .. } => Part::Cell { col_abs: true, col, row_abs: true, row },
        Part::Col { col, .. } => Part::Col { abs: true, col },
        Part::Row { row, .. } => Part::Row { abs: true, row },
    };
    let mut out = format!("${}.", of_sheet(&sheet));
    absolute(first).push(&mut out);
    if let Some(second) = second {
        out.push_str(":.");
        absolute(second).push(&mut out);
    }
    Some(out)
}

/// An OpenFormula formula (`of:=...`, `oooc:=...`, or text with no prefix) to Excel A1 text, without
/// the `=`. A formula in another dialect (`msoxl:=...`) is given as written, minus the prefix.
pub(crate) fn from_openformula(formula: &str) -> String {
    let (dialect, text) = match formula.find(":=") {
        Some(i) if formula[..i].bytes().all(|c| c.is_ascii_alphabetic()) => (&formula[..i], &formula[i + 2..]),
        _ => ("of", formula.strip_prefix('=').unwrap_or(formula)),
    };
    if !dialect.eq_ignore_ascii_case("of") && !dialect.eq_ignore_ascii_case("oooc") {
        return text.to_string();
    }
    let b = text.as_bytes();
    let mut out = String::with_capacity(text.len());
    let mut i = 0;
    let mut array_depth = 0usize;
    while i < b.len() {
        match b[i] {
            b'"' => {
                let mut j = i + 1;
                loop {
                    match memchr::memchr(b'"', &b[j..]) {
                        None => j = b.len(),
                        Some(k) if b.get(j + k + 1) == Some(&b'"') => {
                            j += k + 2;
                            continue;
                        }
                        Some(k) => j += k + 1,
                    }
                    break;
                }
                out.push_str(&text[i..j]);
                i = j;
            }
            b'[' => {
                // The closing bracket that is not inside a quoted sheet name.
                let mut j = i + 1;
                let mut quote = false;
                while j < b.len() && (quote || b[j] != b']') {
                    if b[j] == b'\'' {
                        quote = !quote;
                    }
                    j += 1;
                }
                let inner = &text[i + 1..j.min(b.len())];
                match reference_to_a1(inner) {
                    Some(a1) => out.push_str(&a1),
                    None => out.push_str(&text[i..(j + 1).min(b.len())]),
                }
                i = (j + 1).min(b.len());
            }
            b'{' => {
                array_depth += 1;
                out.push('{');
                i += 1;
            }
            b'}' => {
                array_depth = array_depth.saturating_sub(1);
                out.push('}');
                i += 1;
            }
            b';' => {
                out.push(',');
                i += 1;
            }
            b'|' if array_depth > 0 => {
                out.push(';');
                i += 1;
            }
            c if word_byte(c) => {
                let mut end = i;
                while end < b.len() && word_byte(b[end]) {
                    end += 1;
                }
                let word = &text[i..end];
                if b.get(end) == Some(&b'(') {
                    if (word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE")) && b.get(end + 1) == Some(&b')') {
                        out.push_str(&word.to_ascii_uppercase());
                        i = end + 2;
                        continue;
                    }
                    // LibreOffice spells newer functions COM.MICROSOFT.TEXTJOIN.
                    let name = word.strip_prefix("COM.MICROSOFT.").or_else(|| word.strip_prefix("com.microsoft.")).unwrap_or(word);
                    out.push_str(name);
                } else {
                    out.push_str(word);
                }
                i = end;
            }
            _ => {
                let ch = text[i..].chars().next().unwrap_or(' ');
                out.push(ch);
                i += ch.len_utf8();
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn excel_to_openformula() {
        let of = |f: &str| to_openformula(f).unwrap();
        assert_eq!(of("=SUM(A1:B2)"), "SUM([.A1:.B2])");
        assert_eq!(of("=A1+$B$2*Sheet2!C3"), "[.A1]+[.$B$2]*[Sheet2.C3]");
        assert_eq!(of("=IF(A1>0,\"a,b\",\"c\"\"d\")"), "IF([.A1]>0;\"a,b\";\"c\"\"d\")");
        assert_eq!(of("='My Sheet'!A1:B2"), "['My Sheet'.A1:.B2]");
        assert_eq!(of("=SUM(A:A)+SUM(2:3)"), "SUM([.A:.A])+SUM([.2:.3])");
        assert_eq!(of("=LOG10(A1)"), "LOG10([.A1])");
        assert_eq!(of("=TRUE"), "TRUE()");
        assert_eq!(of("=IF(A1,TRUE(),FALSE)"), "IF([.A1];TRUE();FALSE())");
        assert_eq!(of("={1,2;3,4}"), "{1;2|3;4}");
        assert_eq!(of("=MyName*2"), "MyName*2");
        assert_eq!(of("=1.5E+3+A1"), "1.5E+3+[.A1]");
        assert!(to_openformula("=Sales[Total]").is_err());
    }

    #[test]
    fn openformula_to_excel() {
        assert_eq!(from_openformula("of:=SUM([.A1:.B2];[Sheet2.C3])"), "SUM(A1:B2,Sheet2!C3)");
        assert_eq!(from_openformula("of:=[$Sheet2.$A$1]+[.B1]"), "Sheet2!$A$1+B1");
        assert_eq!(from_openformula("of:=['My Sheet'.A1:.B2]"), "'My Sheet'!A1:B2");
        assert_eq!(from_openformula("of:=[Sheet1.A1:Sheet3.B2]"), "Sheet1:Sheet3!A1:B2");
        assert_eq!(from_openformula("of:=IF([.A1]=\"a;b\";TRUE();FALSE())"), "IF(A1=\"a;b\",TRUE,FALSE)");
        assert_eq!(from_openformula("of:={1;2|3;4}"), "{1,2;3,4}");
        assert_eq!(from_openformula("of:=COM.MICROSOFT.TEXTJOIN(\", \";TRUE();[.A1:.A3])"), "TEXTJOIN(\", \",TRUE,A1:A3)");
        assert_eq!(from_openformula("msoxl:=SUM(A1,B1)"), "SUM(A1,B1)");
        assert_eq!(from_openformula("of:=[.A:.A]"), "A:A");
        assert_eq!(from_openformula("of:=[.#REF!]+1"), "#REF!+1");
        assert_eq!(from_openformula("=1+1"), "1+1");
    }

    #[test]
    fn addresses() {
        assert_eq!(reference_to_a1("$Data.$A$1:.$B$2").as_deref(), Some("Data!$A$1:$B$2"));
        assert_eq!(reference_to_a1("$'Q1 2026'.$A$1").as_deref(), Some("'Q1 2026'!$A$1"));
        assert_eq!(reference_to_a1("not a reference"), None);
    }
}
