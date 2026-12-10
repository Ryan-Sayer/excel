//! What a formula refers to outside itself: the workbook's defined names (`NAME` records), the list of
//! sheets and workbooks that 3-D references point into (`SUPBOOK`, `EXTERNNAME` and `EXTERNSHEET`), and
//! the text of each defined name's definition.

use super::codepage;
use super::ptg::{self, Place, quote_sheet};
use super::records::{Cursor, Record, u16_of};
use crate::package::DefinedName;

pub(super) const NAME: u16 = 0x0018;
pub(super) const SUPBOOK: u16 = 0x01AE;
pub(super) const EXTERNNAME: u16 = 0x0023;
pub(super) const EXTERNSHEET: u16 = 0x0017;
pub(super) const CODEPAGE: u16 = 0x0042;

/// Where a `SUPBOOK` keeps what it refers to.
#[derive(Default, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SupKind {
    /// This workbook.
    #[default]
    Internal,
    /// Add-in functions (the Analysis ToolPak and the like, and functions newer than the file format).
    AddIn,
    /// Another workbook.
    External,
}

#[derive(Default)]
pub(crate) struct SupBook {
    kind: SupKind,
    /// Which external workbook this is, counting from 1, as `[1]` in an `.xlsx` formula.
    ordinal: usize,
    sheets: Vec<String>,
    names: Vec<String>,
}

/// One entry of the `EXTERNSHEET` table: a `SUPBOOK` and a run of its sheets.
#[derive(Clone, Copy)]
pub(crate) struct Xti {
    supbook: u16,
    first: i16,
    last: i16,
}

pub(crate) struct NameEntry {
    /// The name, with `_xlnm.` in front of Excel's own (`Print_Area`).
    name: String,
    hidden: bool,
    /// The sheet the name belongs to, if it is not workbook-wide.
    sheet: Option<usize>,
    /// Excel 5.0 only: which `EXTERNSHEET` entry names the sheet this name is local to.
    ixals: u16,
    rgce: Vec<u8>,
    extra: Vec<u8>,
}

/// What formulas and names need to know about the workbook they are in.
#[derive(Default)]
pub(crate) struct Globals {
    pub biff5: bool,
    pub codepage: u16,
    pub sheet_names: Vec<String>,
    supbooks: Vec<SupBook>,
    xti: Vec<Xti>,
    /// Excel 5.0: the sheet each `EXTERNSHEET` entry names (`None` for other kinds of entry).
    extern5: Vec<Option<String>>,
    names: Vec<NameEntry>,
}

/// Excel's own names, which are stored as a number.
fn builtin_name(code: u8) -> Option<&'static str> {
    Some(match code {
        0x00 => "Consolidate_Area",
        0x01 => "Auto_Open",
        0x02 => "Auto_Close",
        0x03 => "Extract",
        0x04 => "Database",
        0x05 => "Criteria",
        0x06 => "Print_Area",
        0x07 => "Print_Titles",
        0x08 => "Recorder",
        0x09 => "Data_Form",
        0x0A => "Auto_Activate",
        0x0B => "Auto_Deactivate",
        0x0C => "Sheet_Title",
        0x0D => "_FilterDatabase",
        _ => return None,
    })
}

impl Globals {
    /// Reads the records of the workbook globals that formulas depend on.
    pub(super) fn record(&mut self, rec: &Record<'_>) {
        match rec.kind {
            SUPBOOK if !self.biff5 => self.add_supbook(rec),
            EXTERNNAME if !self.biff5 => self.add_extern_name(rec),
            EXTERNSHEET if !self.biff5 => self.set_extern_sheets(rec),
            EXTERNSHEET => {
                // A length, then 0x03 and a sheet name of this workbook (or 0x01 0x04: this sheet).
                let b = rec.body();
                let name = (b.get(1) == Some(&3))
                    .then(|| {
                        b.get(2..2 + usize::from(b[0])).map(|n| {
                            let mut s = String::new();
                            codepage::decode(self.codepage, n, &mut s);
                            s
                        })
                    })
                    .flatten();
                self.extern5.push(name);
            }
            NAME => self.add_name(rec),
            _ => {}
        }
    }

    fn add_supbook(&mut self, rec: &Record<'_>) {
        let mut c = Cursor::new(rec.parts());
        let Ok(count) = c.u16() else { return };
        let Ok(marker) = c.u16() else { return };
        let mut book = SupBook::default();
        match marker {
            0x0401 => {}
            0x3A01 => book.kind = SupKind::AddIn,
            cch => {
                book.kind = SupKind::External;
                book.ordinal = self.supbooks.iter().filter(|b| b.kind == SupKind::External).count() + 1;
                let Ok(flags) = c.u8() else { return };
                let mut url = String::new();
                if c.chars(usize::from(cch), flags & 1 != 0, &mut url).is_err() {
                    self.supbooks.push(book);
                    return;
                }
                for _ in 0..count {
                    let mut name = String::new();
                    if c.unicode_string(&mut name).is_err() {
                        break;
                    }
                    book.sheets.push(name);
                }
            }
        }
        self.supbooks.push(book);
    }

    fn add_extern_name(&mut self, rec: &Record<'_>) {
        let Some(book) = self.supbooks.last_mut() else { return };
        let mut c = Cursor::new(rec.parts());
        let mut name = String::new();
        let read = c.skip(6).and_then(|()| c.short_unicode_string(&mut name));
        book.names.push(if read.is_ok() { name } else { String::new() });
    }

    fn set_extern_sheets(&mut self, rec: &Record<'_>) {
        let body = rec.joined();
        let Ok(count) = u16_of(&body, 0) else { return };
        // Only as many entries as the record holds, whatever count it claims.
        let table = body.get(2..).unwrap_or_default();
        self.xti = table
            .as_chunks::<6>()
            .0
            .iter()
            .take(usize::from(count))
            .map(|e| Xti {
                supbook: u16::from_le_bytes([e[0], e[1]]),
                first: i16::from_le_bytes([e[2], e[3]]),
                last: i16::from_le_bytes([e[4], e[5]]),
            })
            .collect();
    }

    fn add_name(&mut self, rec: &Record<'_>) {
        let body = rec.joined();
        let b: &[u8] = &body;
        let (Some(&grbit), Some(&cch), Ok(cce), Ok(itab)) = (b.first(), b.get(3), u16_of(b, 4), u16_of(b, 8)) else { return };
        let builtin = grbit & 0x20 != 0;
        let cch = usize::from(cch);
        let (name_bytes, after) = if self.biff5 {
            (b.get(14..14 + cch), 14 + cch)
        } else {
            let wide = b.get(14).is_some_and(|f| f & 1 != 0);
            let n = cch * if wide { 2 } else { 1 };
            (b.get(15..15 + n), 15 + n)
        };
        let Some(name_bytes) = name_bytes else { return };
        let mut name = String::new();
        if builtin {
            match name_bytes.first().copied().and_then(builtin_name) {
                Some(n) => {
                    name.push_str("_xlnm.");
                    name.push_str(n);
                }
                None => return,
            }
        } else if self.biff5 {
            codepage::decode(self.codepage, name_bytes, &mut name);
            // Excel 5.0 spells its own names out; they belong to a sheet.
            if itab != 0 && (0..=0x0D).filter_map(builtin_name).any(|n| n == name) {
                name.insert_str(0, "_xlnm.");
            }
        } else if b.get(14).is_some_and(|f| f & 1 != 0) {
            name.extend(
                char::decode_utf16(name_bytes.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes(*c))).map(|c| c.unwrap_or('\u{FFFD}')),
            );
        } else {
            name.extend(name_bytes.iter().map(|&x| char::from(x)));
        }
        let end = after.saturating_add(usize::from(cce));
        let rgce = b.get(after..end).unwrap_or_default().to_vec();
        let extra = b.get(end..).unwrap_or_default().to_vec();
        self.names.push(NameEntry {
            name,
            hidden: grbit & 0x01 != 0,
            sheet: usize::from(itab).checked_sub(1),
            ixals: u16_of(b, 6).unwrap_or(0),
            rgce,
            extra,
        });
    }

    /// The names the workbook defines, with what each refers to as formula text.
    pub(super) fn defined_names(&self) -> Vec<DefinedName> {
        self.names
            .iter()
            // Not definitions: a name that only holds a place for an undefined name a formula uses, and the
            // hidden `_xlfn.` names Excel adds to say which newer functions the file calls.
            .filter(|n| !n.rgce.is_empty() && !n.name.starts_with("_xlfn."))
            .map(|n| {
                let formula = ptg::decode(self, &n.rgce, &n.extra, Place { row: 0, col: 0, sheet: self.scope(n) });
                DefinedName { name: n.name.clone(), formula: formula.unwrap_or_default(), sheet: self.scope(n), hidden: n.hidden }
            })
            .collect()
    }

    /// The sheet a name is local to.
    fn scope(&self, n: &NameEntry) -> Option<usize> {
        if !self.biff5 || n.sheet.is_none() {
            return n.sheet;
        }
        let name = self.extern5.get(usize::from(n.ixals).checked_sub(1)?)?.as_ref()?;
        self.sheet_names.iter().position(|s| s == name)
    }

    /// A name used in a formula (`ptgName`, numbered from 1). A name local to another sheet gets that
    /// sheet in front, as Excel shows it.
    pub(super) fn name_text(&self, index: usize, here: Option<usize>) -> Option<String> {
        let entry = self.names.get(index.checked_sub(1)?)?;
        match self.scope(entry) {
            Some(s) if Some(s) != here => Some(format!("{}!{}", quote_sheet(self.sheet_names.get(s)?), entry.name)),
            _ => Some(entry.name.clone()),
        }
    }

    /// A name from a `SUPBOOK` (`ptgNameX`): an add-in function, a name in this workbook, or one in
    /// another workbook.
    pub(super) fn extern_name_text(&self, ixti: usize, index: usize) -> Option<String> {
        let book = self.supbooks.get(usize::from(self.xti.get(ixti)?.supbook))?;
        let at = index.checked_sub(1)?;
        match book.kind {
            SupKind::AddIn => book.names.get(at).cloned(),
            SupKind::Internal => self.name_text(index, None),
            SupKind::External => Some(format!("[{}]!{}", book.ordinal, book.names.get(at)?)),
        }
    }

    /// The sheets of a BIFF5 3-D reference into this workbook (`ixals` is negative), numbered from 0.
    pub(super) fn sheet_prefix_biff5(&self, ixals: i16, first: usize, last: usize) -> Option<String> {
        if ixals >= 0 {
            return None;
        }
        let (a, b) = (self.sheet_names.get(first)?, self.sheet_names.get(last)?);
        let text = if first == last { a.clone() } else { format!("{a}:{b}") };
        let needs = quote_sheet(a).starts_with('\'') || quote_sheet(b).starts_with('\'');
        Some(if needs { format!("'{}'!", text.replace('\'', "''")) } else { format!("{text}!") })
    }

    /// The `Sheet1!` or `'My sheet'!` in front of a 3-D reference (`ixti` indexes the `EXTERNSHEET`
    /// table).
    pub(super) fn sheet_prefix(&self, ixti: usize) -> Option<String> {
        let x = self.xti.get(ixti)?;
        let book = self.supbooks.get(usize::from(x.supbook))?;
        let (first, last) = (usize::try_from(x.first).ok()?, usize::try_from(x.last).ok()?);
        let sheets = match book.kind {
            SupKind::Internal => &self.sheet_names,
            SupKind::External => &book.sheets,
            SupKind::AddIn => return None,
        };
        let (a, b) = (sheets.get(first)?, sheets.get(last)?);
        let tag = if book.kind == SupKind::External { format!("[{}]", book.ordinal) } else { String::new() };
        let text = if first == last { format!("{tag}{a}") } else { format!("{tag}{a}:{b}") };
        let needs = ptg::quote_sheet(a).starts_with('\'') || ptg::quote_sheet(b).starts_with('\'');
        Some(if needs { format!("'{}'!", text.replace('\'', "''")) } else { format!("{text}!") })
    }
}
