//! Reading Excel 5.0 to 2003 workbooks (`.xls`, BIFF5 and BIFF8). The file is a compound file holding one
//! `Workbook` (or, in Excel 5.0 and 95, `Book`) stream of records: the workbook globals (shared strings,
//! number formats, cell styles, defined names, sheet list) and then each sheet's cells. A workbook is
//! read whole when it is opened (an `.xls` is at most a few megabytes), and its rows are then handed out
//! through the same [`Rows`](crate::Rows) and [`Range`](crate::Range) as an `.xlsx`.
//!
//! Formula text is not worked out when the file is opened: the cell's tokens are kept as they are and
//! turned into text only when a reader asks for formulas, so reading values costs nothing extra.

pub(crate) mod cfb;
mod codepage;
mod functions;
mod names;
mod ptg;
mod records;
pub(crate) mod xml2003;

use std::collections::HashMap;

use crate::cell::Area;
use crate::error::{Error, Result};
use crate::package::{DefinedName, SheetInfo, SheetKind, Visibility};
use crate::read::{RawCell, SharedStrings, Slot, Styles};
use names::Globals;
use records::{Cursor, Record, bad, error_slot, f64_of, record_at, rk, u16_of, u32_of};

pub(crate) use cfb::is_compound;

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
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
const SHRFMLA: u16 = 0x04BC;
const ARRAY: u16 = 0x0221;

/// One row of an `.xls` sheet: its cells in column order.
pub(crate) struct XlsRow {
    pub index: u32,
    pub cells: Vec<RawCell>,
}

/// A formula cell: where it is, and where its tokens are kept in [`XlsSheets::ptg`].
#[derive(Clone, Copy)]
pub(crate) struct FormulaRef {
    pub row: u32,
    pub col: u16,
    start: u32,
    len: u32,
}

/// A shared formula (`SHRFMLA`) or array formula (`ARRAY`): the cells it covers and where its tokens
/// are kept.
struct Shared {
    first_row: u32,
    first_col: u16,
    last_row: u32,
    last_col: u16,
    array: bool,
    start: u32,
    len: u32,
}

/// Every sheet's rows, with the text of cells that do not use the shared string table.
#[derive(Default)]
pub(crate) struct XlsSheets {
    pub rows: Vec<Vec<XlsRow>>,
    /// Each sheet's merged areas.
    pub merges: Vec<Vec<Area>>,
    pub text: String,
    /// Formula text, for the formats that store it as text (`.ods`); cells point into it.
    pub formula_text: String,
    /// Each sheet's formula cells, in cell order.
    pub formulas: Vec<Vec<FormulaRef>>,
    /// The tokens of every formula, each as `cce` (2 bytes), the tokens, and the data that follows them.
    ptg: Vec<u8>,
    shared: Vec<Vec<Shared>>,
    /// For each sheet, where a shared or array formula starts: its first cell, to its place in `shared`.
    shared_index: Vec<HashMap<(u32, u16), usize>>,
    globals: Globals,
}

impl XlsSheets {
    /// The text of a formula cell of sheet `sheet`, added to `out`. False (and `out` untouched) when
    /// the formula cannot be turned into text with certainty.
    pub fn formula_text(&self, sheet: usize, f: &FormulaRef, out: &mut String) -> bool {
        self.formula_text_inner(sheet, f).map(|t| out.push_str(&t)).is_some()
    }

    fn tokens(&self, start: u32, len: u32) -> Option<(&[u8], &[u8])> {
        let body = self.ptg.get(start as usize..start as usize + len as usize)?;
        let cce = usize::from(u16::from_le_bytes([*body.first()?, *body.get(1)?]));
        Some((body.get(2..2 + cce)?, body.get(2 + cce..)?))
    }

    fn formula_text_inner(&self, sheet: usize, f: &FormulaRef) -> Option<String> {
        let g = &self.globals;
        let (rgce, extra) = self.tokens(f.start, f.len)?;
        let Some((row, col)) = ptg::exp_target(rgce) else {
            return ptg::decode(g, rgce, extra, ptg::Place { row: f.row, col: f.col, sheet: Some(sheet) });
        };
        // A member of a shared or array formula: the definition is in its own record.
        let list = self.shared.get(sheet)?;
        let found = self
            .shared_index
            .get(sheet)?
            .get(&(row, col))
            .copied()
            .or_else(|| list.iter().position(|s| s.first_row <= row && row <= s.last_row && s.first_col <= col && col <= s.last_col))?;
        let s = &list[found];
        let covers = s.first_row <= f.row && f.row <= s.last_row && s.first_col <= f.col && f.col <= s.last_col;
        if !covers {
            return None;
        }
        let (rgce, extra) = self.tokens(s.start, s.len)?;
        if s.array {
            // An array formula is stored once, on its first cell, as in an `.xlsx`.
            if (f.row, f.col) != (s.first_row, s.first_col) {
                return None;
            }
            return ptg::decode(g, rgce, extra, ptg::Place { row: f.row, col: f.col, sheet: Some(sheet) });
        }
        ptg::decode(g, rgce, extra, ptg::Place { row: f.row, col: f.col, sheet: Some(sheet) })
    }
}

/// What opening an `.xls` gives the [`Workbook`](crate::Workbook).
pub(crate) struct XlsBook {
    pub sheets: Vec<SheetInfo>,
    pub data: XlsSheets,
    pub strings: SharedStrings,
    pub styles: Styles,
    pub date1904: bool,
    pub names: Vec<DefinedName>,
}

/// True when this compound file is a password-protected `.xlsx` rather than a workbook.
pub(crate) fn is_encrypted_package(bytes: &[u8]) -> bool {
    cfb::Compound::open(bytes).ok().and_then(|cf| cf.root_stream("EncryptedPackage").ok().flatten()).is_some()
}

/// What a compound file turned out to hold.
pub(crate) enum Opened {
    /// An `.xls` workbook.
    Book(Box<XlsBook>),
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
        // Excel 5.0 and 95 call the stream `Book`.
        None => match cf.root_stream("Book")? {
            Some(s) => s,
            None => return Err(bad("there is no Workbook stream")),
        },
    };
    match parse(&stream) {
        #[cfg(feature = "encryption")]
        Err(Error::Encrypted) => parse(&crate::crypto::open_stream(&stream, password)?).map(|b| Opened::Book(Box::new(b))),
        other => other.map(|b| Opened::Book(Box::new(b))),
    }
}

struct Bound {
    name: String,
    offset: usize,
    visibility: Visibility,
    kind: SheetKind,
}

/// A BIFF5 (Excel 5.0 and 95) string: a length, then one-byte characters in the file's code page.
fn byte_string(b: &[u8], at: usize, len16: bool, codepage: u16, out: &mut String) -> Result<()> {
    let (len, from) = if len16 {
        (usize::from(u16_of(b, at)?), at + 2)
    } else {
        (usize::from(*b.get(at).ok_or_else(|| bad("a record is cut short"))?), at + 1)
    };
    let raw = b.get(from..from + len).ok_or_else(|| bad("a string is cut short"))?;
    codepage::decode(codepage, raw, out);
    Ok(())
}

fn parse(stream: &[u8]) -> Result<XlsBook> {
    let (first, _) = record_at(stream, 0).ok_or_else(|| bad("the Workbook stream is empty"))?;
    let biff5 = match (first.kind, u16_of(first.body(), 0)?) {
        (BOF, 0x0600) => false,
        (BOF, 0x0500) => true,
        _ => {
            return Err(Error::Unsupported(
                "only Excel 5.0 to 2003 workbooks (BIFF5 and BIFF8) can be read; this one is older, so save it as .xlsx".into(),
            ));
        }
    };

    // The globals: everything up to the first EOF.
    let mut strings = SharedStrings::default();
    let mut custom: HashMap<u32, String> = HashMap::new();
    let mut xf_formats: Vec<u32> = Vec::new();
    let mut bound: Vec<Bound> = Vec::new();
    let mut date1904 = false;
    let mut globals = Globals::default();
    globals.biff5 = biff5;
    globals.codepage = 1252;
    let mut at = 0;
    while let Some((rec, next)) = record_at(stream, at) {
        at = next;
        let body = rec.body();
        match rec.kind {
            EOF => break,
            FILEPASS => return Err(Error::Encrypted),
            DATEMODE => date1904 = u16_of(body, 0)? == 1,
            names::CODEPAGE => globals.codepage = u16_of(body, 0)?,
            FORMAT => {
                let id = u32::from(u16_of(body, 0)?);
                let mut code = String::new();
                if biff5 {
                    byte_string(body, 2, false, globals.codepage, &mut code)?;
                } else {
                    let mut c = Cursor::new(rec.parts());
                    c.skip(2)?;
                    c.unicode_string(&mut code)?;
                }
                custom.insert(id, code);
            }
            XF => xf_formats.push(u32::from(u16_of(body, 2)?)),
            BOUNDSHEET => {
                let offset = u32_of(body, 0)? as usize;
                let state = body.get(4).copied().unwrap_or(0) & 3;
                let kind = body.get(5).copied().unwrap_or(0);
                let mut name = String::new();
                if biff5 {
                    byte_string(body, 6, false, globals.codepage, &mut name)?;
                } else {
                    let mut c = Cursor::new(rec.parts());
                    c.skip(6)?;
                    let count = c.u8()? as usize;
                    let flags = c.u8()?;
                    c.chars(count, flags & 1 != 0, &mut name)?;
                }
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
            SST if !biff5 => {
                let mut c = Cursor::new(rec.parts());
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
            _ => globals.record(&rec),
        }
    }
    let styles = Styles::from_formats(&custom, xf_formats);
    globals.sheet_names = bound.iter().map(|b| b.name.clone()).collect();
    let names = globals.defined_names();

    let mut data = XlsSheets::default();
    let mut sheets = Vec::with_capacity(bound.len());
    for (i, b) in bound.into_iter().enumerate() {
        let mut sheet = SheetData::default();
        if b.kind == SheetKind::Worksheet {
            read_sheet(stream, b.offset, &styles, biff5, globals.codepage, &mut data, &mut sheet)?;
        }
        data.rows.push(sheet.rows);
        data.merges.push(sheet.merges);
        data.formulas.push(sheet.formulas);
        data.shared_index.push(sheet.shared.iter().enumerate().map(|(i, s)| ((s.first_row, s.first_col), i)).collect());
        data.shared.push(sheet.shared);
        sheets.push(SheetInfo { name: b.name, visibility: b.visibility, kind: b.kind, part: format!("xls:{i}") });
    }
    data.globals = globals;
    Ok(XlsBook { sheets, data, strings, styles, date1904, names })
}

/// Collects a sheet's cells into rows as they are read. Excel writes them in order (row blocks, each
/// row's cells left to right), so they go straight into their row; a file that breaks the order is
/// sorted at the end, a later cell in the same place winning, as Excel does.
#[derive(Default)]
struct CellSink {
    rows: Vec<XlsRow>,
    /// The cells of the row being read.
    current: Vec<RawCell>,
    current_row: u32,
    /// Every cell, kept only once the order has been broken.
    loose: Option<Vec<(u32, RawCell)>>,
}

impl CellSink {
    fn push(&mut self, row: u32, cell: RawCell) {
        if let Some(loose) = self.loose.as_mut() {
            loose.push((row, cell));
            return;
        }
        if !self.current.is_empty() && row != self.current_row {
            if row < self.current_row {
                return self.go_loose(row, cell);
            }
            self.close_row();
        }
        match self.current.last_mut() {
            Some(prev) if prev.col == cell.col => *prev = cell,
            Some(prev) if prev.col > cell.col => self.go_loose(row, cell),
            _ => {
                self.current_row = row;
                self.current.push(cell);
            }
        }
    }

    /// Changes the value of the cell just read (a formula's text comes in the record after it).
    fn set_last(&mut self, row: u32, col: u16, slot: Slot) {
        let last = match self.loose.as_mut() {
            Some(loose) => loose.last_mut().filter(|(r, c)| *r == row && c.col == col).map(|(_, c)| c),
            None => self.current.last_mut().filter(|c| self.current_row == row && c.col == col),
        };
        if let Some(cell) = last {
            cell.slot = slot;
        }
    }

    fn close_row(&mut self) {
        // Exactly the room the row needs; `current` keeps its buffer for the next row.
        let cells = self.current.as_slice().to_vec();
        self.current.clear();
        self.rows.push(XlsRow { index: self.current_row, cells });
    }

    fn go_loose(&mut self, row: u32, cell: RawCell) {
        let mut loose: Vec<(u32, RawCell)> = Vec::new();
        for r in self.rows.drain(..) {
            loose.extend(r.cells.into_iter().map(|c| (r.index, c)));
        }
        loose.extend(self.current.drain(..).map(|c| (self.current_row, c)));
        loose.push((row, cell));
        self.loose = Some(loose);
    }

    fn finish(mut self) -> Vec<XlsRow> {
        let Some(mut loose) = self.loose.take() else {
            if !self.current.is_empty() {
                self.close_row();
            }
            return self.rows;
        };
        loose.sort_by_key(|(row, cell)| (*row, cell.col)); // stable: a later cell stays after an earlier one
        let mut rows: Vec<XlsRow> = Vec::new();
        for run in loose.chunk_by(|a, b| a.0 == b.0) {
            let mut cells: Vec<RawCell> = Vec::with_capacity(run.len());
            for (_, cell) in run {
                match cells.last_mut() {
                    Some(prev) if prev.col == cell.col => *prev = *cell,
                    _ => cells.push(*cell),
                }
            }
            rows.push(XlsRow { index: run[0].0, cells });
        }
        rows
    }
}

/// What reading one sheet gives.
#[derive(Default)]
struct SheetData {
    rows: Vec<XlsRow>,
    merges: Vec<Area>,
    formulas: Vec<FormulaRef>,
    shared: Vec<Shared>,
}

/// Keeps a formula's tokens (`cce`, the tokens, the data after them) and says where. `None` when the
/// formula is split by a CONTINUE (the text then has no safe way to be put together) or too big.
fn keep_tokens(ptg: &mut Vec<u8>, rec: &Record<'_>, header: usize) -> Option<(u32, u32)> {
    if rec.parts().len() != 1 {
        return None;
    }
    let body = rec.body();
    let cce = usize::from(u16_of(body, header - 2).ok()?);
    let tokens = body.get(header..)?;
    if tokens.len() < cce {
        return None;
    }
    let start = u32::try_from(ptg.len()).ok()?;
    let len = u32::try_from(tokens.len() + 2).ok()?;
    ptg.extend_from_slice(&(cce as u16).to_le_bytes());
    ptg.extend_from_slice(tokens);
    Some((start, len))
}

fn read_sheet(
    stream: &[u8],
    start: usize,
    styles: &Styles,
    biff5: bool,
    codepage: u16,
    data: &mut XlsSheets,
    sheet: &mut SheetData,
) -> Result<()> {
    let text = &mut data.text;
    let mut found = CellSink::default();
    let mut formulas: Vec<FormulaRef> = Vec::new();
    let number = |n: f64, style: u32| if styles.is_date(style) { Slot::Date(n) } else { Slot::Number(n) };
    let push = |found: &mut CellSink, row: u16, col: u16, style: u16, slot: Slot| {
        found.push(u32::from(row), RawCell { col, slot, style: u32::from(style), formula: None });
    };
    // A formula whose result is text: the text follows in a STRING record.
    let mut pending_text: Option<(u32, u16)> = None;

    let mut at = start;
    let mut depth = 0;
    while let Some((rec, next)) = record_at(stream, at) {
        at = next;
        let b = rec.body();
        match rec.kind {
            BOF => depth += 1,
            EOF => {
                depth -= 1;
                if depth <= 0 {
                    break;
                }
            }
            // Cell records inside a nested sub-stream (the cached values of an embedded chart) are not cells.
            NUMBER | RK | MULRK | LABELSST | LABEL | RSTRING | BOOLERR | FORMULA | STRING | SHRFMLA | ARRAY if depth > 1 => {}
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
            LABELSST if !biff5 => push(&mut found, u16_of(b, 0)?, u16_of(b, 2)?, u16_of(b, 4)?, Slot::Shared(u32_of(b, 6)?)),
            LABEL | RSTRING => {
                let start = text.len();
                if biff5 {
                    byte_string(b, 6, true, codepage, text)?;
                } else {
                    let mut c = Cursor::new(rec.parts());
                    c.skip(6)?;
                    c.unicode_string(text)?;
                }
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
                            pending_text = Some((u32::from(row), col));
                            Slot::Inline(text.len() as u32, 0)
                        }
                        1 => Slot::Bool(result[2] != 0),
                        2 => error_slot(result[2]),
                        _ => Slot::Inline(text.len() as u32, 0),
                    }
                } else {
                    number(f64_of(b, 6)?, u32::from(style))
                };
                if let Some((start, len)) = keep_tokens(&mut data.ptg, &rec, 22) {
                    formulas.push(FormulaRef { row: u32::from(row), col, start, len });
                }
                push(&mut found, row, col, style, slot);
            }
            STRING => {
                if let Some((row, col)) = pending_text.take() {
                    let start = text.len();
                    if biff5 {
                        byte_string(b, 0, true, codepage, text)?;
                    } else {
                        let mut c = Cursor::new(rec.parts());
                        c.unicode_string(text)?;
                    }
                    found.set_last(row, col, Slot::Inline(start as u32, (text.len() - start) as u32));
                }
            }
            SHRFMLA | ARRAY => {
                let (header, array) = if rec.kind == ARRAY { (14, true) } else { (10, false) };
                let area = (u16_of(b, 0), u16_of(b, 2), b.get(4).copied(), b.get(5).copied());
                if let (Ok(r0), Ok(r1), Some(c0), Some(c1)) = area
                    && let Some((start, len)) = keep_tokens(&mut data.ptg, &rec, header)
                {
                    sheet.shared.push(Shared {
                        first_row: u32::from(r0),
                        first_col: u16::from(c0),
                        last_row: u32::from(r1),
                        last_col: u16::from(c1),
                        array,
                        start,
                        len,
                    });
                }
            }
            MERGEDCELLS => {
                let count = usize::from(u16_of(b, 0)?);
                for i in 0..count {
                    let at = 2 + i * 8;
                    let (r0, r1, c0, c1) = (u16_of(b, at)?, u16_of(b, at + 2)?, u16_of(b, at + 4)?, u16_of(b, at + 6)?);
                    sheet.merges.push(Area::new(u32::from(r0), c0, u32::from(r1), c1));
                }
            }
            _ => {}
        }
    }

    let rows = found.finish();
    sheet.rows = rows;
    formulas.sort_by_key(|f| (f.row, f.col));
    // The last formula written to a cell is the one it holds.
    let mut kept: Vec<FormulaRef> = Vec::with_capacity(formulas.len());
    for f in formulas {
        match kept.last_mut() {
            Some(prev) if (prev.row, prev.col) == (f.row, f.col) => *prev = f,
            _ => kept.push(f),
        }
    }
    sheet.formulas = kept;
    Ok(())
}
