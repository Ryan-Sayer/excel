//! One worksheet's stream of records.

use std::collections::BTreeSet;

use super::formula::{LAST_COL, LAST_ROW};
use super::records::{record, record_u16s, text_record, units_of};
use super::styles::FIRST_XF;
use crate::cell::Area;
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::write::sheet::{Cached, CellRec, Data, Worksheet, stored_width};

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const DIMENSIONS: u16 = 0x0200;
const ROW: u16 = 0x0208;
const NUMBER: u16 = 0x0203;
const RK: u16 = 0x027E;
const LABELSST: u16 = 0x00FD;
const BLANK: u16 = 0x0201;
const BOOLERR: u16 = 0x0205;
const FORMULA: u16 = 0x0006;
const STRING: u16 = 0x0207;
const COLINFO: u16 = 0x007D;
const DEFCOLWIDTH: u16 = 0x0055;
const DEFAULTROWHEIGHT: u16 = 0x0225;
const WSBOOL: u16 = 0x0081;
const WINDOW2: u16 = 0x023E;
const SCL: u16 = 0x00A0;
const PANE: u16 = 0x0041;
const SELECTION: u16 = 0x001D;
const MERGEDCELLS: u16 = 0x00E5;

/// Excel's default row height with its default font, in twentieths of a point.
const DEFAULT_ROW_TWIPS: u16 = 300;
/// The most merged areas one record holds.
const MERGES_PER_RECORD: usize = 1026;

/// The byte for an error that can be a cell's value or a formula's result.
pub(super) fn error_code(e: CellError) -> Result<u8> {
    Ok(match e {
        CellError::Null => 0x00,
        CellError::Div0 => 0x07,
        CellError::Value => 0x0F,
        CellError::Ref => 0x17,
        CellError::Name => 0x1D,
        CellError::Num => 0x24,
        CellError::NotAvailable => 0x2A,
        CellError::GettingData => 0x2B,
        other => {
            return Err(Error::Unsupported(format!("the error {} cannot be stored in an Excel 97-2003 file", other.as_str())));
        }
    })
}

/// An RK number for `v`, when it fits one exactly: a 30-bit integer, hundredths of one, or a number
/// whose low 34 bits are zero.
fn rk(v: f64) -> Option<u32> {
    if v == 0.0 && v.is_sign_negative() {
        return None;
    }
    let decode = |r: u32| -> f64 {
        let n = if r & 2 != 0 { f64::from((r as i32) >> 2) } else { f64::from_bits(u64::from(r & 0xFFFF_FFFC) << 32) };
        if r & 1 != 0 { n / 100.0 } else { n }
    };
    let mut candidates: Vec<u32> = Vec::new();
    if v.fract() == 0.0 && v.abs() < f64::from(1u32 << 29) {
        candidates.push(((v as i32) << 2) as u32 | 2);
    }
    let hundredths = (v * 100.0).round();
    if hundredths.abs() < f64::from(1u32 << 29) {
        candidates.push(((hundredths as i32) << 2) as u32 | 3);
    }
    let bits = v.to_bits();
    if bits & 0x3_FFFF_FFFF == 0 {
        candidates.push((bits >> 32) as u32 & 0xFFFF_FFFC);
    }
    candidates.into_iter().find(|&r| decode(r).to_bits() == v.to_bits())
}

/// What a sheet needs from the workbook to be written.
pub(super) struct Input<'a> {
    pub ws: &'a Worksheet,
    /// The cells, sorted, one for each place.
    pub cells: &'a [CellRec],
    /// For each cell's text, its number in the shared string table.
    pub sst: &'a [u32],
    /// The compiled tokens of each formula, by the formula's number in the sheet.
    pub formulas: &'a [Option<Vec<u8>>],
    pub selected: bool,
    /// The tab colour: the nearest palette number, and the colour.
    pub tab: Option<(u8, u32)>,
}

pub(super) fn write(inp: &Input<'_>) -> Result<Vec<u8>> {
    let ws = inp.ws;
    let mut out = Vec::new();
    record(&mut out, BOF, &bof(0x0010));
    record(&mut out, DEFAULTROWHEIGHT, &[0, 0, DEFAULT_ROW_TWIPS as u8, (DEFAULT_ROW_TWIPS >> 8) as u8]);
    record_u16s(&mut out, WSBOOL, &[0x04C1]);
    record_u16s(&mut out, DEFCOLWIDTH, &[8]);
    for c in &ws.cols {
        if u32::from(c.first) > LAST_COL {
            continue;
        }
        let last = u32::from(c.last).min(LAST_COL) as u16;
        let width = (stored_width(c.width.unwrap_or(8.43)) * 256.0).round().min(65_535.0) as u16;
        let xf = FIRST_XF as u16 + c.style.map_or(0, |s| s as u16);
        let flags = u16::from(c.hidden) | if c.width.is_some() || c.hidden { 2 } else { 0 };
        record_u16s(&mut out, COLINFO, &[c.first, last, width, xf, flags, 0]);
    }

    // The cells' bounds.
    let (mut min_col, mut max_col) = (u16::MAX, 0u16);
    for c in inp.cells {
        min_col = min_col.min(c.col);
        max_col = max_col.max(c.col);
    }
    let mut dim = [0u8; 14];
    if let (Some(first), Some(last)) = (inp.cells.first(), inp.cells.last()) {
        dim[0..4].copy_from_slice(&first.row.to_le_bytes());
        dim[4..8].copy_from_slice(&(last.row + 1).to_le_bytes());
        dim[8..10].copy_from_slice(&min_col.to_le_bytes());
        dim[10..12].copy_from_slice(&(max_col + 1).to_le_bytes());
    }
    record(&mut out, DIMENSIONS, &dim);

    write_rows(&mut out, inp);
    for c in inp.cells {
        write_cell(&mut out, inp, c)?;
    }

    // The window.
    let frozen = ws.freeze.is_some();
    let mut flags: u16 = 0x00B4; // formulas not shown, headings, zeros, default header colour, outlines
    if ws.gridlines {
        flags |= 0x0002;
    }
    if frozen {
        flags |= 0x0008 | 0x0100;
    }
    if inp.selected {
        flags |= 0x0200;
    }
    let (top, left) = ws.freeze.map_or((0, 0), |(r, c)| (r as u16, c));
    let mut w2 = Vec::with_capacity(18);
    w2.extend_from_slice(&flags.to_le_bytes());
    w2.extend_from_slice(&0u16.to_le_bytes()); // top row shown
    w2.extend_from_slice(&0u16.to_le_bytes()); // left column shown
    w2.extend_from_slice(&0x0040u32.to_le_bytes()); // automatic header colour
    w2.extend_from_slice(&[0; 8]);
    record(&mut out, WINDOW2, &w2);
    if let Some(z) = ws.zoom.filter(|z| *z != 100) {
        record_u16s(&mut out, SCL, &[z, 100]);
    }
    let selection = |out: &mut Vec<u8>, pane: u8, row: u16, col: u16| {
        let mut d = vec![pane];
        for v in [row, col, 0, 1, row, row] {
            d.extend_from_slice(&v.to_le_bytes());
        }
        d.extend_from_slice(&[col as u8, col as u8]);
        record(out, SELECTION, &d);
    };
    match ws.freeze {
        None => selection(&mut out, 3, 0, 0),
        Some((rows, cols)) => {
            let (rows, cols) = (rows as u16, cols);
            let active: u16 = match (rows > 0, cols > 0) {
                (true, true) => 0,
                (true, false) => 2,
                _ => 1,
            };
            record_u16s(&mut out, PANE, &[cols, rows, top, left, active]);
            match (rows > 0, cols > 0) {
                (true, true) => {
                    selection(&mut out, 3, 0, 0);
                    selection(&mut out, 1, 0, cols);
                    selection(&mut out, 2, rows, 0);
                    selection(&mut out, 0, rows, cols);
                }
                (true, false) => {
                    selection(&mut out, 3, 0, 0);
                    selection(&mut out, 2, rows, 0);
                }
                _ => {
                    selection(&mut out, 3, 0, 0);
                    selection(&mut out, 1, 0, cols);
                }
            }
        }
    }
    for chunk in ws.merges.chunks(MERGES_PER_RECORD) {
        let mut d = (chunk.len() as u16).to_le_bytes().to_vec();
        for a in chunk {
            for v in [a.first_row as u16, a.last_row as u16, a.first_col, a.last_col] {
                d.extend_from_slice(&v.to_le_bytes());
            }
        }
        record(&mut out, MERGEDCELLS, &d);
    }
    if let Some((index, rgb)) = inp.tab {
        // SheetExt: the tab colour twice, as a palette number and as its own colour.
        let mut d = vec![0x62, 0x08];
        d.extend_from_slice(&[0; 10]);
        d.extend_from_slice(&0x28u32.to_le_bytes());
        d.extend_from_slice(&u32::from(index).to_le_bytes());
        d.extend_from_slice(&(u32::from(index) | 0x80).to_le_bytes());
        d.extend_from_slice(&2u32.to_le_bytes());
        d.extend_from_slice(&[(rgb >> 16) as u8, (rgb >> 8) as u8, rgb as u8, 0xFF]);
        d.extend_from_slice(&[0; 8]);
        record(&mut out, 0x0862, &d);
    }
    record(&mut out, EOF, &[]);
    Ok(out)
}

pub(super) fn bof(kind: u16) -> Vec<u8> {
    let mut d = Vec::with_capacity(16);
    d.extend_from_slice(&0x0600u16.to_le_bytes());
    d.extend_from_slice(&kind.to_le_bytes());
    d.extend_from_slice(&0x0DBBu16.to_le_bytes());
    d.extend_from_slice(&0x07CCu16.to_le_bytes());
    d.extend_from_slice(&0u32.to_le_bytes());
    d.extend_from_slice(&6u32.to_le_bytes());
    d
}

/// The sheet's rows that have cells or settings, with their extents. Rows come before all the cells.
fn write_rows(out: &mut Vec<u8>, inp: &Input<'_>) {
    let ws = inp.ws;
    let mut rows: BTreeSet<u32> = ws.rows.keys().copied().collect();
    rows.extend(inp.cells.iter().map(|c| c.row));
    let mut at = 0;
    for row in rows {
        let start = at;
        while at < inp.cells.len() && inp.cells[at].row == row {
            at += 1;
        }
        let cells = &inp.cells[start..at];
        let (first, last) = match (cells.first(), cells.last()) {
            (Some(f), Some(l)) => (f.col, l.col + 1),
            _ => (0, 0),
        };
        let info = ws.rows.get(&row).copied().unwrap_or_default();
        let mut flags: u32 = 0x0100;
        let twips = match info.height {
            Some(h) => {
                flags |= 0x40;
                (h * 20.0).round() as u16
            }
            None => DEFAULT_ROW_TWIPS,
        };
        if info.hidden {
            flags |= 0x20;
        }
        if let Some(s) = info.style {
            flags |= 0x80 | (FIRST_XF + s) << 16;
        } else {
            flags |= FIRST_XF << 16;
        }
        let mut d = Vec::with_capacity(16);
        for v in [row as u16, first, last, twips, 0, 0] {
            d.extend_from_slice(&v.to_le_bytes());
        }
        d.extend_from_slice(&flags.to_le_bytes());
        record(out, ROW, &d);
    }
}

fn write_cell(out: &mut Vec<u8>, inp: &Input<'_>, c: &CellRec) -> Result<()> {
    let mut head = Vec::with_capacity(6);
    head.extend_from_slice(&(c.row as u16).to_le_bytes());
    head.extend_from_slice(&c.col.to_le_bytes());
    head.extend_from_slice(&(FIRST_XF as u16 + c.style as u16).to_le_bytes());
    match c.data {
        Data::Number(v) => match rk(v) {
            Some(r) => {
                head.extend_from_slice(&r.to_le_bytes());
                record(out, RK, &head);
            }
            None => {
                head.extend_from_slice(&v.to_le_bytes());
                record(out, NUMBER, &head);
            }
        },
        Data::Text(id) => {
            head.extend_from_slice(&inp.sst[id as usize].to_le_bytes());
            record(out, LABELSST, &head);
        }
        Data::Bool(b) => {
            head.extend_from_slice(&[u8::from(b), 0]);
            record(out, BOOLERR, &head);
        }
        Data::Error(e) => {
            head.extend_from_slice(&[error_code(e)?, 1]);
            record(out, BOOLERR, &head);
        }
        Data::Blank => record(out, BLANK, &head),
        Data::Formula { id, cached, .. } => {
            let rgce = inp.formulas[id as usize].as_ref().expect("every formula was compiled");
            let mut text: Option<&str> = None;
            let (result, flags): ([u8; 8], u16) = match cached {
                Cached::None => ((0.0f64).to_le_bytes(), 0x0001),
                Cached::Number(v) => (v.to_le_bytes(), 0),
                Cached::Text(t) => {
                    text = Some(&inp.ws.results.items[t as usize]);
                    ([0, 0, 0, 0, 0, 0, 0xFF, 0xFF], 0)
                }
                Cached::Bool(b) => ([1, 0, u8::from(b), 0, 0, 0, 0xFF, 0xFF], 0),
                Cached::Error(e) => ([2, 0, error_code(e)?, 0, 0, 0, 0xFF, 0xFF], 0),
            };
            head.extend_from_slice(&result);
            head.extend_from_slice(&flags.to_le_bytes());
            head.extend_from_slice(&0u32.to_le_bytes());
            head.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
            head.extend_from_slice(rgce);
            record(out, FORMULA, &head);
            if let Some(t) = text {
                let (units, wide) = units_of(t);
                let mut prefix = (units.len() as u16).to_le_bytes().to_vec();
                prefix.push(u8::from(wide));
                text_record(out, STRING, &prefix, &units, wide);
            }
        }
        Data::Rich(_) => unreachable!("rich text is refused before any sheet is written"),
    }
    Ok(())
}

/// Checks a sheet against what an `.xls` can hold, before anything is written.
pub(super) fn check(ws: &Worksheet, cells: &[CellRec]) -> Result<()> {
    let past =
        |what: String| Error::Unsupported(format!("{what} on {:?} is past where Excel 97-2003 files end (row 65,536, column IV)", ws.name));
    if let Some(c) = cells.iter().find(|c| c.row > LAST_ROW || u32::from(c.col) > LAST_COL) {
        return Err(past(format!("the cell {}", crate::cell::cell_name(c.row, c.col))));
    }
    if let Some(r) = ws.rows.keys().find(|r| **r > LAST_ROW) {
        return Err(past(format!("the settings of row {}", r + 1)));
    }
    if let Some(m) = ws.merges.iter().find(|m: &&Area| m.last_row > LAST_ROW || u32::from(m.last_col) > LAST_COL) {
        return Err(past(format!("the merged area {}", m.name())));
    }
    if let Some((r, c)) = ws.freeze.filter(|(r, c)| *r > LAST_ROW || u32::from(*c) > LAST_COL) {
        return Err(past(format!("the frozen pane at {}", crate::cell::cell_name(r, c))));
    }
    Ok(())
}
