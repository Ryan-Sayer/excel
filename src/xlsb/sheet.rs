//! Streaming the cells of one binary worksheet, row by row, straight from the inflated part.

use std::io::Read;

use super::records::{Body, Records, bad};
use super::{Ctx, formula};
use crate::cell::Area;
use crate::cell_error::CellError;
use crate::error::Result;
use crate::read::{RawCell, Slot, Styles};

const ROW_HDR: u32 = 0;
const CELL_BLANK: u32 = 1;
const CELL_RK: u32 = 2;
const CELL_ERROR: u32 = 3;
const CELL_BOOL: u32 = 4;
const CELL_REAL: u32 = 5;
const CELL_ST: u32 = 6;
const CELL_ISST: u32 = 7;
const FMLA_STRING: u32 = 8;
const FMLA_NUM: u32 = 9;
const FMLA_BOOL: u32 = 10;
const FMLA_ERROR: u32 = 11;
const WS_DIM: u32 = 148;
const BEGIN_SHEET_DATA: u32 = 145;
const END_SHEET_DATA: u32 = 146;
const MERGE_CELL: u32 = 176;
const ARR_FMLA: u32 = 426;
const SHR_FMLA: u32 = 428;
/// The last row of a sheet (row 1,048,576, counting from zero).
const MAX_ROW: u32 = 1_048_575;

/// An RK number: a 30-bit integer or the top 30 bits of a double, perhaps hundredths.
fn rk(v: u32) -> f64 {
    let n = if v & 2 != 0 { f64::from((v as i32) >> 2) } else { f64::from_bits(u64::from(v & 0xFFFF_FFFC) << 32) };
    if v & 1 != 0 { n / 100.0 } else { n }
}

/// The error for a binary-format error code.
pub(super) fn error_of(code: u8) -> CellError {
    match code {
        0x00 => CellError::Null,
        0x07 => CellError::Div0,
        0x0F => CellError::Value,
        0x17 => CellError::Ref,
        0x1D => CellError::Name,
        0x24 => CellError::Num,
        0x2A => CellError::NotAvailable,
        0x2B => CellError::GettingData,
        0x2C => CellError::Spill,
        0x2D => CellError::Calc,
        _ => CellError::Value,
    }
}

/// A shared or array formula: the cells it covers and its tokens.
struct Shared {
    area: Area,
    rgce: Vec<u8>,
    rgcb: Vec<u8>,
}

/// Where a row's cells are built.
pub(crate) struct Sink {
    pub want_formulas: bool,
    pub cells: Vec<RawCell>,
    pub text: String,
    pub formulas: String,
    shared: Vec<Shared>,
    /// The column of a cell whose formula is "the shared formula" that has not been read yet.
    exp_pending: Option<u16>,
}

/// Reads one worksheet part a row at a time. The row it just read is in `sink`.
pub(crate) struct SheetReader<'wb> {
    records: Records<crate::zip::PartReader<'wb>>,
    in_data: bool,
    done: bool,
    /// The header of the next row, when the last row's cells ended on it.
    pending: Option<u32>,
    pub dimension: Option<Area>,
    pub sink: Sink,
}

impl<'wb> SheetReader<'wb> {
    pub fn new(source: crate::zip::PartReader<'wb>) -> Self {
        SheetReader {
            records: Records::new(source),
            in_data: false,
            done: false,
            pending: None,
            dimension: None,
            sink: Sink {
                want_formulas: false,
                cells: Vec::new(),
                text: String::new(),
                formulas: String::new(),
                shared: Vec::new(),
                exp_pending: None,
            },
        }
    }

    /// Reads up to the next row that has cells, leaving them in `cells`; gives its zero-based number.
    pub fn next_row(&mut self, styles: &Styles, ctx: &Ctx) -> Result<Option<u32>> {
        self.sink.cells.clear();
        self.sink.text.clear();
        self.sink.formulas.clear();
        let mut row = self.pending.take();
        if self.done {
            return Ok(None);
        }
        loop {
            let Some((id, body)) = self.records.next()? else {
                self.done = true;
                return Ok(row.filter(|_| !self.sink.cells.is_empty()));
            };
            match id {
                WS_DIM if !self.in_data => {
                    let mut b = Body::new(body);
                    let (r0, r1, c0, c1) = (b.u32()?, b.u32()?, b.u32()?, b.u32()?);
                    if let (Ok(c0), Ok(c1)) = (u16::try_from(c0), u16::try_from(c1)) {
                        self.dimension = Some(Area::new(r0, c0, r1, c1));
                    }
                }
                BEGIN_SHEET_DATA => self.in_data = true,
                END_SHEET_DATA if self.in_data => {
                    self.done = true;
                    return Ok(row.filter(|_| !self.sink.cells.is_empty()));
                }
                ROW_HDR if self.in_data => {
                    let next = Body::new(body).u32()?;
                    if next > MAX_ROW {
                        return Err(bad("a row number past the last row"));
                    }
                    if row.is_some() && !self.sink.cells.is_empty() {
                        self.pending = Some(next);
                        return Ok(row);
                    }
                    // The row before it had no cells: start over for this one.
                    self.sink.cells.clear();
                    self.sink.text.clear();
                    self.sink.formulas.clear();
                    row = Some(next);
                }
                SHR_FMLA | ARR_FMLA if self.in_data && self.sink.want_formulas => self.sink.keep_shared(id, body, row.unwrap_or(0), ctx)?,
                CELL_BLANK..=FMLA_ERROR if self.in_data => {
                    if let Some(r) = row {
                        self.sink.cell(id, body, r, styles, ctx)?;
                    }
                }
                _ => {}
            }
        }
    }
}

impl Sink {
    /// A shared or array formula, which follows the cell that holds it. That cell's own tokens only say
    /// "see the shared formula", so its text is filled in now.
    fn keep_shared(&mut self, id: u32, body: &[u8], row: u32, ctx: &Ctx) -> Result<()> {
        let mut b = Body::new(body);
        let (r0, r1, c0, c1) = (b.u32()?, b.u32()?, b.u32()?, b.u32()?);
        if id == ARR_FMLA {
            b.skip(1)?;
        }
        let (Ok(c0), Ok(c1)) = (u16::try_from(c0), u16::try_from(c1)) else { return Ok(()) };
        let (rgce, rgcb) = parsed_formula(&mut b)?;
        let area = Area::new(r0, c0, r1, c1);
        if let Some(col) = self.exp_pending.take()
            && area.contains(row, col)
            && let Ok(i) = self.cells.binary_search_by_key(&col, |c| c.col)
        {
            let start = self.formulas.len();
            if formula::decode(ctx, rgce, rgcb, row, col, &mut self.formulas).is_ok() && self.formulas.len() > start {
                self.cells[i].formula = Some((start as u32, (self.formulas.len() - start) as u32));
            } else {
                self.formulas.truncate(start);
            }
        }
        self.shared.push(Shared { area, rgce: rgce.to_vec(), rgcb: rgcb.to_vec() });
        Ok(())
    }

    fn cell(&mut self, id: u32, body: &[u8], row: u32, styles: &Styles, ctx: &Ctx) -> Result<()> {
        self.exp_pending = None;
        let mut b = Body::new(body);
        let col = b.u32()?;
        let style = b.u32()? & 0x00FF_FFFF;
        let Ok(col) = u16::try_from(col) else { return Ok(()) };
        let number = |n: f64| if styles.is_date(style) { Slot::Date(n) } else { Slot::Number(n) };
        let mut formula_at: Option<(&[u8], &[u8])> = None;
        let slot = match id {
            CELL_BLANK => Slot::Empty,
            CELL_RK => number(rk(b.u32()?)),
            CELL_ERROR => Slot::Error(error_of(b.u8()?)),
            CELL_BOOL => Slot::Bool(b.u8()? != 0),
            CELL_REAL => number(b.f64()?),
            CELL_ST => {
                let start = self.text.len();
                b.wide_string(&mut self.text)?;
                Slot::Inline(start as u32, (self.text.len() - start) as u32)
            }
            CELL_ISST => Slot::Shared(b.u32()?),
            FMLA_STRING => {
                let start = self.text.len();
                b.wide_string(&mut self.text)?;
                let slot = Slot::Inline(start as u32, (self.text.len() - start) as u32);
                b.skip(2)?;
                formula_at = Some(parsed_formula(&mut b)?);
                slot
            }
            FMLA_NUM => {
                let n = number(b.f64()?);
                b.skip(2)?;
                formula_at = Some(parsed_formula(&mut b)?);
                n
            }
            FMLA_BOOL => {
                let v = b.u8()? != 0;
                b.skip(2)?;
                formula_at = Some(parsed_formula(&mut b)?);
                Slot::Bool(v)
            }
            FMLA_ERROR => {
                let v = error_of(b.u8()?);
                b.skip(2)?;
                formula_at = Some(parsed_formula(&mut b)?);
                Slot::Error(v)
            }
            _ => return Err(bad("an unknown cell record")),
        };
        let mut formula = None;
        if self.want_formulas
            && let Some((rgce, rgcb)) = formula_at
        {
            let start = self.formulas.len();
            // A first token of "see the shared formula" (PtgExp): the text is the shared formula's.
            let is_exp = rgce.first() == Some(&0x01);
            let found = self.shared.iter().rev().find(|s| s.area.contains(row, col)).filter(|_| is_exp);
            let ok = match found {
                Some(s) => formula::decode(ctx, &s.rgce, &s.rgcb, row, col, &mut self.formulas),
                None if is_exp => {
                    // The shared formula's own record comes next.
                    self.exp_pending = Some(col);
                    Err(bad("pending"))
                }
                None => formula::decode(ctx, rgce, rgcb, row, col, &mut self.formulas),
            };
            if ok.is_ok() && self.formulas.len() > start {
                formula = Some((start as u32, (self.formulas.len() - start) as u32));
            } else {
                self.formulas.truncate(start);
            }
        }
        if slot == Slot::Empty && formula.is_none() && style == 0 {
            return Ok(());
        }
        // Cells come in column order; keep it so even when a file does not.
        if self.cells.last().is_some_and(|c| c.col >= col) {
            match self.cells.binary_search_by_key(&col, |c| c.col) {
                Ok(i) => self.cells[i] = RawCell { col, slot, style, formula },
                Err(i) => self.cells.insert(i, RawCell { col, slot, style, formula }),
            }
        } else {
            self.cells.push(RawCell { col, slot, style, formula });
        }
        Ok(())
    }
}

/// A `CellParsedFormula`: the token bytes, then the extra data they point into. Both are checked against
/// the record.
pub(super) fn parsed_formula<'a>(b: &mut Body<'a>) -> Result<(&'a [u8], &'a [u8])> {
    let cce = b.u32()? as usize;
    let rgce = b.take(cce)?;
    let cb = b.u32().unwrap_or(0) as usize;
    let rgcb = b.take(cb.min(b.left()))?;
    Ok((rgce, rgcb))
}

/// The merged areas of a sheet: read the records and keep each `BrtMergeCell`.
pub(crate) fn merged_cells(source: impl Read) -> Result<Vec<Area>> {
    let mut records = Records::new(source);
    let mut out = Vec::new();
    while let Some((id, body)) = records.next()? {
        if id == MERGE_CELL {
            let mut b = Body::new(body);
            let (r0, r1, c0, c1) = (b.u32()?, b.u32()?, b.u32()?, b.u32()?);
            if let (Ok(c0), Ok(c1)) = (u16::try_from(c0), u16::try_from(c1)) {
                out.push(Area::new(r0, c0, r1, c1));
            }
        }
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::zip::PartReader;

    /// One record: its id (one or two bytes), a one-byte length when it fits, and the body.
    fn rec(id: u32, body: &[u8]) -> Vec<u8> {
        let mut out = if id < 0x80 { vec![id as u8] } else { vec![(id & 0x7F) as u8 | 0x80, (id >> 7) as u8] };
        let mut len = body.len();
        loop {
            let low = (len & 0x7F) as u8;
            len >>= 7;
            out.push(if len > 0 { low | 0x80 } else { low });
            if len == 0 {
                break;
            }
        }
        out.extend(body);
        out
    }

    fn cell_head(col: u32, style: u32) -> Vec<u8> {
        [col.to_le_bytes(), style.to_le_bytes()].concat()
    }

    fn fmla_num(col: u32, value: f64, rgce: &[u8]) -> Vec<u8> {
        let mut b = cell_head(col, 0);
        b.extend(value.to_le_bytes());
        b.extend([0, 0]);
        b.extend((rgce.len() as u32).to_le_bytes());
        b.extend(rgce);
        b.extend(0u32.to_le_bytes());
        rec(FMLA_NUM, &b)
    }

    /// A row's number, cells, text and formula text.
    type Read = Vec<(u32, Vec<RawCell>, String, String)>;

    fn read(data: &[u8], formulas: bool) -> Result<Read> {
        let mut reader = SheetReader::new(PartReader::Stored(data));
        reader.sink.want_formulas = formulas;
        let (styles, ctx) = (Styles::default(), Ctx::default());
        let mut out = Vec::new();
        while let Some(row) = reader.next_row(&styles, &ctx)? {
            out.push((row, reader.sink.cells.clone(), reader.sink.text.clone(), reader.sink.formulas.clone()));
        }
        Ok(out)
    }

    fn sheet(rows: &[Vec<u8>]) -> Vec<u8> {
        let mut out = rec(BEGIN_SHEET_DATA, &[]);
        for r in rows {
            out.extend(r);
        }
        out.extend(rec(END_SHEET_DATA, &[]));
        out
    }

    #[test]
    fn shared_formulas_are_spelled_out_for_each_cell() {
        // B1:B3 share `A1*2` (relative: the cell to the left, same row). B1 holds PtgExp and the
        // shared formula's own record follows it; B2 and B3 hold PtgExp too.
        let exp = [0x01, 0, 0, 0, 0];
        let refn = [0x4C, 0, 0, 0, 0, 0xFF, 0xFF, 0x1E, 2, 0, 0x05];
        let mut shr = [0u32, 2, 1, 1].iter().flat_map(|n| n.to_le_bytes()).collect::<Vec<u8>>();
        shr.extend((refn.len() as u32).to_le_bytes());
        shr.extend(refn);
        shr.extend(0u32.to_le_bytes());
        let data = sheet(&[
            rec(ROW_HDR, &0u32.to_le_bytes()),
            fmla_num(1, 2.0, &exp),
            rec(SHR_FMLA, &shr),
            rec(ROW_HDR, &1u32.to_le_bytes()),
            fmla_num(1, 4.0, &exp),
            rec(ROW_HDR, &2u32.to_le_bytes()),
            fmla_num(1, 6.0, &exp),
        ]);
        let rows = read(&data, true).unwrap();
        let texts: Vec<&str> =
            rows.iter().map(|(_, c, _, f)| &f[c[0].formula.unwrap().0 as usize..][..c[0].formula.unwrap().1 as usize]).collect();
        assert_eq!(texts, ["A1*2", "A2*2", "A3*2"]);
        // Without asking for formulas there is no text, and the values are the same.
        let plain = read(&data, false).unwrap();
        assert_eq!(plain.len(), 3);
        assert!(plain.iter().all(|(_, c, _, f)| c[0].formula.is_none() && f.is_empty()));
        assert_eq!(plain[2].1[0].slot, Slot::Number(6.0));
    }

    #[test]
    fn rows_without_cells_are_skipped_and_cells_are_put_in_order() {
        let real = |col: u32, v: f64| rec(CELL_REAL, &[cell_head(col, 0), v.to_le_bytes().to_vec()].concat());
        let data = sheet(&[
            rec(ROW_HDR, &0u32.to_le_bytes()),
            rec(ROW_HDR, &1u32.to_le_bytes()),
            real(5, 1.0),
            real(2, 2.0),
            real(5, 3.0),
            // A column past the last one Excel has is dropped.
            real(70_000, 9.0),
            rec(ROW_HDR, &7u32.to_le_bytes()),
        ]);
        let rows = read(&data, false).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].0, 1);
        let got: Vec<(u16, Slot)> = rows[0].1.iter().map(|c| (c.col, c.slot)).collect();
        assert_eq!(got, [(2, Slot::Number(2.0)), (5, Slot::Number(3.0))]);
    }

    #[test]
    fn crafted_records_are_errors() {
        let row = rec(ROW_HDR, &0u32.to_le_bytes());
        // Text longer than its record.
        let mut st = cell_head(0, 0);
        st.extend(0x7FFF_FFFFu32.to_le_bytes());
        st.extend([65, 0]);
        assert!(read(&sheet(&[row.clone(), rec(CELL_ST, &st)]), false).is_err());
        // A formula claiming more tokens than the record holds.
        let mut f = cell_head(0, 0);
        f.extend([0u8; 8]);
        f.extend([0, 0]);
        f.extend(u32::MAX.to_le_bytes());
        assert!(read(&sheet(&[row.clone(), rec(FMLA_NUM, &f)]), true).is_err());
        // A record longer than the part, and a part cut mid-record.
        assert!(read(&[BEGIN_SHEET_DATA as u8 | 0x80, 1, 0xFF, 0xFF, 0xFF, 0x7F, 1, 2], false).is_err());
        assert!(read(&sheet(&[row, rec(CELL_REAL, &[0, 0, 0, 0, 0, 0, 0, 0, 1, 2])]), false).is_err());
        // A cell record too short to hold its column.
        assert!(read(&sheet(&[rec(ROW_HDR, &0u32.to_le_bytes()), rec(CELL_BLANK, &[1, 2])]), false).is_err());
    }

    #[test]
    fn a_row_past_the_last_is_an_error() {
        assert!(read(&sheet(&[rec(ROW_HDR, &u32::MAX.to_le_bytes())]), false).is_err());
        assert!(read(&sheet(&[rec(ROW_HDR, &1_048_575u32.to_le_bytes()), rec(CELL_BLANK, &cell_head(0, 3))]), false).is_ok());
    }

    #[test]
    fn a_formula_that_cannot_be_decoded_leaves_the_value() {
        let data = sheet(&[rec(ROW_HDR, &0u32.to_le_bytes()), fmla_num(0, 5.0, &[0xFF, 0xFF]), fmla_num(1, 6.0, &[0x44])]);
        let rows = read(&data, true).unwrap();
        assert_eq!(rows[0].1.len(), 2);
        assert!(rows[0].1.iter().all(|c| c.formula.is_none()));
        assert_eq!(rows[0].1[1].slot, Slot::Number(6.0));
    }
}
