//! Writing a workbook as an Excel 97–2003 file (`.xls`, BIFF8).
//!
//! The file is a compound file holding one `Workbook` stream: the globals (fonts, formats, sheet list,
//! shared strings, names) and then each sheet's records. Everything is worked out in memory first, so
//! anything an `.xls` cannot hold is an error before the first byte is made.

mod formula;
mod functions;
mod properties;
mod records;
mod sheet;
mod styles;

use super::Workbook;
use crate::error::{Error, Result};
use crate::write::sheet::{CellRec, Data};
use formula::{Book, Site};
use records::{MAX_RECORD, record, record_u16s, short_string};
use styles::Built;

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const BOUNDSHEET: u16 = 0x0085;
const SST: u16 = 0x00FC;
const EXTSST: u16 = 0x00FF;
const SUPBOOK: u16 = 0x01AE;
const EXTERNSHEET: u16 = 0x0017;
const EXTERNNAME: u16 = 0x0023;
const NAME: u16 = 0x0018;

/// Something this crate cannot write to an `.xls`, named for the person who asked for it.
fn refuse(what: &str, sheet: Option<&str>) -> Error {
    match sheet {
        Some(s) => Error::Unsupported(format!("{what} on {s:?} cannot be written to an Excel 97-2003 (.xls) file")),
        None => Error::Unsupported(format!("{what} cannot be written to an Excel 97-2003 (.xls) file")),
    }
}

/// Features this writer does not build for `.xls`.
fn refuse_unsupported(wb: &Workbook) -> Result<()> {
    for ws in &wb.sheets {
        let s = Some(ws.name.as_str());
        if !ws.tables.is_empty() {
            return Err(refuse("tables", s));
        }
        if !ws.conditional.is_empty() {
            return Err(refuse("conditional formatting", s));
        }
        if !ws.scales.is_empty() {
            return Err(refuse("data bars and colour scales", s));
        }
        if !ws.sparklines.is_empty() {
            return Err(refuse("sparklines", s));
        }
        if !ws.validations.is_empty() {
            return Err(refuse("data validation", s));
        }
        if !ws.links.is_empty() {
            return Err(refuse("hyperlinks", s));
        }
        if !ws.notes.is_empty() {
            return Err(refuse("notes", s));
        }
        if !ws.drawings.is_empty() {
            return Err(refuse("pictures and charts", s));
        }
        if ws.filter.is_some() {
            return Err(refuse("an autofilter", s));
        }
        if !ws.rich.is_empty() {
            return Err(refuse("rich text", s));
        }
    }
    Ok(())
}

/// The cells of a sheet in order, a later write to a place replacing an earlier one.
fn sorted_cells(cells: &[CellRec]) -> Vec<CellRec> {
    let mut cells = cells.to_vec();
    cells.sort_by_key(|c| (c.row, c.col));
    let mut out: Vec<CellRec> = Vec::with_capacity(cells.len());
    for c in cells {
        match out.last_mut() {
            Some(last) if last.row == c.row && last.col == c.col => *last = c,
            _ => out.push(c),
        }
    }
    out
}

pub(super) fn to_bytes(wb: &mut Workbook) -> Result<Vec<u8>> {
    if wb.sheets.is_empty() {
        wb.add_sheet("Sheet1")?;
    }
    if wb.written {
        return Err(Error::Unsupported("this workbook has already been written; build another to write again".into()));
    }
    wb.check()?;
    for ws in &mut wb.sheets {
        ws.finish_features()?;
    }
    refuse_unsupported(wb)?;

    let styles = Built::build(&wb.styles)?;
    let cells: Vec<Vec<CellRec>> = wb.sheets.iter().map(|ws| sorted_cells(&ws.cells)).collect();
    for (ws, c) in wb.sheets.iter().zip(&cells) {
        sheet::check(ws, c)?;
    }

    // Formulas, which also decide the external references and hidden names the globals hold.
    let mut book =
        Book::new(wb.sheets.iter().map(|s| s.name.as_str()).collect(), wb.names.iter().map(|(n, _, s)| (n.as_str(), *s)).collect());
    let mut compiled: Vec<Vec<Option<Vec<u8>>>> = Vec::with_capacity(wb.sheets.len());
    for (si, (ws, cs)) in wb.sheets.iter().zip(&cells).enumerate() {
        let mut by_id: Vec<Option<Vec<u8>>> = vec![None; ws.formulas.len()];
        for c in cs {
            if let Data::Formula { id, dynamic, .. } = c.data() {
                if dynamic {
                    return Err(refuse("a dynamic array formula", Some(&ws.name)));
                }
                if by_id[id as usize].is_none() {
                    let site = Site { sheet: Some(si), cell: Some((c.row, c.col)), name: "" };
                    by_id[id as usize] = Some(formula::compile(&mut book, ws.formulas.get(id), &site, true)?);
                }
            }
        }
        compiled.push(by_id);
    }
    let mut name_formulas: Vec<Vec<u8>> = Vec::with_capacity(wb.names.len());
    for (name, text, sheet) in &wb.names {
        let site = Site { sheet: *sheet, cell: None, name };
        name_formulas.push(formula::compile(&mut book, text, &site, false)?);
    }

    // Shared strings, in order of first use.
    let mut strings: Vec<(Vec<u16>, bool)> = Vec::new();
    let mut by_text: foldhash::HashMap<&str, u32> = foldhash::HashMap::default();
    let mut string_refs: u32 = 0;
    let mut sst_of: Vec<Vec<u32>> = Vec::with_capacity(wb.sheets.len());
    for (ws, cs) in wb.sheets.iter().zip(&cells) {
        let mut local = vec![u32::MAX; ws.texts.len()];
        for c in cs {
            if let Data::Text(id) = c.data() {
                string_refs += 1;
                if local[id as usize] == u32::MAX {
                    let text: &str = ws.texts.get(id);
                    local[id as usize] = *by_text.entry(text).or_insert_with(|| {
                        strings.push(records::units_of(text));
                        strings.len() as u32 - 1
                    });
                }
            }
        }
        sst_of.push(local);
    }

    let mut sheets: Vec<Vec<u8>> = Vec::with_capacity(wb.sheets.len());
    for (i, ws) in wb.sheets.iter().enumerate() {
        sheets.push(sheet::write(&sheet::Input {
            ws,
            cells: &cells[i],
            sst: &sst_of[i],
            formulas: &compiled[i],
            selected: i == wb.active,
            tab: ws.tab_color.map(|c| (styles.palette_index(c), c.0)),
        })?);
    }

    // The globals.
    let n = wb.sheets.len();
    let mut g: Vec<u8> = Vec::new();
    record(&mut g, BOF, &sheet::bof(0x0005));
    record_u16s(&mut g, 0x00E1, &[0x04B0]); // INTERFACEHDR
    record_u16s(&mut g, 0x00C1, &[0]); // MMS
    record(&mut g, 0x00E2, &[]); // INTERFACEEND
    record_u16s(&mut g, 0x0042, &[1200]); // CODEPAGE: UTF-16
    record_u16s(&mut g, 0x0161, &[0]); // DSF
    let tabs: Vec<u16> = (1..=n as u16).collect();
    record_u16s(&mut g, 0x013D, &tabs); // TABID
    record_u16s(&mut g, 0x009C, &[0x000E]); // FNGROUPCOUNT
    for id in [0x0019u16, 0x0012, 0x0013, 0x01AF, 0x01BC] {
        record_u16s(&mut g, id, &[0]); // WINDOWPROTECT PROTECT PASSWORD PROT4REV PROT4REVPASS
    }
    record_u16s(&mut g, 0x003D, &[0x01E0, 0x005A, 0x3FCF, 0x2A4E, 0x0038, wb.active as u16, 0, 1, 0x0258]); // WINDOW1
    record_u16s(&mut g, 0x0040, &[0]); // BACKUP
    record_u16s(&mut g, 0x008D, &[0]); // HIDEOBJ
    record_u16s(&mut g, 0x0022, &[0]); // DATEMODE: 1900
    record_u16s(&mut g, 0x000E, &[1]); // PRECISION
    record_u16s(&mut g, 0x01B7, &[0]); // REFRESHALL
    record_u16s(&mut g, 0x00DA, &[0]); // BOOKBOOL
    styles.write(&mut g);

    let mut patch: Vec<usize> = Vec::with_capacity(n);
    for ws in &wb.sheets {
        patch.push(g.len() + 4);
        let mut d = vec![0u8; 4];
        d.push(u8::from(ws.hidden));
        d.push(0);
        d.extend_from_slice(&short_string(&ws.name));
        record(&mut g, BOUNDSHEET, &d);
    }
    record_u16s(&mut g, 0x008C, &[1, 1]); // COUNTRY

    // External references: this workbook's sheets, and the add-in functions.
    record_u16s(&mut g, SUPBOOK, &[n as u16, 0x0401]);
    if !book.add_ins.is_empty() {
        record_u16s(&mut g, SUPBOOK, &[1, 0x3A01]);
        for name in &book.add_ins {
            let mut d = vec![0u8; 6];
            d.extend_from_slice(&short_string(name));
            d.extend_from_slice(&[2, 0, 0x1C, 0x17]);
            record(&mut g, EXTERNNAME, &d);
        }
    }
    if !book.xtis.is_empty() {
        let mut d = (book.xtis.len() as u16).to_le_bytes().to_vec();
        for x in &book.xtis {
            d.extend_from_slice(&x.supbook.to_le_bytes());
            d.extend_from_slice(&x.first.to_le_bytes());
            d.extend_from_slice(&x.last.to_le_bytes());
        }
        record(&mut g, EXTERNSHEET, &d);
    }

    // Names: the ones given, then the hidden ones that stand for newer functions.
    for ((name, _, sheet), rgce) in wb.names.iter().zip(&name_formulas) {
        write_name(&mut g, name, sheet.map_or(0, |s| s as u16 + 1), 0, rgce)?;
    }
    for name in &book.future {
        write_name(&mut g, &format!("_xlfn.{name}"), 0, 0x000B, &[0x1C, 0x1D])?;
    }

    write_sst(&mut g, &strings, string_refs);
    record(&mut g, EOF, &[]);

    // Each sheet starts where the one before it ends.
    let mut at = g.len();
    for (p, s) in patch.iter().zip(&sheets) {
        g[*p..*p + 4].copy_from_slice(&(at as u32).to_le_bytes());
        at += s.len();
    }
    let mut stream = g;
    for s in &sheets {
        stream.extend_from_slice(s);
    }
    let props = properties::streams(wb.title.as_deref(), wb.author.as_deref(), wb.company.as_deref());
    let mut all: Vec<(&str, &[u8])> = vec![("Workbook", &stream)];
    all.extend(props.iter().map(|(n, d)| (*n, d.as_slice())));
    let file = crate::cfbwrite::streams(&all)?;
    wb.written = true;
    Ok(file)
}

fn write_name(g: &mut Vec<u8>, name: &str, sheet: u16, flags: u16, rgce: &[u8]) -> Result<()> {
    let (units, wide) = records::units_of(name);
    if units.is_empty() || units.len() > 255 {
        return Err(Error::Invalid(format!("{name:?} cannot be a defined name (1 to 255 characters)")));
    }
    let mut d = Vec::with_capacity(16 + units.len() * 2 + rgce.len());
    d.extend_from_slice(&flags.to_le_bytes());
    d.push(0);
    d.push(units.len() as u8);
    d.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
    d.extend_from_slice(&0u16.to_le_bytes());
    d.extend_from_slice(&sheet.to_le_bytes());
    d.extend_from_slice(&[0, 0, 0, 0]);
    d.push(u8::from(wide));
    records::push_chars(&mut d, &units, wide);
    d.extend_from_slice(rgce);
    record(g, NAME, &d);
    Ok(())
}

/// The shared string table, split into CONTINUE records where it must be, and the index after it that
/// tells Excel where to find every eighth string or so.
fn write_sst(g: &mut Vec<u8>, strings: &[(Vec<u16>, bool)], references: u32) {
    let bucket = strings.len().div_ceil(128).max(8);
    let mut index: Vec<(u32, u16)> = Vec::new();
    let mut current: Vec<u8> = Vec::new();
    current.extend_from_slice(&references.to_le_bytes());
    current.extend_from_slice(&(strings.len() as u32).to_le_bytes());
    let mut id = SST;
    // Where the record being filled starts in the stream.
    let mut start = g.len();
    for (i, (units, wide)) in strings.iter().enumerate() {
        let per = if *wide { 2 } else { 1 };
        // A string's length and flags, and at least one character, stay together.
        let needs = 3 + if units.is_empty() { 0 } else { per };
        if MAX_RECORD - current.len() < needs {
            record(g, id, &current);
            id = records::CONTINUE;
            current = Vec::new();
            start = g.len();
        }
        if i % bucket == 0 {
            index.push(((start + 4 + current.len()) as u32, (4 + current.len()) as u16));
        }
        current.extend_from_slice(&(units.len() as u16).to_le_bytes());
        current.push(u8::from(*wide));
        let mut at = 0;
        loop {
            let fit = ((MAX_RECORD - current.len()) / per).min(units.len() - at);
            records::push_chars(&mut current, &units[at..at + fit], *wide);
            at += fit;
            if at == units.len() {
                break;
            }
            record(g, id, &current);
            id = records::CONTINUE;
            current = vec![u8::from(*wide)];
            start = g.len();
        }
    }
    record(g, id, &current);
    let mut d = (bucket as u16).to_le_bytes().to_vec();
    for (position, within) in index {
        d.extend_from_slice(&position.to_le_bytes());
        d.extend_from_slice(&within.to_le_bytes());
        d.extend_from_slice(&0u16.to_le_bytes());
    }
    record(g, EXTSST, &d);
}
