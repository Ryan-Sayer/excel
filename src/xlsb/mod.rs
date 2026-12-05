//! Reading Excel binary workbooks (`.xlsb`). The file is a zip package like an `.xlsx`, but each part
//! is a run of binary records instead of XML. The workbook part, shared strings and styles are small and
//! are read when the workbook is opened; a sheet is read **as you ask for it**, a row at a time, straight
//! from the inflated part, so [`Rows`](crate::Rows) streams an `.xlsb` as it does an `.xlsx`.

mod formula;
mod ftab;
mod records;
pub(crate) mod sheet;

use std::collections::HashMap;

use crate::error::{Error, Result};
use crate::package::{DefinedName, Rel, SheetInfo, SheetKind, Visibility, read_rels};
use crate::read::{SharedStrings, Styles};
use crate::zip::Archive;
use records::{Body, Records, bad};

const WB_PROP: u32 = 153;
const BUNDLE_SH: u32 = 156;
const NAME: u32 = 39;
const EXTERN_SHEET: u32 = 362;
const SUP_SELF: u32 = 357;
const SUP_SAME: u32 = 358;
const SUP_BOOK_SRC: u32 = 355;
const SUP_ADDIN: u32 = 667;
const SST_ITEM: u32 = 19;
const FMT: u32 = 44;
const XF: u32 = 47;
const BEGIN_CELL_XFS: u32 = 617;
const END_CELL_XFS: u32 = 618;

/// What a formula needs to be spelled out: the sheet and name lists its tokens point into.
#[derive(Default)]
pub(crate) struct Ctx {
    pub sheet_names: Vec<String>,
    /// What each supporting book (an index in the extern-sheet table) is: true for this workbook.
    sups: Vec<bool>,
    /// The extern-sheet table: (supporting book, first sheet, last sheet).
    xti: Vec<(u32, i32, i32)>,
    /// Defined names, for formulas that use them.
    pub names: Vec<String>,
}

/// What opening an `.xlsb` gives the [`Workbook`](crate::Workbook).
pub(crate) struct XlsbBook {
    pub sheets: Vec<SheetInfo>,
    pub names: Vec<DefinedName>,
    pub date1904: bool,
    pub strings: SharedStrings,
    pub styles: Styles,
    pub ctx: Ctx,
}

/// The workbook part's name when the package's main document is a binary workbook, else `None`. An
/// `.xlsx` is ruled out by looking for `xl/workbook.xml` first, so reading one pays nothing.
pub(crate) fn workbook_part(archive: &Archive) -> Option<String> {
    if archive.contains("xl/workbook.xml") {
        return None;
    }
    let part = read_rels(archive, "")
        .ok()?
        .into_iter()
        .find(|r| r.kind.ends_with("/officeDocument"))
        .map(|r| r.target)
        .unwrap_or_else(|| "xl/workbook.bin".to_string());
    (part.len() > 4 && part[part.len() - 4..].eq_ignore_ascii_case(".bin") && archive.contains(&part)).then_some(part)
}

struct RawName {
    name: String,
    hidden: bool,
    sheet: Option<usize>,
    rgce: Vec<u8>,
    rgcb: Vec<u8>,
}

/// Reads the workbook globals of an `.xlsb` package whose workbook part is `part`.
pub(crate) fn open(archive: &Archive, part: &str) -> Result<XlsbBook> {
    let rels = read_rels(archive, part)?;
    let bytes = archive.read(part)?;
    let mut records = Records::new(bytes.as_slice());
    let mut sheets = Vec::new();
    let mut raw_names: Vec<RawName> = Vec::new();
    let mut date1904 = false;
    let mut ctx = Ctx::default();
    while let Some((id, body)) = records.next()? {
        let mut b = Body::new(body);
        match id {
            WB_PROP => date1904 = b.u32()? & 1 != 0,
            BUNDLE_SH => {
                let state = b.u32()?;
                b.skip(4)?;
                let rel_id = b.nullable_string()?.unwrap_or_default();
                let mut name = String::new();
                b.wide_string(&mut name)?;
                let Some(rel) = rels.iter().find(|r: &&Rel| r.id == rel_id) else {
                    return Err(bad(format!("sheet {name:?} points at no part")));
                };
                let visibility = match state {
                    0 => Visibility::Visible,
                    1 => Visibility::Hidden,
                    _ => Visibility::VeryHidden,
                };
                let kind = if rel.is("worksheet") {
                    SheetKind::Worksheet
                } else if rel.is("chartsheet") {
                    SheetKind::Chart
                } else if rel.is("dialogsheet") {
                    SheetKind::Dialog
                } else if rel.is("xlMacrosheet") || rel.is("xlIntlMacrosheet") {
                    SheetKind::Macro
                } else {
                    SheetKind::Module
                };
                ctx.sheet_names.push(name.clone());
                sheets.push(SheetInfo { name, visibility, kind, part: rel.target.clone() });
            }
            SUP_SELF | SUP_SAME => ctx.sups.push(true),
            SUP_BOOK_SRC | SUP_ADDIN => ctx.sups.push(false),
            EXTERN_SHEET => {
                let n = b.u32()? as usize;
                // Each entry is 12 bytes: the count cannot be more than the record holds.
                for _ in 0..n.min(b.left() / 12) {
                    ctx.xti.push((b.u32()?, b.u32()? as i32, b.u32()? as i32));
                }
            }
            NAME => {
                let flags = b.u32()?;
                b.skip(1)?;
                let itab = b.u32()?;
                let mut name = String::new();
                b.wide_string(&mut name)?;
                let (rgce, rgcb) = sheet::parsed_formula(&mut b).map(|(a, c)| (a.to_vec(), c.to_vec())).unwrap_or_default();
                raw_names.push(RawName { name, hidden: flags & 1 != 0, sheet: (itab != u32::MAX).then_some(itab as usize), rgce, rgcb });
            }
            _ => {}
        }
    }
    ctx.names = raw_names.iter().map(|n| n.name.clone()).collect();
    let names = raw_names
        .into_iter()
        // Excel keeps newer functions as hidden names (`_xlfn.XLOOKUP`); they are not the user's.
        .filter(|n| !(n.hidden && n.name.starts_with("_xl")))
        .map(|n| {
            let mut text = String::new();
            if formula::decode(&ctx, &n.rgce, &n.rgcb, 0, 0, &mut text).is_err() {
                text.clear();
            }
            DefinedName { name: n.name, formula: text, sheet: n.sheet, hidden: n.hidden }
        })
        .collect();

    let strings = match rels.iter().find(|r| r.is("sharedStrings")) {
        Some(rel) if archive.contains(&rel.target) => read_strings(&archive.read(&rel.target)?)?,
        _ => SharedStrings::default(),
    };
    let styles = match rels.iter().find(|r| r.is("styles")) {
        Some(rel) if archive.contains(&rel.target) => read_styles(&archive.read(&rel.target)?)?,
        _ => Styles::default(),
    };
    Ok(XlsbBook { sheets, names, date1904, strings, styles, ctx })
}

fn read_strings(bytes: &[u8]) -> Result<SharedStrings> {
    let mut out = SharedStrings::default();
    let mut records = Records::new(bytes);
    let mut text = String::new();
    while let Some((id, body)) = records.next()? {
        if id == SST_ITEM {
            let mut b = Body::new(body);
            // A flags byte (rich text, phonetic), then the text; the formatting runs after it are not needed.
            b.skip(1)?;
            text.clear();
            b.wide_string(&mut text)?;
            out.push(&text);
        }
    }
    Ok(out)
}

fn read_styles(bytes: &[u8]) -> Result<Styles> {
    let mut records = Records::new(bytes);
    let mut custom: HashMap<u32, String> = HashMap::new();
    let mut xf_formats: Vec<u32> = Vec::new();
    let mut in_cell_xfs = false;
    while let Some((id, body)) = records.next()? {
        let mut b = Body::new(body);
        match id {
            FMT => {
                let ifmt = u32::from(b.u16()?);
                let mut code = String::new();
                b.wide_string(&mut code)?;
                custom.insert(ifmt, code);
            }
            BEGIN_CELL_XFS => in_cell_xfs = true,
            END_CELL_XFS => in_cell_xfs = false,
            XF if in_cell_xfs => {
                b.skip(2)?;
                xf_formats.push(u32::from(b.u16()?));
            }
            _ => {}
        }
    }
    Ok(Styles::from_formats(&custom, xf_formats))
}

/// Refused with this when asked to edit.
pub(crate) fn not_editable() -> Error {
    Error::Unsupported("an Excel binary workbook (.xlsb) can be read but not edited; save it as .xlsx".into())
}
