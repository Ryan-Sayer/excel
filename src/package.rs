//! The package around the sheets: relationships, part names, and the workbook part.

use crate::error::{Result, xml_error};
use crate::xml::{Event, Reader};
use crate::zip::Archive;

pub(crate) const REL_OFFICE_DOCUMENT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
pub(crate) const REL_STRICT_OFFICE_DOCUMENT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

/// One relationship from a `.rels` part.
#[derive(Debug, Clone)]
pub(crate) struct Rel {
    pub id: String,
    pub kind: String,
    /// The target resolved to a part name (no leading slash), or the raw target when external.
    pub target: String,
    pub external: bool,
}

impl Rel {
    /// Whether the relationship type ends with this name (`worksheet`, `sharedStrings`, `table`…),
    /// whichever namespace (transitional or strict) it uses.
    pub fn is(&self, name: &str) -> bool {
        self.kind.rsplit('/').next() == Some(name)
    }
}

/// The `.rels` part that belongs to a part: `xl/workbook.xml` → `xl/_rels/workbook.xml.rels`.
pub(crate) fn rels_path(part: &str) -> String {
    match part.rfind('/') {
        Some(i) => format!("{}/_rels/{}.rels", &part[..i], &part[i + 1..]),
        None => format!("_rels/{part}.rels"),
    }
}

/// Resolves a relationship target against the folder of the part it belongs to.
pub(crate) fn resolve(source_part: &str, target: &str) -> String {
    if target.contains('\\') {
        // Some writers use Windows separators in targets, as they do in part names.
        return resolve(source_part, &target.replace('\\', "/"));
    }
    if let Some(abs) = target.strip_prefix('/') {
        return abs.to_string();
    }
    let mut parts: Vec<&str> = match source_part.rfind('/') {
        Some(i) => source_part[..i].split('/').collect(),
        None => Vec::new(),
    };
    for seg in target.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            s => parts.push(s),
        }
    }
    parts.join("/")
}

/// The relationships of a part; none when it has no `.rels`.
pub(crate) fn read_rels(archive: &Archive, part: &str) -> Result<Vec<Rel>> {
    let path = rels_path(part);
    if !archive.contains(&path) {
        return Ok(Vec::new());
    }
    let bytes = archive.read_xml(&path)?;
    let mut r = Reader::new(&bytes);
    let mut rels = Vec::new();
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"Relationship" => {
                let id = t.attr_str(b"Id").unwrap_or_default().into_owned();
                let kind = t.attr_str(b"Type").unwrap_or_default().into_owned();
                let raw = t.attr_str(b"Target").unwrap_or_default().into_owned();
                let external = t.attr(b"TargetMode").is_some_and(|m| m.eq_ignore_ascii_case(b"External"));
                let target = if external { raw } else { resolve(part, &percent_decode(&raw)) };
                rels.push(Rel { id, kind, target, external });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(rels)
}

fn percent_decode(s: &str) -> String {
    if !s.contains('%') {
        return s.to_string();
    }
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%'
            && i + 2 < b.len()
            && let Ok(v) = u8::from_str_radix(&s[i + 1..i + 3], 16)
        {
            out.push(v);
            i += 3;
            continue;
        }
        out.push(b[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// Whether a sheet shows in Excel's tab bar. A hidden sheet is still read like any other.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Visibility {
    /// A normal tab.
    Visible,
    /// Hidden; Unhide in Excel shows it again. The writer makes these with
    /// [`Worksheet::hide`](crate::write::Worksheet::hide).
    Hidden,
    /// Hidden so only VBA can show it again. The crate reads these but cannot write them.
    VeryHidden,
}

/// What kind of sheet a tab is. Only a [`Worksheet`](SheetKind::Worksheet) has cells to read; asking
/// for the rows or range of any other kind gives [`Error::Unsupported`](crate::Error::Unsupported).
///
/// The enum is `#[non_exhaustive]`, so keep a `_` arm when you match on it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SheetKind {
    /// A normal sheet of cells.
    Worksheet,
    /// A sheet holding one chart and no cells.
    Chart,
    /// An Excel 5 dialog sheet.
    Dialog,
    /// An Excel 4 macro sheet.
    Macro,
    /// A VBA module (only listed in `.xls` files).
    Module,
}

/// A sheet listed in the workbook, from [`Workbook::sheets`](crate::Workbook::sheets).
///
/// ```
/// # use excel::write::Workbook as Writer;
/// # let mut w = Writer::new();
/// # w.add_sheet("Data")?;
/// # let bytes = w.to_bytes()?;
/// let book = excel::Workbook::from_bytes(bytes)?;
/// for sheet in book.sheets() {
///     if sheet.is_worksheet() {
///         println!("{} ({:?})", sheet.name, sheet.visibility);
///     }
/// }
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct SheetInfo {
    /// The tab name.
    pub name: String,
    /// Whether the tab shows.
    pub visibility: Visibility,
    /// What kind of sheet it is. Only worksheets have cells to read.
    pub kind: SheetKind,
    /// The sheet's part, such as `xl/worksheets/sheet1.xml`.
    pub(crate) part: String,
}

impl SheetInfo {
    /// True for a worksheet, the only kind with cells.
    pub fn is_worksheet(&self) -> bool {
        self.kind == SheetKind::Worksheet
    }
}

/// A name defined in the workbook (Formulas › Name Manager), from
/// [`Workbook::defined_names`](crate::Workbook::defined_names).
#[derive(Debug, Clone, PartialEq)]
pub struct DefinedName {
    /// The name.
    pub name: String,
    /// What it refers to, as stored (no leading `=`): usually a range such as `Data!$A$2:$A$9`, but it
    /// may be any formula. [`formula::to_display`](crate::formula::to_display) undoes the stored
    /// spelling of newer functions.
    pub formula: String,
    /// The sheet it is local to, if any (an index into the workbook's sheets).
    pub sheet: Option<usize>,
    /// Hidden names include Excel's own (`_xlnm._FilterDatabase` and the like).
    pub hidden: bool,
}

pub(crate) struct WorkbookPart {
    pub part: String,
    pub sheets: Vec<SheetInfo>,
    pub names: Vec<DefinedName>,
    pub date1904: bool,
    pub rels: Vec<Rel>,
}

/// Finds and reads the workbook part and its relationships.
pub(crate) fn read_workbook(archive: &Archive) -> Result<WorkbookPart> {
    let root = read_rels(archive, "")?;
    let part = root
        .iter()
        .find(|r| r.kind == REL_OFFICE_DOCUMENT || r.kind == REL_STRICT_OFFICE_DOCUMENT)
        .map(|r| r.target.clone())
        .unwrap_or_else(|| "xl/workbook.xml".to_string());
    let rels = read_rels(archive, &part)?;
    let bytes = archive.read_xml(&part)?;
    let mut r = Reader::new(&bytes);
    let mut sheets = Vec::new();
    let mut names = Vec::new();
    let mut date1904 = false;
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"workbookPr" => {
                // Only the real element says: extensions such as `x15:workbookPr` repeat the name without the flag.
                if let Some(v) = t.attr(b"date1904") {
                    date1904 = v == b"1" || v == b"true";
                }
            }
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"sheet" => {
                let name = t.attr_str(b"name").unwrap_or_default().into_owned();
                let id = t.attr_str(b"id").unwrap_or_default();
                let rel = rels.iter().find(|r| r.id == id);
                let visibility = match t.attr(b"state") {
                    Some(b"hidden") => Visibility::Hidden,
                    Some(b"veryHidden") => Visibility::VeryHidden,
                    _ => Visibility::Visible,
                };
                let Some(rel) = rel else {
                    return Err(xml_error(&part, format!("sheet {name:?} points at no part")));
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
                sheets.push(SheetInfo { name, visibility, kind, part: rel.target.clone() });
            }
            Event::Start(t) if t.local_name() == b"definedName" => {
                let name = t.attr_str(b"name").unwrap_or_default().into_owned();
                let sheet = t.attr_str(b"localSheetId").and_then(|v| v.parse().ok());
                let hidden = t.attr(b"hidden").is_some_and(|v| v == b"1" || v == b"true");
                let formula = r.read_text();
                names.push(DefinedName { name, formula, sheet, hidden });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(WorkbookPart { part, sheets, names, date1904, rels })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resolves_targets() {
        assert_eq!(rels_path("xl/workbook.xml"), "xl/_rels/workbook.xml.rels");
        assert_eq!(rels_path(""), "_rels/.rels");
        assert_eq!(resolve("xl/workbook.xml", "worksheets/sheet1.xml"), "xl/worksheets/sheet1.xml");
        assert_eq!(resolve("xl/worksheets/sheet1.xml", "../tables/table1.xml"), "xl/tables/table1.xml");
        assert_eq!(resolve("xl/workbook.xml", "/xl/styles.xml"), "xl/styles.xml");
        assert_eq!(resolve("", "xl/workbook.xml"), "xl/workbook.xml");
    }
}
