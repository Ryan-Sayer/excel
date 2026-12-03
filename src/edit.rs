//! Changing an existing workbook in place.
//!
//! Only the parts that change are rewritten, and within a sheet only the rows that change: every
//! other byte (styles, pivot caches, macros, images, extensions this crate knows nothing about) is
//! copied exactly, still compressed. Appending to a table copies each column's style and formula
//! from the rows already there, grows the table, and stretches conditional formats that covered the
//! whole table.

use std::collections::{BTreeMap, HashMap};
use std::path::Path;

use memchr::memmem;

use crate::cell::{Area, MAX_COL, MAX_ROW, push_cell_name, push_u32};
use crate::error::{Error, Result};
use crate::escape::{escape_into, escape_plain_into};
use crate::package::{WorkbookPart, read_rels, read_workbook};
use crate::read::{Table, format_number, parse_table};
use crate::xml::{Event, Reader, local};
use crate::zip::{Archive, Item, NewPart, write_package};

/// A value to put in a cell when editing.
#[derive(Debug, Clone, PartialEq)]
pub enum NewValue {
    /// A number.
    Number(f64),
    /// Text.
    Text(String),
    /// A date as an Excel serial number ([`crate::date::serial`]).
    Date(f64),
    /// TRUE or FALSE.
    Bool(bool),
    /// A formula as typed in Excel (`=SUM(A1:A3)`); the cell shows its result once Excel recalculates.
    Formula(String),
    /// Nothing (the cell keeps its format).
    Blank,
}

impl From<f64> for NewValue {
    fn from(n: f64) -> Self {
        NewValue::Number(n)
    }
}
impl From<i64> for NewValue {
    fn from(n: i64) -> Self {
        NewValue::Number(n as f64)
    }
}
impl From<&str> for NewValue {
    fn from(s: &str) -> Self {
        NewValue::Text(s.to_string())
    }
}
impl From<String> for NewValue {
    fn from(s: String) -> Self {
        NewValue::Text(s)
    }
}
impl From<bool> for NewValue {
    fn from(b: bool) -> Self {
        NewValue::Bool(b)
    }
}
impl<T: Into<NewValue>> From<Option<T>> for NewValue {
    fn from(v: Option<T>) -> Self {
        v.map_or(NewValue::Blank, Into::into)
    }
}

/// One new table row: values by column heading. Columns left out take the column's formula when
/// it has one, and are left empty otherwise.
#[derive(Debug, Clone, Default)]
pub struct TableAppend {
    values: Vec<(String, NewValue)>,
}

impl TableAppend {
    /// An empty row.
    pub fn new() -> Self {
        TableAppend::default()
    }

    /// Sets a column's value.
    pub fn set(mut self, column: &str, value: impl Into<NewValue>) -> Self {
        self.values.push((column.to_string(), value.into()));
        self
    }
}

/// Refuses what Excel cannot open: numbers that are not finite and text longer than a cell holds.
fn check_value(value: &NewValue) -> Result<()> {
    match value {
        NewValue::Number(n) | NewValue::Date(n) if !n.is_finite() => Err(Error::Invalid(format!("{n} cannot be stored in a cell"))),
        NewValue::Text(s) if s.chars().count() > 32_767 => Err(Error::Invalid("text over 32,767 characters".into())),
        _ => Ok(()),
    }
}

#[derive(Debug, Clone)]
struct CellEdit {
    value: NewValue,
    /// The style to give the cell; `None` keeps the style the cell already has.
    style: Option<u32>,
    /// Dynamic-array metadata index, copied from cells above.
    cm: Option<String>,
    /// For formulas: the stored text, already translated.
    stored: Option<String>,
}

/// A workbook opened for editing.
pub struct Editor {
    archive: Archive,
    wb: WorkbookPart,
    appends: Vec<(String, TableAppend)>,
    cells: Vec<(String, u32, u16, NewValue)>,
}

impl Editor {
    /// Opens a workbook for editing. Nothing changes on disk until [`Editor::save`].
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_bytes(std::fs::read(path)?)
    }

    /// Edits a workbook held in memory.
    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        Self::from_bytes_inner(bytes, None)
    }

    /// Opens a password-protected `.xlsx` or `.xlsm` for editing. A workbook with no password opens as
    /// it would with [`Editor::open`].
    ///
    /// **The edited workbook is saved without a password.** Writing encrypted files is not supported,
    /// so [`Editor::save`] and [`Editor::to_bytes`] give a plain workbook and the original stays
    /// locked on disk. Protect the result again yourself if it must stay private.
    #[cfg(feature = "encryption")]
    pub fn open_with_password(path: impl AsRef<Path>, password: &str) -> Result<Self> {
        Self::from_bytes_with_password(std::fs::read(path)?, password)
    }

    /// Edits a password-protected workbook held in memory. The result is saved without a password; see
    /// [`Editor::open_with_password`].
    #[cfg(feature = "encryption")]
    pub fn from_bytes_with_password(bytes: Vec<u8>, password: &str) -> Result<Self> {
        Self::from_bytes_inner(bytes, Some(password))
    }

    fn from_bytes_inner(bytes: Vec<u8>, password: Option<&str>) -> Result<Self> {
        #[cfg(not(feature = "encryption"))]
        let _ = password;
        #[cfg(feature = "encryption")]
        let bytes = match crate::xls::cfb::Compound::open(&bytes) {
            Ok(cf) if crate::crypto::is_encrypted_package(&cf) => crate::crypto::open_package(&cf, password)?,
            _ => bytes,
        };
        if crate::xls::is_compound(&bytes) && !crate::xls::is_encrypted_package(&bytes) {
            return Err(Error::Unsupported("an Excel 97–2003 workbook (.xls) can be read but not edited; save it as .xlsx".into()));
        }
        let archive = Archive::new(bytes)?;
        let wb = read_workbook(&archive)?;
        Ok(Editor { archive, wb, appends: Vec::new(), cells: Vec::new() })
    }

    /// The tables in the workbook, as they are before any edit.
    pub fn tables(&self) -> Result<Vec<Table>> {
        let mut out = Vec::new();
        for sheet in &self.wb.sheets {
            for rel in read_rels(&self.archive, &sheet.part)?.iter().filter(|r| r.is("table") && !r.external) {
                out.push(parse_table(&self.archive.read(&rel.target)?, &rel.target, sheet)?);
            }
        }
        Ok(out)
    }

    /// Adds a row to the bottom of a table. Rows are added in the order given.
    pub fn append(&mut self, table: &str, row: TableAppend) -> Result<&mut Self> {
        let t =
            self.tables()?.into_iter().find(|t| t.name.eq_ignore_ascii_case(table)).ok_or_else(|| Error::NoSuchTable(table.to_string()))?;
        for (column, value) in &row.values {
            if t.column(column).is_none() {
                return Err(Error::NoSuchColumn { table: t.name.clone(), column: column.clone() });
            }
            check_value(value)?;
        }
        if t.area.last_row as u64 + 1 > MAX_ROW as u64 {
            return Err(Error::Invalid("the table already reaches the last row of the sheet".into()));
        }
        if t.totals_rows > 0 {
            return Err(Error::Unsupported(format!("table {} has a totals row; adding rows above it is not supported yet", t.name)));
        }
        self.appends.push((t.name, row));
        Ok(self)
    }

    /// Sets one cell (zero-based row and column). The cell keeps its style; an empty cell takes the
    /// style of its row or column, as typing in Excel does.
    pub fn set_cell(&mut self, sheet: &str, row: u32, col: u16, value: impl Into<NewValue>) -> Result<&mut Self> {
        if !self.wb.sheets.iter().any(|s| s.name == sheet) {
            return Err(Error::NoSuchSheet(sheet.to_string()));
        }
        if row > MAX_ROW || col > MAX_COL {
            return Err(Error::Invalid(format!("{} is outside the sheet", crate::cell::cell_name(row, col))));
        }
        let value = value.into();
        check_value(&value)?;
        self.cells.push((sheet.to_string(), row, col, value));
        Ok(self)
    }

    /// Writes the edited workbook to `path` (which may be the file it came from: it is written to a
    /// temporary file beside it first and then swapped in, so a failure never leaves half a file).
    pub fn save(&self, path: impl AsRef<Path>) -> Result<()> {
        let path = path.as_ref();
        let bytes = self.to_bytes()?;
        let dir = path.parent().filter(|p| !p.as_os_str().is_empty()).unwrap_or(Path::new("."));
        let name = path.file_name().and_then(|n| n.to_str()).unwrap_or("workbook.xlsx");
        let temp = dir.join(format!(".{name}.excel-{}.tmp", std::process::id()));
        std::fs::write(&temp, bytes)?;
        if let Err(e) = std::fs::rename(&temp, path) {
            let _ = std::fs::remove_file(&temp);
            return Err(e.into());
        }
        Ok(())
    }

    /// The edited workbook as bytes.
    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        let mut replaced: HashMap<String, Vec<u8>> = HashMap::new();
        let mut sheet_xml: HashMap<String, Vec<u8>> = HashMap::new();
        let mut edits: HashMap<String, BTreeMap<u32, BTreeMap<u16, CellEdit>>> = HashMap::new();
        let mut grows: HashMap<String, Vec<(Area, u32)>> = HashMap::new(); // sheet part → (old table area, new last row)
        let tables = self.tables()?;

        // Table appends become cell edits, styled and filled like the rows above them.
        let mut by_table: Vec<(String, Vec<&TableAppend>)> = Vec::new();
        for (name, row) in &self.appends {
            match by_table.iter_mut().find(|(n, _)| n == name) {
                Some((_, rows)) => rows.push(row),
                None => by_table.push((name.clone(), vec![row])),
            }
        }
        for (name, rows) in by_table {
            let table = tables.iter().find(|t| t.name == name).expect("checked in append");
            if !sheet_xml.contains_key(&table.sheet_part) {
                sheet_xml.insert(table.sheet_part.clone(), self.archive.read(&table.sheet_part)?);
            }
            let xml = &sheet_xml[&table.sheet_part];
            let index = RowIndex::build(xml)?;
            let template = Template::from_rows(xml, &index, table)?;
            let old_last = table.area.last_row;
            let first_data = table.area.first_row + table.header_rows;
            if index.rows.iter().any(|r| {
                r.number > old_last
                    && r.number <= old_last + rows.len() as u32
                    && index.row_has_cells_in(xml, r, table.area.first_col, table.area.last_col)
            }) {
                return Err(Error::Unsupported(format!("there are cells below table {} where the new rows would go", table.name)));
            }
            let sheet_edits = edits.entry(table.sheet_part.clone()).or_default();
            for (k, row) in rows.iter().enumerate() {
                let r = old_last + 1 + k as u32;
                let cells = sheet_edits.entry(r).or_default();
                for (i, column) in table.columns.iter().enumerate() {
                    let col = table.area.first_col + i as u16;
                    let given = row.values.iter().rev().find(|(c, _)| c.eq_ignore_ascii_case(&column.name)).map(|(_, v)| v.clone());
                    let t = &template.columns[i];
                    let edit = match given {
                        Some(NewValue::Formula(f)) => {
                            let tr = crate::formula::to_file(&f, Some(&table.name));
                            CellEdit {
                                value: NewValue::Formula(f),
                                style: Some(t.formula_style.unwrap_or(t.value_style)),
                                cm: tr.dynamic.then(|| t.cm.clone().unwrap_or_else(|| "1".into())),
                                stored: Some(tr.text),
                            }
                        }
                        Some(v) => CellEdit { value: v, style: Some(t.value_style), cm: None, stored: None },
                        // Only a table's calculated columns fill themselves; a formula someone typed into
                        // the last row of an ordinary column is that row's business.
                        None => match &column.formula {
                            Some(f) => {
                                // Excel reads a calculated column's relative references from the first data row.
                                let stored = crate::formula::shift(f, r as i64 - first_data as i64, 0);
                                CellEdit {
                                    value: NewValue::Formula(stored.clone()),
                                    style: Some(t.formula_style.unwrap_or(t.value_style)),
                                    cm: t.cm.clone(),
                                    stored: Some(stored),
                                }
                            }
                            None => {
                                if t.value_style == 0 {
                                    continue;
                                }
                                CellEdit { value: NewValue::Blank, style: Some(t.value_style), cm: None, stored: None }
                            }
                        },
                    };
                    cells.insert(col, edit);
                }
            }
            grows.entry(table.sheet_part.clone()).or_default().push((table.area, old_last + rows.len() as u32));
            replaced
                .insert(table.part.clone(), grow_table_xml(&self.archive.read(&table.part)?, table.area, old_last + rows.len() as u32)?);
        }

        for (sheet, row, col, value) in &self.cells {
            let part = self.wb.sheets.iter().find(|s| &s.name == sheet).expect("checked in set_cell").part.clone();
            if !sheet_xml.contains_key(&part) {
                sheet_xml.insert(part.clone(), self.archive.read(&part)?);
            }
            let table = tables.iter().find(|t| t.sheet_part == part && t.area.contains(*row, *col));
            let stored = match value {
                NewValue::Formula(f) => Some(crate::formula::to_file(f, table.map(|t| t.name.as_str()))),
                _ => None,
            };
            let cm = stored.as_ref().filter(|t| t.dynamic).map(|_| "1".to_string());
            edits
                .entry(part)
                .or_default()
                .entry(*row)
                .or_default()
                .insert(*col, CellEdit { value: value.clone(), style: None, cm, stored: stored.map(|t| t.text) });
        }

        let mut needs_metadata = false;
        for (part, rows) in &edits {
            let xml = &sheet_xml[part];
            needs_metadata |= rows.values().flat_map(|r| r.values()).any(|e| e.cm.is_some());
            let new = splice_sheet(xml, rows, grows.get(part).map(Vec::as_slice).unwrap_or(&[]))?;
            replaced.insert(part.clone(), new);
        }

        let mut removed: Vec<String> = Vec::new();
        if !edits.is_empty() {
            // The new cells have no calculated results yet: have Excel recalculate on opening. The
            // calculation chain lists formula cells; Excel rebuilds it, so drop it rather than let it
            // go stale.
            replaced.insert(self.wb.part.clone(), full_calc_on_load(&self.archive.read(&self.wb.part)?));
            if let Some(rel) = self.wb.rels.iter().find(|r| r.is("calcChain")) {
                removed.push(rel.target.clone());
                let rels_part = crate::package::rels_path(&self.wb.part);
                replaced.insert(rels_part.clone(), drop_relationship(&self.archive.read(&rels_part)?, &rel.id));
                let ct = self.archive.read("[Content_Types].xml")?;
                replaced.insert("[Content_Types].xml".into(), drop_override(&ct, &rel.target));
            }
            if needs_metadata && !self.wb.rels.iter().any(|r| r.is("sheetMetadata")) {
                return Err(Error::Unsupported("these formulas need dynamic-array metadata, which this workbook does not have yet".into()));
            }
        }

        let mut items: Vec<Item<'_>> = Vec::new();
        for entry in self.archive.entries() {
            if removed.iter().any(|r| r.eq_ignore_ascii_case(&entry.name)) {
                continue;
            }
            match replaced.remove(&entry.name) {
                Some(bytes) => items.push(Item::New(NewPart::whole(entry.name.clone(), bytes))),
                None => items.push(Item::Copy(&self.archive, entry)),
            }
        }
        write_package(items, 6)
    }
}

/// Where each row of a sheet's XML is.
struct RowIndex {
    /// `<sheetData>` content: from just after its start tag to its end tag.
    data_start: usize,
    data_end: usize,
    rows: Vec<RowSpan>,
    row_open: Vec<u8>,
    /// `<sheetData/>`: the sheet has no rows; `data_start..data_end` is that empty tag.
    self_closing: bool,
}

#[derive(Debug, Clone, Copy)]
struct RowSpan {
    number: u32,
    start: usize,
    end: usize,
}

impl RowIndex {
    fn build(xml: &[u8]) -> Result<Self> {
        let bad = |m: &str| crate::error::xml_error("worksheet", m);
        let at = memmem::find(xml, b"sheetData").ok_or_else(|| bad("no sheetData"))?;
        let lt = xml[..at].iter().rposition(|&b| b == b'<').ok_or_else(|| bad("no sheetData"))?;
        let prefix = xml[lt + 1..at].to_vec();
        let gt = at + memchr::memchr(b'>', &xml[at..]).ok_or_else(|| bad("sheetData cut short"))?;
        let row_open = [b"<".as_slice(), &prefix, b"row"].concat();
        if xml[gt - 1] == b'/' {
            // <sheetData/>: no rows at all
            return Ok(RowIndex { data_start: lt, data_end: gt + 1, rows: Vec::new(), row_open, self_closing: true });
        }
        let data_start = gt + 1;
        let close = [b"</".as_slice(), &prefix, b"sheetData"].concat();
        let data_end = data_start + memmem::find(&xml[data_start..], &close).ok_or_else(|| bad("sheetData never closes"))?;
        let mut rows = Vec::new();
        let mut next = 0u32;
        let finder = memmem::Finder::new(&row_open);
        let body = &xml[data_start..data_end];
        let starts: Vec<usize> = finder
            .find_iter(body)
            .filter(|&i| matches!(body.get(i + row_open.len()), Some(b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n')))
            .collect();
        for (k, &s) in starts.iter().enumerate() {
            let end = starts.get(k + 1).copied().unwrap_or(body.len());
            let tag_end = s + memchr::memchr(b'>', &body[s..]).unwrap_or(0);
            let mut r = Reader::new(&body[s..=tag_end.min(body.len() - 1)]);
            let number = match r.next() {
                Event::Start(t) | Event::Empty(t) => {
                    t.attr(b"r").and_then(|v| std::str::from_utf8(v).ok()?.parse::<u32>().ok()).and_then(|n| n.checked_sub(1))
                }
                _ => None,
            }
            .unwrap_or(next);
            next = number.saturating_add(1);
            rows.push(RowSpan { number, start: data_start + s, end: data_start + end });
        }
        Ok(RowIndex { data_start, data_end, rows, row_open, self_closing: false })
    }

    fn find(&self, number: u32) -> Result<usize, usize> {
        self.rows.binary_search_by_key(&number, |r| r.number)
    }

    fn row_has_cells_in(&self, xml: &[u8], row: &RowSpan, first: u16, last: u16) -> bool {
        parse_cells(&xml[row.start..row.end]).iter().any(|c| (first..=last).contains(&c.col))
    }
}

/// A cell as found in the sheet XML.
#[derive(Debug, Clone)]
struct FoundCell {
    col: u16,
    start: usize,
    end: usize,
    style: u32,
    cm: Option<String>,
    formula: Option<String>,
    shared_si: Option<u32>,
}

/// The `<c>` elements of one row's XML, with their byte spans relative to `row`.
fn parse_cells(row: &[u8]) -> Vec<FoundCell> {
    let mut out = Vec::new();
    let mut r = Reader::new(row);
    let mut next_col = 0u16;
    loop {
        let before = r.position();
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"c" => {
                let empty = matches!(row.get(r.position().wrapping_sub(2)), Some(b'/'));
                let col = t.attr(b"r").and_then(|a| crate::cell::parse_cell_bytes(a).map(|(_, c)| c)).unwrap_or(next_col);
                next_col = col + 1;
                let style = t.attr(b"s").and_then(|v| std::str::from_utf8(v).ok()?.parse().ok()).unwrap_or(0);
                let cm = t.attr_str(b"cm").map(|c| c.into_owned());
                let mut formula = None;
                let mut shared_si = None;
                if !empty {
                    loop {
                        match r.next() {
                            Event::Start(f) if f.local_name() == b"f" => {
                                if f.attr(b"t") == Some(b"shared") {
                                    shared_si = f.attr(b"si").and_then(|v| std::str::from_utf8(v).ok()?.parse().ok());
                                }
                                formula = Some(r.read_text());
                            }
                            Event::Empty(f) if f.local_name() == b"f" => {
                                if f.attr(b"t") == Some(b"shared") {
                                    shared_si = f.attr(b"si").and_then(|v| std::str::from_utf8(v).ok()?.parse().ok());
                                }
                                formula = Some(String::new());
                            }
                            Event::Start(_) => r.skip_element(),
                            Event::End(n) if local(n) == b"c" => break,
                            Event::Eof => break,
                            _ => {}
                        }
                    }
                }
                out.push(FoundCell { col, start: before, end: r.position(), style, cm, formula, shared_si });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

/// How each table column's new cells should look, learned from the rows already there.
struct Template {
    columns: Vec<ColumnTemplate>,
}

#[derive(Default, Clone)]
struct ColumnTemplate {
    value_style: u32,
    formula_style: Option<u32>,
    cm: Option<String>,
    /// A formula found in the column (spelled out), and the row it came from.
    formula: Option<String>,
    formula_row: u32,
}

impl Template {
    fn from_rows(xml: &[u8], index: &RowIndex, table: &Table) -> Result<Self> {
        let width = table.columns.len();
        let mut cols: Vec<ColumnTemplate> = vec![ColumnTemplate::default(); width];
        let mut seen_value = vec![false; width];
        let mut seen_formula = vec![false; width];
        let Some(data) = table.data_area() else { return Ok(Template { columns: cols }) };
        let upto = match index.find(data.last_row) {
            Ok(i) => i + 1,
            Err(i) => i,
        };
        let mut shared_needed: Vec<(usize, u32, u32)> = Vec::new(); // (column, si, row)
        // Up to 200 rows back is plenty to find each column's usual look.
        for span in index.rows[..upto].iter().rev().take(200) {
            if span.number < data.first_row {
                break;
            }
            for c in parse_cells(&xml[span.start..span.end]) {
                if c.col < table.area.first_col || c.col > table.area.last_col {
                    continue;
                }
                let i = (c.col - table.area.first_col) as usize;
                match &c.formula {
                    Some(f) if !seen_formula[i] => {
                        seen_formula[i] = true;
                        cols[i].formula_style = Some(c.style);
                        cols[i].cm = c.cm.clone();
                        cols[i].formula_row = span.number;
                        if f.is_empty() {
                            if let Some(si) = c.shared_si {
                                shared_needed.push((i, si, span.number));
                            }
                        } else {
                            cols[i].formula = Some(f.clone());
                        }
                    }
                    None if !seen_value[i] => {
                        seen_value[i] = true;
                        cols[i].value_style = c.style;
                    }
                    _ => {}
                }
            }
            if seen_value.iter().zip(&seen_formula).all(|(v, f)| *v || *f) && span.number + 200 < data.last_row {
                break;
            }
        }
        for (i, t) in cols.iter_mut().enumerate() {
            if !seen_value[i] {
                t.value_style = t.formula_style.unwrap_or(0);
            }
        }
        // A shared formula's child has no text of its own: find its master and shift it.
        for (i, si, row) in shared_needed {
            if let Some((text, mrow, mcol)) = find_shared_master(xml, index, si) {
                let col = table.area.first_col + i as u16;
                cols[i].formula = Some(crate::formula::shift(&text, row as i64 - mrow as i64, col as i64 - mcol as i64));
            }
        }
        Ok(Template { columns: cols })
    }
}

fn find_shared_master(xml: &[u8], index: &RowIndex, si: u32) -> Option<(String, u32, u16)> {
    let needle = format!("si=\"{si}\"");
    for at in memmem::find_iter(&xml[index.data_start..index.data_end], needle.as_bytes()) {
        let abs = index.data_start + at;
        let row = match index.rows.binary_search_by(|r| {
            if r.end <= abs {
                std::cmp::Ordering::Less
            } else if r.start > abs {
                std::cmp::Ordering::Greater
            } else {
                std::cmp::Ordering::Equal
            }
        }) {
            Ok(i) => index.rows[i],
            Err(_) => continue,
        };
        for c in parse_cells(&xml[row.start..row.end]) {
            if c.shared_si == Some(si) && c.formula.as_deref().is_some_and(|f| !f.is_empty()) {
                return Some((c.formula.unwrap(), row.number, c.col));
            }
        }
    }
    None
}

fn open_tag(out: &mut Vec<u8>, prefix: &[u8], name: &[u8]) {
    out.push(b'<');
    out.extend_from_slice(prefix);
    out.extend_from_slice(name);
}

fn close_tag(out: &mut Vec<u8>, prefix: &[u8], name: &[u8]) {
    out.extend_from_slice(b"</");
    out.extend_from_slice(prefix);
    out.extend_from_slice(name);
    out.push(b'>');
}

/// One cell. `prefix` is the namespace prefix the sheet's elements use (`x:` or nothing).
fn cell_xml(out: &mut Vec<u8>, row: u32, col: u16, style: u32, edit: &CellEdit, prefix: &[u8]) {
    open_tag(out, prefix, b"c");
    out.extend_from_slice(b" r=\"");
    push_cell_name(out, row, col);
    out.push(b'"');
    if style != 0 {
        out.extend_from_slice(b" s=\"");
        push_u32(out, style);
        out.push(b'"');
    }
    match &edit.value {
        NewValue::Number(n) | NewValue::Date(n) => {
            out.push(b'>');
            open_tag(out, prefix, b"v");
            out.push(b'>');
            out.extend_from_slice(format_number(*n).as_bytes());
            close_tag(out, prefix, b"v");
            close_tag(out, prefix, b"c");
        }
        NewValue::Text(s) => {
            out.extend_from_slice(b" t=\"inlineStr\">");
            open_tag(out, prefix, b"is");
            out.push(b'>');
            open_tag(out, prefix, b"t");
            if s.starts_with(char::is_whitespace) || s.ends_with(char::is_whitespace) {
                out.extend_from_slice(b" xml:space=\"preserve\"");
            }
            out.push(b'>');
            escape_into(out, s);
            close_tag(out, prefix, b"t");
            close_tag(out, prefix, b"is");
            close_tag(out, prefix, b"c");
        }
        NewValue::Bool(b) => {
            out.extend_from_slice(b" t=\"b\">");
            open_tag(out, prefix, b"v");
            out.extend_from_slice(if *b { b">1" } else { b">0" });
            close_tag(out, prefix, b"v");
            close_tag(out, prefix, b"c");
        }
        NewValue::Blank => out.extend_from_slice(b"/>"),
        NewValue::Formula(_) => {
            let text = edit.stored.as_deref().unwrap_or_default();
            if let Some(cm) = &edit.cm {
                out.extend_from_slice(b" cm=\"");
                out.extend_from_slice(cm.as_bytes());
                out.push(b'"');
            }
            out.push(b'>');
            open_tag(out, prefix, b"f");
            if edit.cm.is_some() {
                out.extend_from_slice(b" t=\"array\" ref=\"");
                push_cell_name(out, row, col);
                out.push(b'"');
            }
            out.push(b'>');
            escape_plain_into(out, text);
            close_tag(out, prefix, b"f");
            close_tag(out, prefix, b"c");
        }
    }
}

/// `<col>` ranges with a style, from the sheet's `<cols>`: (first column, last column, style).
fn column_styles(head: &[u8]) -> Vec<(u16, u16, u32)> {
    let mut out = Vec::new();
    let Some(at) = memmem::find(head, b"cols>") else { return out };
    let mut r = Reader::new(&head[at.saturating_sub(1)..]);
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"col" => {
                let num = |k: &[u8]| t.attr(k).and_then(|v| std::str::from_utf8(v).ok()?.parse::<u32>().ok());
                if let (Some(min), Some(max), Some(style)) = (num(b"min"), num(b"max"), num(b"style")) {
                    out.push((min.saturating_sub(1).min(65_535) as u16, max.saturating_sub(1).min(65_535) as u16, style));
                }
            }
            Event::End(n) if local(n) == b"cols" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

/// The style a new cell with no style of its own takes: its row's when the row is formatted, else its column's.
fn inherited_style(cols: &[(u16, u16, u32)], row_style: Option<u32>, col: u16) -> u32 {
    row_style.or_else(|| cols.iter().find(|(a, b, _)| (*a..=*b).contains(&col)).map(|c| c.2)).unwrap_or(0)
}

/// The style of a row that has `customFormat`, from its start tag.
fn row_style_of(tag: &[u8]) -> Option<u32> {
    let mut r = Reader::new(tag);
    let (Event::Start(t) | Event::Empty(t)) = r.next() else { return None };
    let on = t.attr(b"customFormat").is_some_and(|v| matches!(v, b"1" | b"true"));
    if !on { None } else { t.attr(b"s").and_then(|v| std::str::from_utf8(v).ok()?.parse().ok()) }
}

/// Rewrites the rows that change and leaves every other byte alone.
fn splice_sheet(xml: &[u8], edits: &BTreeMap<u32, BTreeMap<u16, CellEdit>>, grows: &[(Area, u32)]) -> Result<Vec<u8>> {
    let index = RowIndex::build(xml)?;
    let mut out: Vec<u8> = Vec::with_capacity(xml.len() + edits.len() * 400);
    let (mut min_row, mut max_row, mut min_col, mut max_col) = (u32::MAX, 0u32, u16::MAX, 0u16);
    for (&r, cells) in edits {
        min_row = min_row.min(r);
        max_row = max_row.max(r);
        for &c in cells.keys() {
            min_col = min_col.min(c);
            max_col = max_col.max(c);
        }
    }
    // Before the rows: grow <dimension> to take in the new cells.
    let head = &xml[..index.data_start];
    let cols = column_styles(head);
    out.extend_from_slice(&grow_dimension(head, min_row, max_row, min_col, max_col));
    let prefix = index.row_open[1..index.row_open.len() - 3].to_vec();
    let mut row_buf = Vec::new();
    if index.self_closing {
        // <sheetData/> becomes a real element holding the new rows.
        out.push(b'<');
        out.extend_from_slice(&prefix);
        out.extend_from_slice(b"sheetData>");
        for (&r, cells) in edits {
            new_row(&mut row_buf, r, cells, &prefix, &cols);
            out.extend_from_slice(&row_buf);
        }
        out.extend_from_slice(b"</");
        out.extend_from_slice(&prefix);
        out.extend_from_slice(b"sheetData>");
        out.extend_from_slice(&stretch_sqrefs(&xml[index.data_end..], grows));
        return Ok(out);
    }
    let mut cursor = index.data_start;
    for (&r, cells) in edits {
        match index.find(r) {
            Ok(i) => {
                let span = index.rows[i];
                out.extend_from_slice(&xml[cursor..span.start]);
                rewrite_row(&mut row_buf, &xml[span.start..span.end], r, cells, &prefix, &cols)?;
                out.extend_from_slice(&row_buf);
                cursor = span.end;
            }
            Err(i) => {
                let at = index.rows.get(i).map_or(index.data_end, |s| s.start);
                out.extend_from_slice(&xml[cursor..at]);
                new_row(&mut row_buf, r, cells, &prefix, &cols);
                out.extend_from_slice(&row_buf);
                cursor = at;
            }
        }
    }
    // After the rows: stretch conditional formats and validations that covered a whole table.
    let tail_start = cursor;
    let tail = &xml[tail_start..];
    let data_end_rel = index.data_end.saturating_sub(tail_start);
    out.extend_from_slice(&tail[..data_end_rel]);
    out.extend_from_slice(&stretch_sqrefs(&tail[data_end_rel..], grows));
    Ok(out)
}

fn new_row(out: &mut Vec<u8>, r: u32, cells: &BTreeMap<u16, CellEdit>, prefix: &[u8], cols: &[(u16, u16, u32)]) {
    out.clear();
    out.push(b'<');
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row r=\"");
    push_u32(out, r + 1);
    out.extend_from_slice(b"\">");
    for (&c, edit) in cells {
        cell_xml(out, r, c, edit.style.unwrap_or_else(|| inherited_style(cols, None, c)), edit, prefix);
    }
    out.extend_from_slice(b"</");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row>");
}

fn rewrite_row(
    out: &mut Vec<u8>,
    row: &[u8],
    r: u32,
    cells: &BTreeMap<u16, CellEdit>,
    prefix: &[u8],
    cols: &[(u16, u16, u32)],
) -> Result<()> {
    out.clear();
    // Trailing whitespace after </row> belongs to the gap, not the row.
    let trimmed_len = row.iter().rposition(|b| !b.is_ascii_whitespace()).map_or(0, |i| i + 1);
    let (row, gap) = row.split_at(trimmed_len);
    let found = parse_cells(row);
    for c in &found {
        if cells.contains_key(&c.col) && c.formula.as_deref().is_some_and(|f| !f.is_empty()) && c.shared_si.is_some() {
            return Err(Error::Unsupported(format!(
                "{} holds the formula other cells share; changing it is not supported yet",
                crate::cell::cell_name(r, c.col)
            )));
        }
    }
    // The row's own start tag, without spans (they would be stale).
    let tag_end = memchr::memchr(b'>', row).unwrap_or(0);
    let self_closing = row[tag_end - 1] == b'/';
    let tag = &row[..if self_closing { tag_end - 1 } else { tag_end }];
    let row_style = row_style_of(&row[..=tag_end]);
    let new_style = |col: u16, edit: &CellEdit| edit.style.unwrap_or_else(|| inherited_style(cols, row_style, col));
    out.extend_from_slice(&drop_attr(tag, b"spans"));
    out.push(b'>');
    let mut pending = cells.iter().peekable();
    for c in &found {
        while let Some(&(&col, edit)) = pending.peek() {
            if col >= c.col {
                break;
            }
            cell_xml(out, r, col, new_style(col, edit), edit, prefix);
            pending.next();
        }
        match pending.peek() {
            Some(&(&col, edit)) if col == c.col => {
                cell_xml(out, r, col, edit.style.unwrap_or(c.style), edit, prefix);
                pending.next();
            }
            _ => out.extend_from_slice(&row[c.start..c.end]),
        }
    }
    for (&col, edit) in pending {
        cell_xml(out, r, col, new_style(col, edit), edit, prefix);
    }
    out.extend_from_slice(b"</");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row>");
    out.extend_from_slice(gap);
    Ok(())
}

/// A start tag with one attribute taken out.
fn drop_attr(tag: &[u8], name: &[u8]) -> Vec<u8> {
    let mut pat = b" ".to_vec();
    pat.extend_from_slice(name);
    pat.extend_from_slice(b"=\"");
    match memmem::find(tag, &pat) {
        Some(at) => {
            let value_start = at + pat.len();
            let close = value_start + memchr::memchr(b'"', &tag[value_start..]).unwrap_or(0);
            [&tag[..at], &tag[close + 1..]].concat()
        }
        None => tag.to_vec(),
    }
}

fn grow_dimension(head: &[u8], min_row: u32, max_row: u32, min_col: u16, max_col: u16) -> Vec<u8> {
    let Some(at) = memmem::find(head, b"dimension ref=\"") else { return head.to_vec() };
    let start = at + 15;
    let Some(len) = memchr::memchr(b'"', &head[start..]) else { return head.to_vec() };
    let old = std::str::from_utf8(&head[start..start + len]).ok().and_then(|s| Area::parse(s).ok());
    let new = match old {
        Some(a) => Area::new(a.first_row.min(min_row), a.first_col.min(min_col), a.last_row.max(max_row), a.last_col.max(max_col)),
        None => Area::new(min_row, min_col, max_row, max_col),
    };
    [&head[..start], new.name().as_bytes(), &head[start + len..]].concat()
}

/// Conditional formats and data validations that ran exactly to a table's last row now run to its
/// new last row.
fn stretch_sqrefs(tail: &[u8], grows: &[(Area, u32)]) -> Vec<u8> {
    if grows.is_empty() {
        return tail.to_vec();
    }
    let mut out = Vec::with_capacity(tail.len() + 64);
    let mut cursor = 0;
    for at in memmem::find_iter(tail, b"sqref=\"") {
        let start = at + 7;
        let Some(len) = memchr::memchr(b'"', &tail[start..]) else { continue };
        let Ok(list) = std::str::from_utf8(&tail[start..start + len]) else { continue };
        let mut changed = false;
        let stretched: Vec<String> = list
            .split_whitespace()
            .map(|piece| match Area::parse(piece) {
                Ok(mut a) => {
                    for (table, new_last) in grows {
                        let data_first = table.first_row + 1;
                        if a.last_row == table.last_row
                            && a.first_row >= table.first_row
                            && a.first_row <= data_first
                            && a.first_col <= table.last_col
                            && a.last_col >= table.first_col
                        {
                            a.last_row = *new_last;
                            changed = true;
                        }
                    }
                    a.name()
                }
                Err(_) => piece.to_string(),
            })
            .collect();
        if changed {
            out.extend_from_slice(&tail[cursor..start]);
            out.extend_from_slice(stretched.join(" ").as_bytes());
            cursor = start + len;
        }
    }
    out.extend_from_slice(&tail[cursor..]);
    out
}

/// The table part with its range (and its filter's range) grown to `new_last`.
fn grow_table_xml(xml: &[u8], area: Area, new_last: u32) -> Result<Vec<u8>> {
    let old = format!("ref=\"{}\"", area.name());
    let new = format!("ref=\"{}\"", Area::new(area.first_row, area.first_col, new_last, area.last_col).name());
    let text = String::from_utf8_lossy(xml);
    if !text.contains(&old) {
        return Err(Error::Unsupported("the table's range is written in a way this crate does not recognise".into()));
    }
    Ok(text.replace(&old, &new).into_bytes())
}

/// workbook.xml asking Excel to recalculate everything when it opens.
fn full_calc_on_load(xml: &[u8]) -> Vec<u8> {
    let text = String::from_utf8_lossy(xml).into_owned();
    if let Some(at) = text.find("<calcPr") {
        // A tag cut off without its `>` runs to the end of the part.
        let end = text[at..].find('>').map_or(text.len(), |i| at + i);
        let tag = &text[at..end];
        let new_tag = if tag.contains("fullCalcOnLoad=") {
            ["fullCalcOnLoad=\"0\"", "fullCalcOnLoad=\"false\"", "fullCalcOnLoad='0'", "fullCalcOnLoad='false'"]
                .iter()
                .fold(tag.to_string(), |t, off| t.replace(off, "fullCalcOnLoad=\"1\""))
        } else {
            format!("<calcPr fullCalcOnLoad=\"1\"{}", tag.get(7..).unwrap_or(""))
        };
        return format!("{}{}{}", &text[..at], new_tag, &text[end..]).into_bytes();
    }
    // No calcPr: it goes after definedNames, or after whichever of its predecessors is last.
    for anchor in ["</definedNames>", "</externalReferences>", "</functionGroups>", "</sheets>"] {
        if let Some(at) = text.find(anchor) {
            let at = at + anchor.len();
            return format!("{}<calcPr fullCalcOnLoad=\"1\"/>{}", &text[..at], &text[at..]).into_bytes();
        }
    }
    text.into_bytes()
}

fn drop_relationship(xml: &[u8], id: &str) -> Vec<u8> {
    remove_element(xml, b"Relationship", |t| t.attr_str(b"Id").as_deref() == Some(id))
}

fn drop_override(xml: &[u8], part: &str) -> Vec<u8> {
    let name = format!("/{part}");
    remove_element(xml, b"Override", |t| t.attr_str(b"PartName").is_some_and(|p| p.eq_ignore_ascii_case(&name)))
}

fn remove_element(xml: &[u8], element: &[u8], matches: impl Fn(&crate::xml::Tag<'_>) -> bool) -> Vec<u8> {
    let mut r = Reader::new(xml);
    loop {
        let before = r.position();
        match r.next() {
            Event::Empty(t) if t.local_name() == element && matches(&t) => {
                return [&xml[..before], &xml[r.position()..]].concat();
            }
            Event::Start(t) if t.local_name() == element && matches(&t) => {
                r.skip_element();
                return [&xml[..before], &xml[r.position()..]].concat();
            }
            Event::Eof => return xml.to_vec(),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn stretches_only_ranges_that_ended_with_the_table() {
        let tail =
            br#"</sheetData><conditionalFormatting sqref="A2:W100"><x/></conditionalFormatting><dataValidation sqref="G2:G600 B3"/>"#;
        let out = stretch_sqrefs(tail, &[(Area::parse("A1:W100").unwrap(), 101)]);
        let s = String::from_utf8(out).unwrap();
        assert!(s.contains("sqref=\"A2:W102\""), "{s}");
        assert!(s.contains("sqref=\"G2:G600 B3\""), "{s}");
    }

    #[test]
    fn calc_pr_gets_full_calc() {
        assert_eq!(
            String::from_utf8(full_calc_on_load(b"<workbook><sheets/><calcPr calcId=\"1\"/></workbook>")).unwrap(),
            "<workbook><sheets/><calcPr fullCalcOnLoad=\"1\" calcId=\"1\"/></workbook>"
        );
        assert_eq!(
            String::from_utf8(full_calc_on_load(b"<workbook><sheets></sheets></workbook>")).unwrap(),
            "<workbook><sheets></sheets><calcPr fullCalcOnLoad=\"1\"/></workbook>"
        );
    }
}
