//! Changing an existing workbook in place: [`Editor`] appends rows to tables, sets cells, adds
//! tables, defined names and data validations, and keeps everything else in the file as it was. See the [guide chapter on editing](crate::guide::editing).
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
use crate::package::{DefinedName, SheetInfo, WorkbookPart, read_rels, read_workbook};
use crate::read::{SharedStrings, Table, TableColumn, format_number, parse_table};
use crate::write::DataValidation;
use crate::xml::{Event, Reader, local};
use crate::zip::{Archive, Item, NewPart, write_package};

mod structure;
use structure::NameEdit;

const TABLE_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

/// A value to put in a cell when editing, for [`Editor::set_cell`] and [`TableAppend::set`].
///
/// Most things convert into it: `f64`, `i64`, `&str`, `String`, `bool` and `Option<T>` (`None` is
/// [`Blank`](NewValue::Blank)). Build the others by name.
///
/// ```
/// use excel::NewValue;
///
/// let text: NewValue = "hello".into();
/// assert_eq!(text, NewValue::Text("hello".into()));
/// assert_eq!(NewValue::from(2.5), NewValue::Number(2.5));
/// assert_eq!(NewValue::from(None::<f64>), NewValue::Blank);
/// let when = NewValue::Date(excel::date::serial(2026, 12, 1));
/// let total = NewValue::Formula("=SUM(A1:A9)".into());
/// # let _ = (when, total);
/// ```
#[derive(Debug, Clone, PartialEq)]
pub enum NewValue {
    /// A number.
    Number(f64),
    /// Text.
    Text(String),
    /// A date as an Excel serial number ([`crate::date::serial`]). It is stored as a number, and the
    /// cell's existing format decides how it looks, so write it into a cell that has a date format (a
    /// table column that does, for an append).
    Date(f64),
    /// TRUE or FALSE.
    Bool(bool),
    /// A formula as typed in Excel (`=SUM(A1:A3)`, `=XLOOKUP([@Code],...)`); it is translated for the
    /// file as the writer does it. It has no stored result, so the cell shows its value once Excel
    /// recalculates; a reader that does not calculate sees it empty.
    Formula(String),
    /// Nothing: the cell is emptied but keeps its format.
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
impl From<i32> for NewValue {
    fn from(n: i32) -> Self {
        NewValue::Number(f64::from(n))
    }
}

impl From<u32> for NewValue {
    fn from(n: u32) -> Self {
        NewValue::Number(f64::from(n))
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

/// One new table row: values by column heading, for [`Editor::append`]. Columns left out take the
/// column's formula when it has one, and are left empty otherwise.
///
/// ```
/// use excel::{NewValue, TableAppend};
///
/// let row = TableAppend::new()
///     .set("Date", NewValue::Date(excel::date::serial(2026, 12, 1)))
///     .set("Client", "Example Traders")
///     .set("Amount", 120.0);
/// # let _ = row;
/// ```
#[derive(Debug, Clone, Default)]
pub struct TableAppend {
    values: Vec<(String, NewValue)>,
}

impl TableAppend {
    /// An empty row. Add values with [`set`](TableAppend::set).
    pub fn new() -> Self {
        TableAppend::default()
    }

    /// Sets a column's value. `column` is the heading, matched ignoring case when the row is appended
    /// (a heading the table does not have is [`Error::NoSuchColumn`]). Setting a column twice keeps
    /// the last value.
    pub fn set(mut self, column: &str, value: impl Into<NewValue>) -> Self {
        self.values.push((column.to_string(), value.into()));
        self
    }
}

/// A new Excel table over cells already on a sheet, for [`Editor::add_table`].
///
/// The table's first row is its header row. Its column names come from the cells there, as Excel
/// does it (an empty heading becomes `Column1`, `Column2`…, and a repeated one gets a number), unless
/// you give them with [`columns`](NewTable::columns); either way they are written into the header
/// cells as text.
///
/// ```
/// use excel::{Area, NewTable};
///
/// let lists = NewTable::new("Insurers", Area::parse("A1:A9")?);
/// let ledger = NewTable::new("Ledger", Area::parse("A1:C500")?)
///     .columns(&["Date", "Client", "Insurer"])
///     .style("TableStyleLight9");
/// # let _ = (lists, ledger);
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct NewTable {
    name: String,
    area: Area,
    columns: Option<Vec<String>>,
    style: String,
    filter: bool,
}

impl NewTable {
    /// A table called `name` (used in formulas, as in `Insurers[Insurer]`) over `area`, header row
    /// included, in Excel's default blue style with filter buttons.
    pub fn new(name: &str, area: Area) -> Self {
        NewTable { name: name.to_string(), area, columns: None, style: "TableStyleMedium2".into(), filter: true }
    }

    /// The column names, one for each column of the area, written into the header row.
    pub fn columns(mut self, names: &[&str]) -> Self {
        self.columns = Some(names.iter().map(|n| n.to_string()).collect());
        self
    }

    /// One of Excel's table style names, such as `TableStyleLight9` (spaces are removed).
    pub fn style(mut self, style: &str) -> Self {
        self.style = style.replace(' ', "");
        self
    }

    /// Leave out the filter buttons in the header row.
    pub fn without_filter(mut self) -> Self {
        self.filter = false;
        self
    }
}

/// A table [`Editor::add_table`] will add: how it reads, and where its part goes.
#[derive(Debug, Clone)]
struct AddedTable {
    table: Table,
    id: u32,
    style: String,
    filter: bool,
}

/// Refuses what Excel cannot open: numbers that are not finite and text longer than a cell holds.
fn check_value(value: &NewValue) -> Result<()> {
    match value {
        NewValue::Number(n) | NewValue::Date(n) if !n.is_finite() => Err(Error::Invalid(format!("{n} cannot be stored in a cell"))),
        // Excel counts UTF-16 units, so an emoji counts twice.
        NewValue::Text(s) if s.len() > 32_767 && s.encode_utf16().count() > 32_767 => {
            Err(Error::Invalid("text over 32,767 characters".into()))
        }
        NewValue::Formula(f) if f.trim_start().trim_start_matches('=').encode_utf16().count() > 8192 => {
            Err(Error::Invalid("formula over 8,192 characters".into()))
        }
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

/// A workbook opened for editing: add rows to tables and set cells, then save.
///
/// The editor rewrites only what changes: the table's definition and the rows it adds to, or the one
/// row a [`set_cell`](Editor::set_cell) touches. Every other part of the file (styles, pivot tables,
/// macros, images, charts, extensions it knows nothing about) is copied across without being read, so
/// nothing Excel put there is lost. It refuses, with an error, rather than write over cells it was not
/// asked to change. [`save`](Editor::save) is atomic: it writes a temporary file and swaps it in.
///
/// Edits are collected, then applied by [`to_bytes`](Editor::to_bytes) or [`save`](Editor::save).
/// Any edit makes the workbook recalculate when Excel opens it, since new formulas have no stored
/// result yet. It works on `.xlsx` and `.xlsm` files, not `.xls`.
///
/// ```
/// use excel::{Area, Editor, TableAppend, Workbook};
/// # use excel::write::{Table, TableColumn, Workbook as Writer};
/// # let bytes = {
/// #     let mut w = Writer::new();
/// #     let id = w.add_sheet("Ledger")?;
/// #     let s = w.sheet(id);
/// #     s.add_table(Table::new("Ledger", Area::new(0, 0, 1, 1), vec![TableColumn::new("Client"), TableColumn::new("Amount")]))?;
/// #     s.write(1, 0, "Example Traders", None)?.write(1, 1, 200.0, None)?;
/// #     w.to_bytes()?
/// # };
///
/// let mut editor = Editor::from_bytes(bytes)?; // or Editor::open("ledger.xlsx")?
/// editor.append("Ledger", TableAppend::new().set("Client", "Another Client").set("Amount", 120.0))?;
/// editor.set_cell("Ledger", 0, 3, "Checked")?;
/// let edited = editor.to_bytes()?; // or editor.save("ledger.xlsx")?
///
/// let book = Workbook::from_bytes(edited)?;
/// assert_eq!(book.table("Ledger")?.area, Area::new(0, 0, 2, 1));
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Editor {
    archive: Archive,
    wb: WorkbookPart,
    appends: Vec<(String, TableAppend)>,
    cells: Vec<(String, u32, u16, NewValue)>,
    new_tables: Vec<AddedTable>,
    /// Sheet part → rules to add.
    validations: Vec<(String, DataValidation)>,
    names: Vec<NameEdit>,
    /// The password a protected workbook was opened with: `save` and `to_bytes` lock it again with it.
    #[cfg(feature = "encryption")]
    password: Option<zeroize::Zeroizing<String>>,
}

impl Editor {
    /// Opens a workbook file for editing. Nothing changes on disk until [`Editor::save`].
    ///
    /// # Errors
    ///
    /// [`Error::Io`] if the file cannot be read; otherwise those of [`from_bytes`](Editor::from_bytes).
    ///
    /// ```no_run
    /// let mut editor = excel::Editor::open("ledger.xlsx")?;
    /// editor.set_cell("Ledger", 0, 0, "Updated")?;
    /// editor.save("ledger.xlsx")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_bytes(std::fs::read(path)?)
    }

    /// Edits a workbook held in memory.
    ///
    /// # Errors
    ///
    /// - [`Error::Unsupported`] for an `.xls` file (Excel 97–2003): it can be read but not edited.
    /// - [`Error::Encrypted`] for a password-protected workbook.
    /// - [`Error::Zip`], [`Error::MissingPart`] or [`Error::Xml`] for something that is not a workbook,
    ///   or is damaged.
    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        Self::from_bytes_inner(bytes, None)
    }

    /// Opens a password-protected `.xlsx` or `.xlsm` for editing. A workbook with no password opens as
    /// it would with [`Editor::open`].
    ///
    /// **[`Editor::save`] and [`Editor::to_bytes`] lock the edited workbook again with the same
    /// password**, so editing never unlocks a file by accident. To change the password, save with
    /// [`Editor::save_with_password`]; to save it without one, call [`Editor::remove_password`] first.
    ///
    /// ```no_run
    /// let mut editor = excel::Editor::open_with_password("ledger.xlsx", "a password")?;
    /// editor.set_cell("Ledger", 0, 0, "Updated")?;
    /// editor.save("ledger.xlsx")?; // still needs "a password" to open
    /// # Ok::<(), excel::Error>(())
    /// ```
    #[cfg(feature = "encryption")]
    pub fn open_with_password(path: impl AsRef<Path>, password: &str) -> Result<Self> {
        Self::from_bytes_with_password(std::fs::read(path)?, password)
    }

    /// Edits a password-protected workbook held in memory. Plain `save` and `to_bytes` lock it again with
    /// the same password; see [`Editor::open_with_password`].
    #[cfg(feature = "encryption")]
    pub fn from_bytes_with_password(bytes: Vec<u8>, password: &str) -> Result<Self> {
        Self::from_bytes_inner(bytes, Some(password))
    }

    fn from_bytes_inner(bytes: Vec<u8>, password: Option<&str>) -> Result<Self> {
        #[cfg(not(feature = "encryption"))]
        let _ = password;
        #[cfg(feature = "encryption")]
        let mut kept = None;
        #[cfg(feature = "encryption")]
        let bytes = match crate::xls::cfb::Compound::open(&bytes) {
            Ok(cf) if crate::crypto::is_encrypted_package(&cf) => {
                let plain = crate::crypto::open_package(&cf, password)?;
                // Remember a real password to lock the file again on save. Excel's built-in default
                // password (no password typed) is not one: such a file is saved plain, as Excel does.
                kept = password
                    .filter(|p| !p.is_empty() && crate::crypto::check_password(p).is_ok())
                    .map(|p| zeroize::Zeroizing::new(p.to_string()));
                plain
            }
            _ => bytes,
        };
        if crate::xls::is_compound(&bytes) && !crate::xls::is_encrypted_package(&bytes) {
            return Err(Error::Unsupported("an Excel 97–2003 workbook (.xls) can be read but not edited; save it as .xlsx".into()));
        }
        let archive = Archive::new(bytes)?;
        if crate::xlsb::workbook_part(&archive).is_some() {
            return Err(crate::xlsb::not_editable());
        }
        let wb = read_workbook(&archive)?;
        Ok(Editor {
            archive,
            wb,
            appends: Vec::new(),
            cells: Vec::new(),
            new_tables: Vec::new(),
            validations: Vec::new(),
            names: Vec::new(),
            #[cfg(feature = "encryption")]
            password: kept,
        })
    }

    /// The tables in the workbook, as they are before any edit (a table you have appended to still
    /// shows its old area, and tables from [`add_table`](Editor::add_table) are not listed).
    ///
    /// # Errors
    ///
    /// [`Error::Xml`] or [`Error::MissingPart`] if a table's definition is damaged.
    pub fn tables(&self) -> Result<Vec<Table>> {
        let mut out = Vec::new();
        for sheet in &self.wb.sheets {
            for rel in read_rels(&self.archive, &sheet.part)?.iter().filter(|r| r.is("table") && !r.external) {
                out.push(parse_table(&self.archive.read(&rel.target)?, &rel.target, sheet)?);
            }
        }
        Ok(out)
    }

    /// The tables in the file and the ones [`add_table`](Editor::add_table) adds.
    fn all_tables(&self) -> Result<Vec<Table>> {
        let mut out = self.tables()?;
        out.extend(self.new_tables.iter().map(|t| t.table.clone()));
        Ok(out)
    }

    /// The defined names (Formulas › Name Manager), as they are before any edit.
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.wb.names
    }

    /// The names as they will be saved: the file's, with [`define_name`](Editor::define_name) and
    /// [`remove_name`](Editor::remove_name) applied. (name, sheet index for a local name)
    fn names_after_edits(&self) -> Vec<(String, Option<usize>)> {
        let mut out: Vec<(String, Option<usize>)> = self.wb.names.iter().map(|n| (n.name.clone(), n.sheet)).collect();
        for edit in &self.names {
            let (name, sheet) = edit.key();
            out.retain(|(n, s)| !(n.eq_ignore_ascii_case(name) && *s == sheet));
            if let NameEdit::Define { .. } = edit {
                out.push((name.to_string(), sheet));
            }
        }
        out
    }

    /// A worksheet by name: exactly first, then ignoring case, as Excel matches them.
    fn worksheet(&self, sheet: &str) -> Result<&SheetInfo> {
        let info = self
            .wb
            .sheets
            .iter()
            .find(|s| s.name == sheet)
            .or_else(|| self.wb.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(sheet)))
            .ok_or_else(|| Error::NoSuchSheet(sheet.to_string()))?;
        if !info.is_worksheet() {
            return Err(Error::Unsupported(format!("{:?} is a chart or other sheet without cells", info.name)));
        }
        Ok(info)
    }

    /// The position of a sheet in the workbook, for a name local to it.
    fn sheet_index(&self, sheet: &str) -> Result<usize> {
        self.wb
            .sheets
            .iter()
            .position(|s| s.name == sheet)
            .or_else(|| self.wb.sheets.iter().position(|s| s.name.eq_ignore_ascii_case(sheet)))
            .ok_or_else(|| Error::NoSuchSheet(sheet.to_string()))
    }

    /// Makes a new Excel table (Insert › Table) over cells on a sheet. The first row of the area is the
    /// header row: see [`NewTable`] for where the column names come from. They are written into the
    /// header cells as text, which keep their format; nothing else on the sheet changes.
    ///
    /// The table gets its own part, a free table id, and the relationship and content type Excel
    /// needs. Rows can then be added with [`append`](Editor::append), and the table can be the source
    /// of a dropdown through a [defined name](Editor::define_name) such as `Insurers[Insurer]`.
    ///
    /// # Errors
    ///
    /// - [`Error::NoSuchSheet`] for a sheet the workbook does not have.
    /// - [`Error::Invalid`] for a name Excel does not accept or that a table or defined name already
    ///   has (ignoring case), an area that overlaps another table, has no row under the header or is
    ///   past Excel's last cell, or column names that are empty, over 255 characters, repeated or not
    ///   one for each column.
    /// - [`Error::Unsupported`] for an area with merged cells or under the sheet's own filter, which
    ///   Excel does not allow in a table.
    ///
    /// ```
    /// use excel::{Area, Editor, NewTable, Workbook};
    /// # let mut w = excel::write::Workbook::new();
    /// # let id = w.add_sheet("Lists")?;
    /// # w.sheet(id).write(0, 0, "Insurer", None)?.write(1, 0, "Example Mutual", None)?.write(2, 0, "Sample Assurance", None)?;
    /// # let bytes = w.to_bytes()?;
    ///
    /// let mut editor = Editor::from_bytes(bytes)?;
    /// editor.add_table("Lists", NewTable::new("Insurers", Area::parse("A1:A3")?))?;
    /// editor.define_name("InsurerList", "=Insurers[Insurer]", None)?;
    ///
    /// let book = Workbook::from_bytes(editor.to_bytes()?)?;
    /// assert_eq!(book.table("Insurers")?.columns[0].name, "Insurer");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn add_table(&mut self, sheet: &str, table: NewTable) -> Result<&mut Self> {
        let info = self.worksheet(sheet)?.clone();
        let NewTable { name, area: a, columns, style, filter } = table;
        if a.first_row > a.last_row || a.first_col > a.last_col || a.last_row > MAX_ROW || a.last_col > MAX_COL {
            return Err(Error::Invalid(format!("table {name} has an area that is back to front or past Excel's last cell")));
        }
        if a.first_row == a.last_row {
            return Err(Error::Invalid(format!("table {name} needs at least one row under its headings")));
        }
        if !crate::write::valid_table_name(&name) {
            return Err(Error::Invalid(format!("{name:?} is not a valid table name")));
        }
        let tables = self.all_tables()?;
        if tables.iter().any(|t| t.name.eq_ignore_ascii_case(&name))
            || self.names_after_edits().iter().any(|(n, _)| n.eq_ignore_ascii_case(&name))
        {
            return Err(Error::Invalid(format!("there is already a table or defined name called {name:?}")));
        }
        if let Some(t) = tables.iter().find(|t| t.sheet_part == info.part && crate::write::overlaps(&t.area, &a)) {
            return Err(Error::Invalid(format!("table {name} would overlap table {}", t.name)));
        }
        let xml = self.archive.read(&info.part)?;
        let index = RowIndex::build(&xml)?;
        check_free_for_table(&xml[index.data_end..], a, &name)?;
        let present = self.header_cells(&xml, &index, &info.name, a)?;
        let headings = match columns {
            Some(given) => {
                if given.len() != a.width() as usize {
                    return Err(Error::Invalid(format!("table {name} covers {} columns but names {}", a.width(), given.len())));
                }
                let mut seen = std::collections::HashSet::new();
                for h in &given {
                    if h.is_empty() || h.chars().count() > 255 {
                        return Err(Error::Invalid(format!("table {name} has a heading that is empty or over 255 characters")));
                    }
                    if !seen.insert(h.to_lowercase()) {
                        return Err(Error::Invalid(format!("table {name} has two columns called {h:?}")));
                    }
                }
                given
            }
            None => {
                let headings = headings_from_cells(&present);
                if let Some(h) = headings.iter().find(|h| h.chars().count() > 255) {
                    return Err(Error::Invalid(format!(
                        "table {name} has a heading over 255 characters: {:?}…",
                        h.chars().take(20).collect::<String>()
                    )));
                }
                headings
            }
        };
        for (i, h) in headings.iter().enumerate() {
            if present[i].as_ref().is_none_or(|(text, is_text)| !*is_text || text != h) {
                self.cells.push((info.name.clone(), a.first_row, a.first_col + i as u16, NewValue::Text(h.clone())));
            }
        }
        // A free id and part name. Tables are numbered across the workbook.
        let mut id = 0u32;
        for t in self.tables()? {
            let part = self.archive.read(&t.part)?;
            let mut r = Reader::new(&part);
            loop {
                match r.next() {
                    Event::Start(tag) | Event::Empty(tag) if tag.local_name() == b"table" => {
                        id = id.max(tag.attr_str(b"id").and_then(|v| v.parse().ok()).unwrap_or(0));
                        break;
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
        }
        id = self.new_tables.iter().map(|t| t.id).fold(id, u32::max) + 1;
        let folder = self.wb.part.rsplit_once('/').map_or(String::new(), |(f, _)| format!("{f}/"));
        let taken = |p: &str| {
            self.archive.entries().iter().any(|e| e.name.eq_ignore_ascii_case(p))
                || self.new_tables.iter().any(|t| t.table.part.eq_ignore_ascii_case(p))
        };
        let part = (1..).map(|n| format!("{folder}tables/table{n}.xml")).find(|p| !taken(p)).expect("names run out");
        let table = Table {
            name,
            sheet: info.name.clone(),
            area: a,
            header_rows: 1,
            totals_rows: 0,
            columns: headings.into_iter().map(|name| TableColumn { name, formula: None }).collect(),
            part,
            sheet_part: info.part.clone(),
        };
        self.new_tables.push(AddedTable { table, id, style, filter });
        Ok(self)
    }

    /// What the header cells of an area hold, after the cell edits already asked for: (text, whether
    /// it is text) for each column, `None` for an empty cell.
    fn header_cells(&self, xml: &[u8], index: &RowIndex, sheet: &str, a: Area) -> Result<Vec<Option<(String, bool)>>> {
        let width = a.width() as usize;
        let mut out: Vec<Option<(String, bool)>> = vec![None; width];
        if let Ok(i) = index.find(a.first_row) {
            let span = index.rows[i];
            let mut strings: Option<SharedStrings> = None;
            for (col, kind, raw) in cell_contents(&xml[span.start..span.end]) {
                if col < a.first_col || col > a.last_col {
                    continue;
                }
                let value = match kind.as_deref() {
                    Some("s") => {
                        if strings.is_none() {
                            strings = Some(match self.wb.rels.iter().find(|r| r.is("sharedStrings")) {
                                Some(rel) if self.archive.contains(&rel.target) => {
                                    SharedStrings::parse(&self.archive.read_xml(&rel.target)?)?
                                }
                                _ => SharedStrings::default(),
                            });
                        }
                        let text = raw.trim().parse().ok().and_then(|i| strings.as_ref()?.get(i)).unwrap_or_default();
                        Some((text.to_string(), true))
                    }
                    Some("inlineStr") => Some((raw, true)),
                    Some("b") => Some((if raw.trim() == "1" { "TRUE" } else { "FALSE" }.to_string(), false)),
                    Some("str" | "e") => Some((raw, false)),
                    _ => raw.trim().parse::<f64>().ok().map(|n| (format_number(n), false)),
                };
                out[(col - a.first_col) as usize] = value.filter(|(t, _)| !t.is_empty());
            }
        }
        for (s, row, col, value) in &self.cells {
            if s == sheet && *row == a.first_row && (a.first_col..=a.last_col).contains(col) {
                out[(*col - a.first_col) as usize] = match value {
                    NewValue::Text(t) if !t.is_empty() => Some((t.clone(), true)),
                    NewValue::Number(n) | NewValue::Date(n) => Some((format_number(*n), false)),
                    NewValue::Bool(b) => Some((if *b { "TRUE" } else { "FALSE" }.to_string(), false)),
                    _ => None,
                };
            }
        }
        Ok(out)
    }

    /// Defines a name (Formulas › Name Manager), or replaces the definition of one the workbook
    /// already has. `refers_to` is a formula as you would type it, usually a range (`=Lists!$A$2:$A$9`)
    /// or a table column (`=Insurers[Insurer]`). With `sheet`, the name is local to that sheet.
    ///
    /// Names are kept in Excel's order (by name, ignoring case). A dropdown takes its choices from a
    /// name with [`DataValidation::list_from`](crate::write::DataValidation::list_from).
    ///
    /// # Errors
    ///
    /// - [`Error::Invalid`] for a name Excel does not accept (it must start with a letter, `_` or
    ///   `\`, have no spaces, and not read as a cell such as `A1` or `R1C1`), one that a table
    ///   already has, or an empty `refers_to`.
    /// - [`Error::NoSuchSheet`] for a `sheet` the workbook does not have.
    ///
    /// ```
    /// # let mut w = excel::write::Workbook::new();
    /// # w.add_sheet("Lists")?;
    /// # let mut editor = excel::Editor::from_bytes(w.to_bytes()?)?;
    /// editor.define_name("AgencyList", "=Lists!$B$2:$B$40", None)?;
    /// editor.define_name("Print_Titles_Note", "=Lists!$A$1", Some("Lists"))?;
    /// assert!(editor.define_name("A1", "=Lists!$A$1", None).is_err()); // reads as a cell
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn define_name(&mut self, name: &str, refers_to: &str, sheet: Option<&str>) -> Result<&mut Self> {
        if !crate::write::valid_table_name(name) {
            return Err(Error::Invalid(format!("{name:?} is not a name Excel accepts")));
        }
        let sheet = sheet.map(|s| self.sheet_index(s)).transpose()?;
        if self.all_tables()?.iter().any(|t| t.name.eq_ignore_ascii_case(name)) {
            return Err(Error::Invalid(format!("there is already a table called {name:?}")));
        }
        let formula = crate::formula::to_file(refers_to, None).text;
        if formula.trim().is_empty() {
            return Err(Error::Invalid(format!("the name {name:?} needs something to refer to")));
        }
        if formula.encode_utf16().count() > 8192 {
            return Err(Error::Invalid("a name's formula over 8,192 characters".into()));
        }
        self.names.push(NameEdit::Define { name: name.to_string(), formula, sheet });
        Ok(self)
    }

    /// Removes a defined name: the workbook one with `sheet` `None`, or the one local to `sheet`.
    /// Formulas that use it show `#NAME?` once Excel recalculates.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] if there is no such name (after the edits already asked for), and
    /// [`Error::NoSuchSheet`] for a `sheet` the workbook does not have.
    pub fn remove_name(&mut self, name: &str, sheet: Option<&str>) -> Result<&mut Self> {
        let sheet = sheet.map(|s| self.sheet_index(s)).transpose()?;
        if !self.names_after_edits().iter().any(|(n, s)| n.eq_ignore_ascii_case(name) && *s == sheet) {
            return Err(Error::Invalid(format!("there is no name called {name:?}{}", if sheet.is_some() { " on that sheet" } else { "" })));
        }
        self.names.push(NameEdit::Remove { name: name.to_string(), sheet });
        Ok(self)
    }

    /// Adds a data validation rule (Data › Data Validation) to a sheet: a dropdown list or limits on
    /// what may be typed. Rules are made as for the writer, with
    /// [`DataValidation`](crate::write::DataValidation); the sheet's other rules are kept.
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchSheet`] for a sheet the workbook does not have, and [`Error::Invalid`] for a
    /// rule Excel cannot store (a list or formula over 255 characters, a message title over 32 or a
    /// message over 255).
    ///
    /// ```
    /// use excel::Area;
    /// use excel::write::DataValidation;
    /// # let mut w = excel::write::Workbook::new();
    /// # w.add_sheet("Ledger")?;
    /// # let mut editor = excel::Editor::from_bytes(w.to_bytes()?)?;
    ///
    /// editor.add_data_validation(
    ///     "Ledger",
    ///     DataValidation::list_from(Area::parse("C2:C5000")?, "=InsurerList")
    ///         .warning()
    ///         .error_message("Unknown insurer", "Pick an insurer from the list"),
    /// )?;
    /// editor.add_data_validation("Ledger", DataValidation::list_of(Area::parse("D2:D5000")?, &["Open", "Closed"]))?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn add_data_validation(&mut self, sheet: &str, rule: DataValidation) -> Result<&mut Self> {
        let part = self.worksheet(sheet)?.part.clone();
        rule.check()?;
        for a in rule.areas() {
            if a.first_row > a.last_row || a.first_col > a.last_col || a.last_row > MAX_ROW || a.last_col > MAX_COL {
                return Err(Error::Invalid(format!("{} is back to front or past Excel's last cell", a.name())));
            }
        }
        self.validations.push((part, rule));
        Ok(self)
    }

    /// Adds a row to the bottom of a table. Rows are added in the order given.
    ///
    /// The new cells take the column's number format and other style from the rows above. A column left
    /// out of `row` gets the column's calculated formula (with its references moved to the new row),
    /// or stays empty. The table grows to take in the row, and conditional formats and data validations
    /// that covered the whole table grow with it. See the
    /// [guide](crate::guide::editing#appending-to-a-table).
    ///
    /// The checks that can be made now are made now; the rest happen in
    /// [`to_bytes`](Editor::to_bytes) and [`save`](Editor::save).
    ///
    /// # Errors
    ///
    /// - [`Error::NoSuchTable`] and [`Error::NoSuchColumn`] for names the workbook does not have.
    /// - [`Error::Invalid`] for a number that is not finite, text over 32,767 characters, or a table
    ///   that already reaches the last row of the sheet.
    /// - [`Error::Unsupported`] if the table has a totals row; at save time, also if there are values
    ///   or formulas below the table where the new rows would go (blank rows there are taken over).
    ///
    /// ```
    /// # use excel::{Area, Editor, TableAppend, write::{Table, TableColumn, Workbook as W}};
    /// # let mut w = W::new();
    /// # let id = w.add_sheet("S")?;
    /// # w.sheet(id).add_table(Table::new("Stock", Area::new(0, 0, 1, 1), vec![TableColumn::new("Code"), TableColumn::new("Qty")]))?;
    /// # let mut editor = Editor::from_bytes(w.to_bytes()?)?;
    /// editor.append("stock", TableAppend::new().set("Code", "A1").set("Qty", 5.0))?; // names ignore case
    /// assert!(editor.append("Stock", TableAppend::new().set("Colour", "red")).is_err()); // no such column
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn append(&mut self, table: &str, row: TableAppend) -> Result<&mut Self> {
        let t = self
            .all_tables()?
            .into_iter()
            .find(|t| t.name.eq_ignore_ascii_case(table))
            .ok_or_else(|| Error::NoSuchTable(table.to_string()))?;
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
    /// style of its row or column, as typing in Excel does. Rows and columns that hold nothing yet,
    /// past the sheet's used area or beside a table, are fine: the sheet's recorded used area grows to
    /// take the cell in. `sheet` matches a sheet name as Excel does (exactly, then ignoring case).
    ///
    /// Text is stored in the cell itself. A formula is translated for the file, with `[@Column]` read
    /// against the table the cell is in, if any, and has no stored result. `set_cell` runs after table
    /// appends, so it wins if both touch a cell. Setting a cell twice keeps the last value.
    ///
    /// # Errors
    ///
    /// - [`Error::NoSuchSheet`] if the name does not match a sheet.
    /// - [`Error::Invalid`] for a cell past Excel's last, a number that is not finite, or text over
    ///   32,767 characters.
    /// - [`Error::Unsupported`], when saving, if the cell holds the formula other cells share (a shared
    ///   formula's master), or a dynamic-array formula goes into a workbook without the needed
    ///   metadata.
    ///
    /// ```
    /// # use excel::{Editor, NewValue, write::Workbook as W};
    /// # let mut w = W::new();
    /// # w.add_sheet("Data")?;
    /// # let mut editor = Editor::from_bytes(w.to_bytes()?)?;
    /// editor.set_cell("Data", 0, 0, "Total")?;
    /// editor.set_cell("Data", 0, 1, NewValue::Formula("=SUM(B2:B9)".into()))?;
    /// assert!(editor.set_cell("Nope", 0, 0, 1.0).is_err());
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn set_cell(&mut self, sheet: &str, row: u32, col: u16, value: impl Into<NewValue>) -> Result<&mut Self> {
        let sheet = self.worksheet(sheet)?.name.clone();
        if row > MAX_ROW || col > MAX_COL {
            return Err(Error::Invalid(format!("{} is outside the sheet", crate::cell::cell_name(row, col))));
        }
        let value = value.into();
        check_value(&value)?;
        self.cells.push((sheet, row, col, value));
        Ok(self)
    }

    /// Writes the edited workbook to `path` (which may be the file it came from: it is written to a
    /// temporary file beside it first and then swapped in, so a failure never leaves half a file).
    ///
    /// The temporary file is named `.<name>.excel-<process id>.tmp` and is removed if the swap fails.
    /// If a person has the workbook open in Excel, Excel will not let you replace it: check
    /// [`is_open_in_excel`](crate::is_open_in_excel) first. This does not change the editor, so you may
    /// save more than once.
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes`](Editor::to_bytes), and [`Error::Io`] if the temporary file cannot be
    /// written or swapped in.
    ///
    /// ```no_run
    /// # let editor = excel::Editor::open("ledger.xlsx")?;
    /// if !excel::is_open_in_excel("ledger.xlsx") {
    ///     editor.save("ledger.xlsx")?;
    /// }
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn save(&self, path: impl AsRef<Path>) -> Result<()> {
        save_atomically(path.as_ref(), &self.to_bytes()?)
    }

    /// Writes the edited workbook to a file, encrypted so that Excel asks for `password` to open it.
    /// See [`to_bytes_with_password`](Editor::to_bytes_with_password).
    ///
    /// Use it to lock a workbook that had no password, or to give a protected one a new password. The
    /// editor keeps no record of it: a later plain `save` uses the password the file was opened with.
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes_with_password`](Editor::to_bytes_with_password), and [`Error::Io`] if the
    /// temporary file cannot be written or swapped in.
    ///
    /// ```no_run
    /// let mut editor = excel::Editor::open_with_password("ledger.xlsx", "old password")?;
    /// editor.set_cell("Ledger", 0, 0, "Updated")?;
    /// editor.save_with_password("ledger.xlsx", "old password")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    #[cfg(feature = "encryption")]
    pub fn save_with_password(&self, path: impl AsRef<Path>, password: &str) -> Result<()> {
        save_atomically(path.as_ref(), &self.to_bytes_with_password(password)?)
    }

    /// The edited workbook as bytes, encrypted with a password (Agile encryption, as Excel 2010 and
    /// later write it). The password is 1 to 255 characters; this is file encryption, not sheet
    /// protection. Nothing is written anywhere and the editor is unchanged.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for an empty password or one over 255 characters, and those of
    /// [`to_bytes`](Editor::to_bytes).
    #[cfg(feature = "encryption")]
    pub fn to_bytes_with_password(&self, password: &str) -> Result<Vec<u8>> {
        crate::crypto::check_password(password)?;
        crate::crypto::encrypt(&self.plain_bytes()?, password)
    }

    /// True when the workbook was opened with a password, so [`save`](Editor::save) and
    /// [`to_bytes`](Editor::to_bytes) will lock it again.
    #[cfg(feature = "encryption")]
    pub fn has_password(&self) -> bool {
        self.password.is_some()
    }

    /// Forgets the password the workbook was opened with, so [`save`](Editor::save) and
    /// [`to_bytes`](Editor::to_bytes) write it unlocked.
    ///
    /// ```no_run
    /// let mut editor = excel::Editor::open_with_password("ledger.xlsx", "a password")?;
    /// editor.remove_password();
    /// editor.save("ledger-unlocked.xlsx")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    #[cfg(feature = "encryption")]
    pub fn remove_password(&mut self) -> &mut Self {
        self.password = None;
        self
    }

    /// The edited workbook as bytes. Nothing is written anywhere; the editor is unchanged and may be
    /// asked again. A workbook opened with a password is locked again with it (see
    /// [`remove_password`](Editor::remove_password)).
    ///
    /// This is where the edits are applied, so it is where most refusals show up, before anything is
    /// produced: see [`append`](Editor::append) and [`set_cell`](Editor::set_cell). Parts that were
    /// not touched are copied across still compressed.
    ///
    /// # Errors
    ///
    /// [`Error::Unsupported`] for the refusals described on `append` and `set_cell` (cells in the way,
    /// the master of a shared formula, missing dynamic-array metadata, a package over 4 GB or with
    /// over 65,535 parts), and [`Error::Xml`] or [`Error::Zip`] for a damaged part.
    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        #[cfg(feature = "encryption")]
        if let Some(password) = &self.password {
            return crate::crypto::encrypt(&self.plain_bytes()?, password);
        }
        self.plain_bytes()
    }

    /// The edited package, never encrypted.
    fn plain_bytes(&self) -> Result<Vec<u8>> {
        let mut replaced: HashMap<String, Vec<u8>> = HashMap::new();
        // Parts the package does not have yet, in the order they are added.
        let mut added: Vec<String> = Vec::new();
        let mut sheet_xml: HashMap<String, Vec<u8>> = HashMap::new();
        let mut edits: HashMap<String, BTreeMap<u32, BTreeMap<u16, CellEdit>>> = HashMap::new();
        let mut grows: HashMap<String, Vec<(Area, u32)>> = HashMap::new(); // sheet part → (old table area, new last row)
        let mut new_last: HashMap<String, u32> = HashMap::new(); // added table → its last row after appends
        let tables = self.all_tables()?;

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
                    && index.row_has_values_in(xml, r, table.area.first_col, table.area.last_col)
            }) {
                return Err(Error::Unsupported(format!(
                    "there are values below table {} where the new rows would go; clear them first",
                    table.name
                )));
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
            let last = old_last + rows.len() as u32;
            grows.entry(table.sheet_part.clone()).or_default().push((table.area, last));
            if self.new_tables.iter().any(|t| t.table.name == table.name) {
                new_last.insert(table.name.clone(), last);
            } else {
                replaced.insert(table.part.clone(), grow_table_xml(&self.archive.read(&table.part)?, table.area, last)?);
            }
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

        // What follows the cells: new data validations, and the parts of new tables.
        let mut tail_parts: Vec<String> = Vec::new();
        for part in self.validations.iter().map(|(p, _)| p).chain(self.new_tables.iter().map(|t| &t.table.sheet_part)) {
            if !tail_parts.contains(part) {
                tail_parts.push(part.clone());
            }
        }
        for part in &tail_parts {
            let mut xml = match sheet_xml.remove(part) {
                Some(x) => x,
                None => self.archive.read(part)?,
            };
            let rules: Vec<&DataValidation> = self.validations.iter().filter(|(p, _)| p == part).map(|(_, r)| r).collect();
            if !rules.is_empty() {
                let prefix = structure::root(&xml, part)?.prefix;
                let mut items = Vec::new();
                for rule in &rules {
                    // A rule over a table that rows were added to covers them too.
                    let mut grown = Vec::new();
                    rule.render(&mut grown, &prefix);
                    items.extend_from_slice(&stretch_sqrefs(&grown, grows.get(part).map(Vec::as_slice).unwrap_or(&[])));
                }
                xml = structure::add_to_container(
                    &xml,
                    part,
                    structure::SHEET_ORDER,
                    b"dataValidations",
                    b"dataValidation",
                    &items,
                    rules.len(),
                )?;
            }
            let new: Vec<&AddedTable> = self.new_tables.iter().filter(|t| &t.table.sheet_part == part).collect();
            if !new.is_empty() {
                let rels_part = crate::package::rels_path(part);
                let existing_rels = self.archive.entry(&rels_part).map(|e| e.name.clone());
                let mut rels = match &existing_rels {
                    Some(name) => self.archive.read(name)?,
                    None => structure::empty_rels(),
                };
                // The table relationship's type, in the namespace (transitional or strict) the sheet's uses.
                let base = self
                    .wb
                    .rels
                    .iter()
                    .find(|r| &r.target == part)
                    .and_then(|r| r.kind.rsplit_once('/').map(|(b, _)| b.to_string()))
                    .unwrap_or_else(|| "http://schemas.openxmlformats.org/officeDocument/2006/relationships".into());
                let (with_ns, r) = structure::relationship_prefix(&xml, part)?;
                xml = with_ns;
                let prefix = structure::root(&xml, part)?.prefix;
                let mut items = Vec::new();
                for t in &new {
                    let mut area = t.table.area;
                    area.last_row = new_last.get(&t.table.name).copied().unwrap_or(area.last_row);
                    let columns = t.table.columns.iter().map(|c| crate::write::TableColumn::new(&c.name)).collect();
                    let mut spec = crate::write::Table::new(&t.table.name, area, columns).style(&t.style);
                    if !t.filter {
                        spec = spec.without_filter();
                    }
                    replaced.insert(t.table.part.clone(), crate::write::table_xml(&spec, t.id as usize, &[]));
                    added.push(t.table.part.clone());
                    let (new_rels, id) = structure::add_relationship(
                        &rels,
                        &rels_part,
                        &format!("{base}/table"),
                        &structure::relative_target(part, &t.table.part),
                    )?;
                    rels = new_rels;
                    items.extend_from_slice(format!("<{prefix}tablePart {r}:id=\"{id}\"/>").as_bytes());
                    let ct = self.current(&replaced, "[Content_Types].xml")?;
                    replaced.insert("[Content_Types].xml".into(), structure::add_override(&ct, &t.table.part, TABLE_CONTENT_TYPE)?);
                }
                match existing_rels {
                    Some(name) => {
                        replaced.insert(name, rels);
                    }
                    None => {
                        replaced.insert(rels_part.clone(), rels);
                        added.push(rels_part);
                    }
                }
                xml = structure::add_to_container(&xml, part, structure::SHEET_ORDER, b"tableParts", b"tablePart", &items, new.len())?;
            }
            sheet_xml.insert(part.clone(), xml);
        }

        let mut needs_metadata = false;
        for (part, rows) in &edits {
            let xml = &sheet_xml[part];
            needs_metadata |= rows.values().flat_map(|r| r.values()).any(|e| e.cm.is_some());
            let new = splice_sheet(xml, rows, grows.get(part).map(Vec::as_slice).unwrap_or(&[]))?;
            replaced.insert(part.clone(), new);
        }
        for part in &tail_parts {
            if !edits.contains_key(part) {
                replaced.insert(part.clone(), sheet_xml.remove(part).expect("read above"));
            }
        }

        let wb_part = self.wb.part.clone();
        for edit in &self.names {
            let xml = self.current(&replaced, &wb_part)?;
            replaced.insert(wb_part.clone(), structure::apply_name_edit(&xml, &wb_part, edit)?);
        }

        let mut removed: Vec<String> = Vec::new();
        if !edits.is_empty() || !self.names.is_empty() {
            // New formulas have no results yet, and a changed name can change the results of the ones
            // that use it: have Excel recalculate on opening.
            let xml = self.current(&replaced, &wb_part)?;
            replaced.insert(wb_part.clone(), full_calc_on_load(&xml));
        }
        if !edits.is_empty() {
            // The calculation chain lists formula cells; Excel rebuilds it, so drop it rather than let
            // it go stale.
            if let Some(rel) = self.wb.rels.iter().find(|r| r.is("calcChain")) {
                removed.push(rel.target.clone());
                let rels_part = crate::package::rels_path(&self.wb.part);
                replaced.insert(rels_part.clone(), drop_relationship(&self.current(&replaced, &rels_part)?, &rel.id));
                let ct = self.current(&replaced, "[Content_Types].xml")?;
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
        for name in added {
            let bytes = replaced.remove(&name).expect("added parts are made above");
            items.push(Item::New(NewPart::whole(name, bytes)));
        }
        write_package(items, 6, None)
    }

    /// A part as edited so far, or as it is in the file.
    fn current(&self, replaced: &HashMap<String, Vec<u8>>, part: &str) -> Result<Vec<u8>> {
        match replaced.get(part) {
            Some(bytes) => Ok(bytes.clone()),
            None => self.archive.read(part),
        }
    }
}

/// Refuses a new table over merged cells or under the sheet's own filter, which Excel repairs.
fn check_free_for_table(tail: &[u8], a: Area, name: &str) -> Result<()> {
    let mut r = Reader::new(tail);
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if matches!(t.local_name(), b"mergeCell" | b"autoFilter") => {
                let Some(area) = t.attr_str(b"ref").and_then(|v| Area::parse(&v).ok()) else { continue };
                if crate::write::overlaps(&area, &a) {
                    let what = if t.local_name() == b"mergeCell" { "merged cells" } else { "the sheet's filter" };
                    return Err(Error::Unsupported(format!(
                        "table {name} would take in {what} at {}; Excel does not allow that",
                        area.name()
                    )));
                }
            }
            Event::Start(t) if matches!(t.local_name(), b"extLst" | b"conditionalFormatting" | b"dataValidations") => r.skip_element(),
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// Column names from header cells, as Excel makes them: an empty one is `ColumnN` (its position), and
/// one already taken (ignoring case) gets the next free number after it.
fn headings_from_cells(cells: &[Option<(String, bool)>]) -> Vec<String> {
    let mut out: Vec<String> = Vec::with_capacity(cells.len());
    for (i, c) in cells.iter().enumerate() {
        let base = match c {
            Some((text, _)) => text.clone(),
            None => format!("Column{}", i + 1),
        };
        let mut name = base.clone();
        let mut n = 2;
        while out.iter().any(|o| o.eq_ignore_ascii_case(&name)) {
            name = format!("{base}{n}");
            n += 1;
        }
        out.push(name);
    }
    out
}

/// Each cell of one row's XML: its column, its type (`t`), and its value or inline text.
fn cell_contents(row: &[u8]) -> Vec<(u16, Option<String>, String)> {
    let mut out = Vec::new();
    let mut r = Reader::new(row);
    let mut next_col = 0u16;
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"c" => {
                let empty = matches!(row.get(r.position().wrapping_sub(2)), Some(b'/'));
                let col = t.attr(b"r").and_then(|a| crate::cell::parse_cell_bytes(a).map(|(_, c)| c)).unwrap_or(next_col);
                next_col = col.saturating_add(1);
                let kind = t.attr_str(b"t").map(|k| k.into_owned());
                let mut text = String::new();
                if !empty {
                    loop {
                        match r.next() {
                            Event::Start(c) if matches!(c.local_name(), b"v" | b"is") => {
                                text = crate::xml::unescape_ooxml(std::borrow::Cow::Owned(r.read_text())).into_owned();
                            }
                            Event::Start(_) => r.skip_element(),
                            Event::End(n) if local(n) == b"c" => break,
                            Event::Eof => break,
                            _ => {}
                        }
                    }
                }
                out.push((col, kind, text));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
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

/// The zero-based number of a row whose tag goes on ` r="12"`, as nearly every one does.
fn plain_row_number(after_name: &[u8]) -> Option<u32> {
    let rest = after_name.strip_prefix(b" r=\"")?;
    let len = rest.iter().take(8).position(|&b| b == b'"')?;
    let mut n = 0u32;
    for &b in &rest[..len] {
        n = n * 10 + u32::from(b.is_ascii_digit().then_some(b - b'0')?);
    }
    n.checked_sub(1)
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
            let number = plain_row_number(&body[s + row_open.len()..]).or_else(|| {
                let tag_end = s + memchr::memchr(b'>', &body[s..]).unwrap_or(0);
                let mut r = Reader::new(&body[s..=tag_end.min(body.len() - 1)]);
                match r.next() {
                    Event::Start(t) | Event::Empty(t) => {
                        t.attr(b"r").and_then(|v| std::str::from_utf8(v).ok()?.parse::<u32>().ok()).and_then(|n| n.checked_sub(1))
                    }
                    _ => None,
                }
            });
            let number = number.unwrap_or(next);
            next = number.saturating_add(1);
            rows.push(RowSpan { number, start: data_start + s, end: data_start + end });
        }
        Ok(RowIndex { data_start, data_end, rows, row_open, self_closing: false })
    }

    fn find(&self, number: u32) -> Result<usize, usize> {
        self.rows.binary_search_by_key(&number, |r| r.number)
    }

    /// A row has something in `first..=last` that an append must not write over: a value or a
    /// formula. Cells that only carry a style are blank, and the new row takes their place.
    fn row_has_values_in(&self, xml: &[u8], row: &RowSpan, first: u16, last: u16) -> bool {
        parse_cells(&xml[row.start..row.end]).iter().any(|c| c.has_value && (first..=last).contains(&c.col))
    }
}

/// A cell as found in the sheet XML.
#[derive(Debug, Clone)]
struct FoundCell {
    /// The row in the cell's own reference, when it has one.
    row: Option<u32>,
    col: u16,
    start: usize,
    end: usize,
    style: u32,
    cm: Option<String>,
    formula: Option<String>,
    shared_si: Option<u32>,
    /// It holds a value or a formula; a cell with only a style is blank.
    has_value: bool,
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
                let at = t.attr(b"r").and_then(crate::cell::parse_cell_bytes);
                let (row_of, col) = (at.map(|(r, _)| r), at.map_or(next_col, |(_, c)| c));
                next_col = col + 1;
                let style = t.attr(b"s").and_then(|v| std::str::from_utf8(v).ok()?.parse().ok()).unwrap_or(0);
                let cm = t.attr_str(b"cm").map(|c| c.into_owned());
                let mut formula = None;
                let mut shared_si = None;
                let mut has_value = false;
                if !empty {
                    loop {
                        match r.next() {
                            Event::Start(v) if matches!(v.local_name(), b"v" | b"is") => {
                                has_value = true;
                                r.skip_element();
                            }
                            Event::Empty(v) if matches!(v.local_name(), b"v" | b"is") => has_value = true,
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
                has_value |= formula.is_some();
                out.push(FoundCell { row: row_of, col, start: before, end: r.position(), style, cm, formula, shared_si, has_value });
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
    // The rows already there must be in order, or the rows put among them cannot be.
    if let Some(w) = index.rows.windows(2).find(|w| w[1].number <= w[0].number) {
        return Err(crate::error::xml_error(
            "worksheet",
            format!("row {} comes after row {}: the rows of a sheet must be in increasing order", w[1].number + 1, w[0].number + 1),
        ));
    }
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
            check_emitted_row(&row_buf, r)?;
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
                check_emitted_row(&row_buf, r)?;
                out.extend_from_slice(&row_buf);
                cursor = span.end;
            }
            Err(i) => {
                let at = index.rows.get(i).map_or(index.data_end, |s| s.start);
                out.extend_from_slice(&xml[cursor..at]);
                new_row(&mut row_buf, r, cells, &prefix, &cols);
                check_emitted_row(&row_buf, r)?;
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

/// The last check on every row this module writes: its cells sit in that row, in increasing column
/// order, none twice. A row that fails is refused, since Excel would offer to repair the file.
fn check_emitted_row(row: &[u8], r: u32) -> Result<()> {
    let mut last: Option<u16> = None;
    for c in parse_cells(row) {
        if c.row.is_some_and(|cell_row| cell_row != r) || last.is_some_and(|l| c.col <= l) {
            return Err(crate::error::xml_error(
                "worksheet",
                format!(
                    "row {} would be written with cell {} out of place (cells must be in this row, in column order, none twice)",
                    r + 1,
                    crate::cell::cell_name(r, c.col)
                ),
            ));
        }
        last = Some(c.col);
    }
    Ok(())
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

/// Writes the file next to the old one under a temporary name, then swaps it in, so a crash halfway
/// never leaves half a workbook where the old one was.
pub(crate) fn save_atomically(path: &Path, bytes: &[u8]) -> Result<()> {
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

#[cfg(test)]
mod edit_tests;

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

    fn text_edit(text: &str) -> CellEdit {
        CellEdit { value: NewValue::Text(text.into()), style: Some(0), cm: None, stored: None }
    }

    fn sheet(rows: &str) -> Vec<u8> {
        format!("<worksheet><dimension ref=\"A1:B9\"/><sheetData>{rows}</sheetData></worksheet>").into_bytes()
    }

    fn count(haystack: &[u8], needle: &str) -> usize {
        memmem::find_iter(haystack, needle.as_bytes()).count()
    }

    #[test]
    fn blank_rows_are_filled_not_repeated() {
        let xml = sheet(
            r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="2" spans="1:2" ht="15"/><row r="3" spans="1:2" ht="15"><c r="A3" s="4"/></row>"#,
        );
        let mut edits = BTreeMap::new();
        edits.insert(1, BTreeMap::from([(0u16, text_edit("x")), (1u16, text_edit("y"))]));
        edits.insert(2, BTreeMap::from([(0u16, text_edit("z"))]));
        let out = splice_sheet(&xml, &edits, &[]).unwrap();
        assert_eq!(count(&out, "<row r=\"2\""), 1, "{}", String::from_utf8_lossy(&out));
        assert_eq!(count(&out, "<row r=\"3\""), 1, "{}", String::from_utf8_lossy(&out));
        assert_eq!(count(&out, "r=\"A3\""), 1, "{}", String::from_utf8_lossy(&out));
        assert_eq!(count(&out, "r=\"A2\""), 1);
        assert_eq!(count(&out, "r=\"B2\""), 1);
    }

    #[test]
    fn a_sheet_with_repeated_or_backwards_rows_is_refused() {
        let mut edits = BTreeMap::new();
        edits.insert(6, BTreeMap::from([(0u16, text_edit("x"))]));
        for rows in [r#"<row r="3"/><row r="3"/>"#, r#"<row r="5"/><row r="4"/>"#] {
            let err = splice_sheet(&sheet(rows), &edits, &[]).unwrap_err();
            assert!(matches!(err, Error::Xml { .. }), "{err}");
            assert!(err.to_string().contains("increasing order"), "{err}");
        }
        assert!(splice_sheet(&sheet(r#"<row r="3"/><row r="4"/>"#), &edits, &[]).is_ok());
    }

    #[test]
    fn a_row_with_cells_out_of_order_is_refused() {
        let mut edits = BTreeMap::new();
        edits.insert(2, BTreeMap::from([(5u16, text_edit("x"))]));
        // Row 3 already holds C3 twice, and F3 before B3: rewriting it would carry that into the file.
        for cells in [r#"<c r="C3"/><c r="C3"/>"#, r#"<c r="F3"/><c r="B3"/>"#] {
            let xml = sheet(&format!(r#"<row r="3">{cells}</row>"#));
            let mut e = BTreeMap::new();
            e.insert(2, BTreeMap::from([(0u16, text_edit("x"))]));
            let err = splice_sheet(&xml, &e, &[]).unwrap_err();
            assert!(matches!(err, Error::Xml { .. }), "{err}");
        }
        assert!(splice_sheet(&sheet(r#"<row r="3"><c r="B3"/><c r="C3"/></row>"#), &edits, &[]).is_ok());
    }

    #[test]
    fn emitted_rows_are_checked_for_place_and_order() {
        assert!(check_emitted_row(br#"<row r="4"><c r="A4"/><c r="C4"/></row>"#, 3).is_ok());
        assert!(check_emitted_row(br#"<row r="4"/>"#, 3).is_ok());
        assert!(check_emitted_row(br#"<row r="4"><c r="B4"/><c r="B4"/></row>"#, 3).is_err());
        assert!(check_emitted_row(br#"<row r="4"><c r="C4"/><c r="A4"/></row>"#, 3).is_err());
        assert!(check_emitted_row(br#"<row r="4"><c r="A5"/></row>"#, 3).is_err());
    }
}
