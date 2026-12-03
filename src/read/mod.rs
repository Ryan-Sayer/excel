//! Reading workbooks.

mod range;
mod rows;
mod strings;
mod styles;

use std::path::Path;

pub use range::Range;
pub use rows::{Cell, Row, Rows};
pub(crate) use rows::{ERRORS, RawCell, Slot, error_code};
pub(crate) use strings::SharedStrings;
pub(crate) use styles::Styles;

use crate::cell::Area;
use crate::error::{Error, Result};
use crate::package::{DefinedName, SheetInfo, read_rels, read_workbook};
use crate::xml::{Event, Reader, local};
use crate::zip::Archive;

/// What a cell holds.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Value<'a> {
    /// Nothing.
    Empty,
    /// A number.
    Number(f64),
    /// A number formatted as a date or time: the serial number (see [`crate::date`]).
    Date(f64),
    /// Text.
    Text(&'a str),
    /// TRUE or FALSE.
    Bool(bool),
    /// An error such as `#N/A`.
    Error(&'static str),
}

impl<'a> Value<'a> {
    /// The text, if this is text.
    pub fn as_str(&self) -> Option<&'a str> {
        match self {
            Value::Text(s) => Some(s),
            _ => None,
        }
    }

    /// The number, if this is a number or a date.
    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Value::Number(n) | Value::Date(n) => Some(*n),
            _ => None,
        }
    }

    /// True for an empty cell, or one holding empty text.
    pub fn is_empty(&self) -> bool {
        matches!(self, Value::Empty) || matches!(self, Value::Text(s) if s.is_empty())
    }

    /// The value as plain text: numbers in their shortest form, dates as `YYYY-MM-DD` (with the time
    /// when there is one), booleans as `TRUE`/`FALSE`.
    pub fn to_text(&self) -> String {
        match self {
            Value::Empty => String::new(),
            Value::Number(n) => format_number(*n),
            Value::Date(n) => {
                let d = crate::date::from_serial(*n, false);
                if n.fract() == 0.0 { d.ymd() } else { format!("{} {:02}:{:02}:{:02}", d.ymd(), d.hour, d.minute, d.second as u32) }
            }
            Value::Text(s) => s.to_string(),
            Value::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            Value::Error(e) => e.to_string(),
        }
    }
}

/// A number written the way Excel stores it: shortest round-trip form, exponent only when huge or tiny.
pub(crate) fn format_number(n: f64) -> String {
    if n == 0.0 {
        return "0".to_string();
    }
    let a = n.abs();
    if (1e-6..1e16).contains(&a) { format!("{n}") } else { format!("{n:E}") }
}

/// A table (Insert › Table) as the file defines it.
#[derive(Debug, Clone, PartialEq)]
pub struct Table {
    /// The table's name, used in formulas (`Ledger[Client]`).
    pub name: String,
    /// The sheet the table is on.
    pub sheet: String,
    /// Everything the table covers, header and totals rows included.
    pub area: Area,
    /// Header rows (0 or 1).
    pub header_rows: u32,
    /// Totals rows (0 or 1).
    pub totals_rows: u32,
    /// The columns, left to right.
    pub columns: Vec<TableColumn>,
    pub(crate) part: String,
    pub(crate) sheet_part: String,
}

/// A table column.
#[derive(Debug, Clone, PartialEq)]
pub struct TableColumn {
    /// The heading.
    pub name: String,
    /// The calculated column formula every row takes, as stored, if the column has one.
    pub formula: Option<String>,
}

impl Table {
    /// The rows between the header and any totals row.
    pub fn data_area(&self) -> Option<Area> {
        let first = self.area.first_row + self.header_rows;
        let last = self.area.last_row.checked_sub(self.totals_rows)?;
        (first <= last).then(|| Area::new(first, self.area.first_col, last, self.area.last_col))
    }

    /// The zero-based sheet column of a heading.
    pub fn column(&self, heading: &str) -> Option<u16> {
        self.columns.iter().position(|c| c.name.eq_ignore_ascii_case(heading)).map(|i| self.area.first_col + i as u16)
    }
}

/// A workbook opened for reading.
pub struct Workbook {
    pub(crate) archive: Archive,
    sheets: Vec<SheetInfo>,
    names: Vec<DefinedName>,
    date1904: bool,
    strings: SharedStrings,
    pub(crate) styles: Styles,
    /// An `.xls` workbook's rows, read whole when it was opened; `None` for `.xlsx`.
    pub(crate) xls: Option<crate::xls::XlsSheets>,
}

impl Workbook {
    /// Opens an `.xlsx`, `.xlsm` or Excel 97–2003 `.xls` file.
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_bytes(std::fs::read(path)?)
    }

    /// Reads a workbook already in memory.
    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        if crate::xls::is_compound(&bytes) {
            let book = crate::xls::read(&bytes)?;
            return Ok(Workbook {
                archive: Archive::empty(),
                sheets: book.sheets,
                names: Vec::new(),
                date1904: book.date1904,
                strings: book.strings,
                styles: book.styles,
                xls: Some(book.data),
            });
        }
        let archive = Archive::new(bytes)?;
        let wb = read_workbook(&archive)?;
        let strings = match wb.rels.iter().find(|r| r.is("sharedStrings")) {
            Some(rel) if archive.contains(&rel.target) => SharedStrings::parse(&archive.read(&rel.target)?)?,
            _ => SharedStrings::default(),
        };
        let styles = match wb.rels.iter().find(|r| r.is("styles")) {
            Some(rel) if archive.contains(&rel.target) => Styles::parse(&archive.read(&rel.target)?)?,
            _ => Styles::default(),
        };
        Ok(Workbook { archive, sheets: wb.sheets, names: wb.names, date1904: wb.date1904, strings, styles, xls: None })
    }

    /// The sheets in tab order.
    pub fn sheets(&self) -> &[SheetInfo] {
        &self.sheets
    }

    /// The sheet names in tab order.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.sheets.iter().map(|s| s.name.as_str()).collect()
    }

    /// Names defined in the workbook.
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.names
    }

    /// True when the workbook counts dates from 1904 (old Mac workbooks).
    pub fn is_1904(&self) -> bool {
        self.date1904
    }

    /// The number format code of a cell style.
    pub fn number_format(&self, style: u32) -> &str {
        self.styles.formats.get(style as usize).map_or("General", String::as_str)
    }

    fn sheet_info(&self, name: &str) -> Result<&SheetInfo> {
        self.sheets
            .iter()
            .find(|s| s.name == name)
            .or_else(|| self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(name)))
            .ok_or_else(|| Error::NoSuchSheet(name.to_string()))
    }

    /// Streams a sheet's rows. Uses little memory whatever the sheet's size.
    ///
    /// ```no_run
    /// let book = xlcraft::Workbook::open("ledger.xlsx")?;
    /// let mut rows = book.rows("Data")?;
    /// while let Some(row) = rows.next_row()? {
    ///     println!("{} {:?}", row.index, row.get(10));
    /// }
    /// # Ok::<(), xlcraft::Error>(())
    /// ```
    pub fn rows(&self, sheet: &str) -> Result<Rows<'_>> {
        let info = self.sheet_info(sheet)?;
        if !info.is_worksheet {
            return Err(Error::Unsupported(format!("{sheet:?} is a chart or dialog sheet, not a worksheet")));
        }
        self.rows_of_part(&info.part)
    }

    /// True for an Excel 97–2003 workbook (`.xls`).
    pub fn is_xls(&self) -> bool {
        self.xls.is_some()
    }

    pub(crate) fn rows_of_part(&self, part: &str) -> Result<Rows<'_>> {
        if self.xls.is_some() {
            let sheet = part.strip_prefix("xls:").and_then(|i| i.parse().ok()).ok_or_else(|| Error::NoSuchSheet(part.to_string()))?;
            return Ok(Rows::xls(self, part.to_string(), sheet));
        }
        Ok(Rows::new(self, part.to_string(), self.archive.stream(part)?))
    }

    fn worksheet_part(&self, sheet: &str) -> Result<String> {
        let info = self.sheet_info(sheet)?;
        if !info.is_worksheet {
            return Err(Error::Unsupported(format!("{sheet:?} is a chart or dialog sheet, not a worksheet")));
        }
        Ok(info.part.clone())
    }

    /// Reads a whole sheet into a grid.
    pub fn range(&self, sheet: &str) -> Result<Range<'_>> {
        Range::read(self, &self.worksheet_part(sheet)?, None, false)
    }

    /// Reads a whole sheet into a grid, with each cell's formula.
    pub fn range_with_formulas(&self, sheet: &str) -> Result<Range<'_>> {
        Range::read(self, &self.worksheet_part(sheet)?, None, true)
    }

    /// Every table in the workbook.
    pub fn tables(&self) -> Result<Vec<Table>> {
        let mut out = Vec::new();
        if self.xls.is_some() {
            // Tables in an .xls are not read.
            return Ok(out);
        }
        for sheet in &self.sheets {
            for rel in read_rels(&self.archive, &sheet.part)?.iter().filter(|r| r.is("table") && !r.external) {
                out.push(parse_table(&self.archive.read(&rel.target)?, &rel.target, sheet)?);
            }
        }
        Ok(out)
    }

    /// A table by name (case-insensitive, as in Excel).
    pub fn table(&self, name: &str) -> Result<Table> {
        self.tables()?.into_iter().find(|t| t.name.eq_ignore_ascii_case(name)).ok_or_else(|| Error::NoSuchTable(name.to_string()))
    }

    /// A table's cells, header row included, as a grid covering exactly the table.
    pub fn table_range(&self, name: &str) -> Result<(Table, Range<'_>)> {
        let table = self.table(name)?;
        let range = Range::read(self, &table.sheet_part, Some(table.area), false)?;
        Ok((table, range))
    }

    pub(crate) fn value_of<'a>(&'a self, slot: Slot, text: &'a str) -> Value<'a> {
        match slot {
            Slot::Empty => Value::Empty,
            Slot::Number(n) => Value::Number(n),
            Slot::Date(n) => Value::Date(n),
            Slot::Bool(b) => Value::Bool(b),
            Slot::Shared(i) => self.strings.get(i).map_or(Value::Empty, Value::Text),
            Slot::Inline(s, l) => Value::Text(&text[s as usize..(s + l) as usize]),
            Slot::Error(e) => Value::Error(ERRORS[e as usize]),
        }
    }
}

pub(crate) fn parse_table(bytes: &[u8], part: &str, sheet: &SheetInfo) -> Result<Table> {
    let mut r = Reader::new(bytes);
    let mut table = Table {
        name: String::new(),
        sheet: sheet.name.clone(),
        area: Area::new(0, 0, 0, 0),
        header_rows: 1,
        totals_rows: 0,
        columns: Vec::new(),
        part: part.to_string(),
        sheet_part: sheet.part.clone(),
    };
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"table" => {
                table.name = t.attr_str(b"displayName").or_else(|| t.attr_str(b"name")).unwrap_or_default().into_owned();
                table.area = Area::parse(&t.attr_str(b"ref").unwrap_or_default())?;
                table.header_rows = t.attr_str(b"headerRowCount").and_then(|v| v.parse().ok()).unwrap_or(1);
                table.totals_rows = t.attr_str(b"totalsRowCount").and_then(|v| v.parse().ok()).unwrap_or(0);
            }
            Event::Empty(t) if t.local_name() == b"tableColumn" => {
                table.columns.push(TableColumn { name: t.attr_str(b"name").unwrap_or_default().into_owned(), formula: None });
            }
            Event::Start(t) if t.local_name() == b"tableColumn" => {
                let name = t.attr_str(b"name").unwrap_or_default().into_owned();
                let mut formula = None;
                loop {
                    match r.next() {
                        Event::Start(c) if c.local_name() == b"calculatedColumnFormula" => formula = Some(r.read_text()),
                        Event::Start(_) => r.skip_element(),
                        Event::End(n) if local(n) == b"tableColumn" => break,
                        Event::Eof => break,
                        _ => {}
                    }
                }
                table.columns.push(TableColumn { name, formula });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(table)
}
