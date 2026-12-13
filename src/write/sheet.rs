//! A worksheet being written.

use std::collections::HashMap;

use super::chart::Chart;
use super::drawing::Placed;
use super::format::{Format, FormatId};
use super::image::Image;
use crate::cell::{Area, MAX_COL, MAX_ROW, push_cell_name, push_u32};
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::escape::{escape_attr_into, escape_into, escape_plain_into};
use crate::read::{format_number, push_number};

/// Text kept once per sheet, however many cells repeat it: every distinct text once, end to end in
/// one buffer, found again through a table of ids.
#[derive(Default)]
pub(crate) struct Interner {
    text: String,
    /// Where each item ends in `text` (it starts where the one before ends).
    ends: Vec<usize>,
    table: hashbrown::HashTable<u32>,
    hasher: foldhash::fast::RandomState,
}

impl Interner {
    pub fn id(&mut self, text: &str) -> u32 {
        use std::hash::BuildHasher;
        let hash = self.hasher.hash_one(text);
        let Interner { text: all, ends, table, hasher } = self;
        let item = |id: u32| {
            let id = id as usize;
            &all[if id == 0 { 0 } else { ends[id - 1] }..ends[id]]
        };
        if let Some(&id) = table.find(hash, |&id| item(id) == text) {
            return id;
        }
        let id = ends.len() as u32;
        table.insert_unique(hash, id, |&id| hasher.hash_one(item(id)));
        all.push_str(text);
        ends.push(all.len());
        id
    }

    /// The text with this id.
    #[inline]
    pub fn get(&self, id: u32) -> &str {
        let id = id as usize;
        &self.text[if id == 0 { 0 } else { self.ends[id - 1] }..self.ends[id]]
    }

    /// How many distinct texts there are.
    pub fn len(&self) -> usize {
        self.ends.len()
    }
}

/// A formula's last result, which Excel shows until it recalculates.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Cached {
    None,
    Number(f64),
    Text(u32),
    Bool(bool),
    Error(CellError),
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Data {
    Number(f64),
    Text(u32),
    /// Rich text: an index into the sheet's rich strings.
    Rich(u32),
    Bool(bool),
    Blank,
    Error(CellError),
    Formula {
        id: u32,
        cached: Cached,
        dynamic: bool,
    },
}

/// One written cell, packed into 24 bytes (a sheet holds one per cell until it is written out).
/// [`data`](CellRec::data) gives its value back as a [`Data`].
#[derive(Debug, Clone, Copy)]
pub(crate) struct CellRec {
    /// The number's bits, the text or rich-text id, the boolean, the error code, or a formula's
    /// cached result (whose kind is in `flags`).
    bits: u64,
    pub row: u32,
    pub style: u32,
    /// A formula's id.
    aux: u32,
    pub col: u16,
    kind: u8,
    /// A formula's cached-result kind (low three bits) and whether it is dynamic (`DYNAMIC`).
    flags: u8,
}

const _: () = assert!(std::mem::size_of::<CellRec>() == 24);

const NUMBER: u8 = 0;
const TEXT: u8 = 1;
const RICH: u8 = 2;
const BOOL: u8 = 3;
const BLANK: u8 = 4;
const ERROR: u8 = 5;
const FORMULA: u8 = 6;
const DYNAMIC: u8 = 8;

impl CellRec {
    pub(crate) fn new(row: u32, col: u16, style: u32, data: Data) -> Self {
        let mut c = CellRec { bits: 0, row, style, aux: 0, col, kind: 0, flags: 0 };
        c.set_data(data);
        c
    }

    pub(crate) fn set_data(&mut self, data: Data) {
        let (kind, bits, aux, flags) = match data {
            Data::Number(n) => (NUMBER, n.to_bits(), 0, 0),
            Data::Text(id) => (TEXT, id.into(), 0, 0),
            Data::Rich(id) => (RICH, id.into(), 0, 0),
            Data::Bool(b) => (BOOL, b.into(), 0, 0),
            Data::Blank => (BLANK, 0, 0, 0),
            Data::Error(e) => (ERROR, e as u64, 0, 0),
            Data::Formula { id, cached, dynamic } => {
                let (k, bits) = match cached {
                    Cached::None => (0, 0),
                    Cached::Number(n) => (1, n.to_bits()),
                    Cached::Text(t) => (2, t.into()),
                    Cached::Bool(b) => (3, b.into()),
                    Cached::Error(e) => (4, e as u64),
                };
                (FORMULA, bits, id, k | if dynamic { DYNAMIC } else { 0 })
            }
        };
        (self.kind, self.bits, self.aux, self.flags) = (kind, bits, aux, flags);
    }

    #[inline]
    pub(crate) fn data(&self) -> Data {
        let error = |bits: u64| CellError::ALL[bits as usize];
        match self.kind {
            NUMBER => Data::Number(f64::from_bits(self.bits)),
            TEXT => Data::Text(self.bits as u32),
            RICH => Data::Rich(self.bits as u32),
            BOOL => Data::Bool(self.bits != 0),
            BLANK => Data::Blank,
            ERROR => Data::Error(error(self.bits)),
            _ => Data::Formula {
                id: self.aux,
                cached: match self.flags & 7 {
                    0 => Cached::None,
                    1 => Cached::Number(f64::from_bits(self.bits)),
                    2 => Cached::Text(self.bits as u32),
                    3 => Cached::Bool(self.bits != 0),
                    _ => Cached::Error(error(self.bits)),
                },
                dynamic: self.flags & DYNAMIC != 0,
            },
        }
    }
}

/// A value to write into a cell with [`Worksheet::write`]. Numbers, text, booleans and `Option` of
/// them convert into it, so you rarely name it; build `Date`, `Error` and `Blank` by name.
///
/// ```
/// use excel::write::{CellValue, Workbook};
/// use excel::CellError;
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Values")?;
/// let sheet = book.sheet(id);
/// sheet.write(0, 0, "text", None)?; // &str
/// sheet.write(1, 0, 12.5, None)?; // f64 (i32, i64 and u32 work too)
/// sheet.write(2, 0, true, None)?; // bool
/// sheet.write(3, 0, CellValue::Date(excel::date::serial(2026, 11, 1)), None)?;
/// sheet.write(4, 0, CellValue::Error(CellError::NotAvailable), None)?;
/// sheet.write(5, 0, None::<f64>, None)?; // None is blank
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum CellValue<'a> {
    /// A number. NaN and infinity are refused: Excel cannot store them.
    Number(f64),
    /// Text, up to 32,767 characters. Empty text is written as a blank cell.
    Text(&'a str),
    /// TRUE or FALSE.
    Bool(bool),
    /// A date or time as an Excel serial number (see [`crate::date::serial`]); give the cell a date
    /// format, or it shows as a number. It is stored exactly as a `Number` is.
    Date(f64),
    /// An error such as `#N/A`, as the cell's value (or as a formula's cached result).
    Error(CellError),
    /// Nothing, but the cell keeps its format. Also what `None` converts to.
    Blank,
}

impl From<f64> for CellValue<'_> {
    fn from(n: f64) -> Self {
        CellValue::Number(n)
    }
}
impl From<i64> for CellValue<'_> {
    fn from(n: i64) -> Self {
        CellValue::Number(n as f64)
    }
}
impl From<i32> for CellValue<'_> {
    fn from(n: i32) -> Self {
        CellValue::Number(n as f64)
    }
}
impl From<u32> for CellValue<'_> {
    fn from(n: u32) -> Self {
        CellValue::Number(n as f64)
    }
}
impl<'a> From<&'a str> for CellValue<'a> {
    fn from(s: &'a str) -> Self {
        CellValue::Text(s)
    }
}
impl<'a> From<&'a String> for CellValue<'a> {
    fn from(s: &'a String) -> Self {
        CellValue::Text(s)
    }
}
impl From<bool> for CellValue<'_> {
    fn from(b: bool) -> Self {
        CellValue::Bool(b)
    }
}
impl<'a, T: Into<CellValue<'a>>> From<Option<T>> for CellValue<'a> {
    fn from(v: Option<T>) -> Self {
        v.map_or(CellValue::Blank, Into::into)
    }
}

#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct ColInfo {
    pub first: u16,
    pub last: u16,
    pub width: Option<f64>,
    pub style: Option<u32>,
    pub hidden: bool,
}

#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct RowInfo {
    pub height: Option<f64>,
    pub hidden: bool,
    pub style: Option<u32>,
}

/// A table to put on a sheet (Insert › Table), added with [`Worksheet::add_table`]: a named block
/// with a heading row, filter buttons, banded rows and optional calculated columns.
///
/// This describes a table to *write*. Do not confuse it with [`crate::Table`], which is a table read
/// from a file.
///
/// ```
/// use excel::Area;
/// use excel::write::{Table, TableColumn, Workbook};
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Items")?;
/// let sheet = book.sheet(id);
/// // The heading row and two data rows, three columns. The headings are written for you.
/// sheet.add_table(
///     Table::new(
///         "Items",
///         Area::new(0, 0, 2, 2),
///         vec![TableColumn::new("Name"), TableColumn::new("Price"), TableColumn::new("With VAT").formula("=[@Price]*1.15")],
///     )
///     .style("Table Style Light 9"),
/// )?;
/// sheet.write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
/// sheet.write(2, 0, "Ruler", None)?.write(2, 1, 8.0, None)?;
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct Table {
    pub(crate) name: String,
    pub(crate) area: Area,
    pub(crate) columns: Vec<TableColumn>,
    pub(crate) style: String,
    pub(crate) autofilter: bool,
    pub(crate) banded_rows: bool,
}

/// A column of a [`Table`] you write. Do not confuse it with [`crate::TableColumn`], which is a column
/// of a table read from a file.
#[derive(Debug, Clone)]
pub struct TableColumn {
    pub(crate) header: String,
    pub(crate) formula: Option<String>,
    pub(crate) format: Option<FormatId>,
}

impl TableColumn {
    /// A column with a heading. The heading must be text with something in it, at most 255 characters,
    /// and different from the other headings (ignoring case), or [`Worksheet::add_table`] refuses it.
    pub fn new(header: &str) -> Self {
        TableColumn { header: header.to_string(), formula: None, format: None }
    }

    /// A calculated column: every row takes this formula (as typed in Excel, `[@Column]` allowed, newer
    /// functions without any prefix). Rows you write a value into keep that value, as an override.
    /// Excel keeps the formula for the column, so rows someone adds in Excel get it too.
    pub fn formula(mut self, formula: &str) -> Self {
        self.formula = Some(formula.to_string());
        self
    }

    /// The format of the column's cells, which new rows typed into the table in Excel also take. Of the
    /// format, the font, fill, number format and borders apply.
    pub fn format(mut self, format: FormatId) -> Self {
        self.format = Some(format);
        self
    }
}

impl Table {
    /// A table called `name` covering `area`, its first row the headings, with Excel's default blue
    /// style. `columns` must have one entry for each column of the area. The rules (a name Excel
    /// accepts, at least one data row, no overlaps) are checked by [`Worksheet::add_table`].
    pub fn new(name: &str, area: Area, columns: Vec<TableColumn>) -> Self {
        Table { name: name.to_string(), area, columns, style: "TableStyleMedium2".into(), autofilter: true, banded_rows: true }
    }

    /// One of Excel's table style names, such as `TableStyleMedium2` or `TableStyleLight9`. Spaces are
    /// removed, so `"Table Style Light 9"` works. The name is not checked; Excel ignores one it does
    /// not know.
    pub fn style(mut self, style: &str) -> Self {
        self.style = style.replace(' ', "");
        self
    }

    /// Hide the filter buttons in the header row.
    pub fn without_filter(mut self) -> Self {
        self.autofilter = false;
        self
    }
}

/// When a conditional format applies, for [`Worksheet::conditional_format`].
///
/// ```
/// use excel::write::Rule;
///
/// // A formula, written for the top-left cell of the range; Excel moves it along for the others.
/// let _ = Rule::Expression("=A1<50".into());
/// // The cell compared with a value: `between` takes a second one.
/// let _ = Rule::CellIs("greaterThan", "90".into(), None);
/// let _ = Rule::CellIs("between", "40".into(), Some("60".into()));
/// ```
#[derive(Debug, Clone)]
pub enum Rule {
    /// When the formula (relative to the top-left cell of the range) is true. Written as you type it
    /// in Excel, with or without the `=`.
    Expression(String),
    /// When the cell compares with a value or formula: the operator is one of `greaterThan`,
    /// `lessThan`, `equal`, `notEqual`, `greaterThanOrEqual`, `lessThanOrEqual`, `between` or
    /// `notBetween`; then the value, and a second value for `between` and `notBetween` only. The
    /// operator is not checked: a misspelt one makes a file Excel complains about.
    CellIs(&'static str, String, Option<String>),
}

#[derive(Debug, Clone)]
pub(crate) struct ConditionalFormat {
    pub areas: Vec<Area>,
    pub rule: Rule,
    pub format: Format,
    pub stop: bool,
}

/// What a data validation allows.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DvKind {
    List,
    Date,
    Whole,
    Decimal,
    TextLength,
    Custom,
}

/// A data validation rule (Data › Data Validation): a dropdown list or limits on what may be typed.
/// Make one with a constructor, adjust it with the methods, and add it with
/// [`Worksheet::data_validation`].
///
/// By default a value that breaks the rule is refused (Excel's "stop" style).
///
/// ```
/// use excel::Area;
/// use excel::write::{DataValidation, Workbook};
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Form")?;
/// let sheet = book.sheet(id);
/// sheet.data_validation(DataValidation::list_of(Area::new(1, 0, 20, 0), &["Open", "Closed"]));
/// sheet.data_validation(
///     DataValidation::whole(Area::new(1, 1, 20, 1), "greaterThanOrEqual", 1.0)
///         .input_message("Quantity", "Enter 1 or more")
///         .error_message("Not allowed", "Use a whole number, 1 or more"),
/// );
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct DataValidation {
    areas: Vec<Area>,
    kind: DvKind,
    operator: Option<&'static str>,
    formula1: String,
    formula2: Option<String>,
    error_style: &'static str,
    error: Option<(String, String)>,
    input: Option<(String, String)>,
    dropdown: bool,
    allow_blank: bool,
}

impl DataValidation {
    fn new(area: Area, kind: DvKind, operator: Option<&'static str>, formula1: String, formula2: Option<String>) -> Self {
        DataValidation {
            areas: vec![area],
            kind,
            operator,
            formula1,
            formula2,
            error_style: "stop",
            error: None,
            input: None,
            dropdown: true,
            allow_blank: true,
        }
    }

    /// A dropdown whose choices come from a range, a name or a table column, such as `=SubAgencyList` or
    /// `=Lists!$A$2:$A$9`. At most 255 characters.
    pub fn list_from(area: Area, source: &str) -> Self {
        Self::new(area, DvKind::List, None, crate::formula::to_file(source, None).text, None)
    }

    /// A dropdown of fixed choices. Excel stores them as one piece of text of at most 255 characters,
    /// so the list has to be short; use [`list_from`](DataValidation::list_from) for a long one.
    pub fn list_of(area: Area, choices: &[&str]) -> Self {
        let joined = choices.join(",").replace('"', "\"\"");
        Self::new(area, DvKind::List, None, format!("\"{joined}\""), None)
    }

    /// A date compared with a serial number ([`date::serial`](crate::date::serial)): the operator is
    /// one of the ones listed on [`Rule::CellIs`], other than `between` (use
    /// [`date_between`](DataValidation::date_between)).
    pub fn date(area: Area, operator: &'static str, serial: f64) -> Self {
        Self::new(area, DvKind::Date, Some(operator), format_number(serial), None)
    }

    /// A date between two serial numbers.
    pub fn date_between(area: Area, first: f64, last: f64) -> Self {
        Self::new(area, DvKind::Date, Some("between"), format_number(first), Some(format_number(last)))
    }

    /// A whole number compared with a value: the operator is one of the ones listed on [`Rule::CellIs`],
    /// other than `between`.
    pub fn whole(area: Area, operator: &'static str, value: f64) -> Self {
        Self::new(area, DvKind::Whole, Some(operator), format_number(value), None)
    }

    /// A number (with or without a fraction) compared with a value: the operator is one of the ones
    /// listed on [`Rule::CellIs`], other than `between`.
    pub fn decimal(area: Area, operator: &'static str, value: f64) -> Self {
        Self::new(area, DvKind::Decimal, Some(operator), format_number(value), None)
    }

    /// Text no longer than `max` characters.
    pub fn text_up_to(area: Area, max: u32) -> Self {
        Self::new(area, DvKind::TextLength, Some("lessThanOrEqual"), max.to_string(), None)
    }

    /// Anything that makes the formula true, written for the top-left cell of the area (as in a
    /// conditional format): `=COUNTIF($A$2:$A$20,A2)=1` allows each value once.
    pub fn custom(area: Area, formula: &str) -> Self {
        Self::new(area, DvKind::Custom, None, crate::formula::to_file(formula, None).text, None)
    }

    /// Warn about a value that breaks the rule, but let the person keep it.
    pub fn warning(mut self) -> Self {
        self.error_style = "warning";
        self
    }

    /// Only tell the person; never block.
    pub fn information(mut self) -> Self {
        self.error_style = "information";
        self
    }

    /// The message shown when a value breaks the rule.
    pub fn error_message(mut self, title: &str, message: &str) -> Self {
        self.error = Some((title.to_string(), message.to_string()));
        self
    }

    /// The hint shown when the cell is selected.
    pub fn input_message(mut self, title: &str, message: &str) -> Self {
        self.input = Some((title.to_string(), message.to_string()));
        self
    }

    /// Hide the dropdown arrow of a list.
    pub fn without_dropdown(mut self) -> Self {
        self.dropdown = false;
        self
    }

    /// Whether an empty cell passes the rule (Excel's "Ignore blank"). On unless turned off.
    pub fn allow_blank(mut self, allow: bool) -> Self {
        self.allow_blank = allow;
        self
    }

    /// The areas the rule covers.
    pub(crate) fn areas(&self) -> &[Area] {
        &self.areas
    }

    /// The `<dataValidation>` element. `prefix` is the namespace prefix the sheet's elements use (`x:`
    /// or nothing), so the editor can add one to a sheet another program wrote.
    pub(crate) fn render(&self, out: &mut Vec<u8>, prefix: &str) {
        let kind = match self.kind {
            DvKind::List => "list",
            DvKind::Date => "date",
            DvKind::Whole => "whole",
            DvKind::Decimal => "decimal",
            DvKind::TextLength => "textLength",
            DvKind::Custom => "custom",
        };
        out.extend_from_slice(format!("<{prefix}dataValidation type=\"{kind}\"").as_bytes());
        if self.error_style != "stop" {
            out.extend_from_slice(format!(" errorStyle=\"{}\"", self.error_style).as_bytes());
        }
        if let Some(op) = self.operator.filter(|o| *o != "between") {
            out.extend_from_slice(format!(" operator=\"{op}\"").as_bytes());
        }
        if self.allow_blank {
            out.extend_from_slice(b" allowBlank=\"1\"");
        }
        if self.kind == DvKind::List && !self.dropdown {
            // Excel's flag is inverted: showDropDown="1" hides the arrow.
            out.extend_from_slice(b" showDropDown=\"1\"");
        }
        out.extend_from_slice(b" showInputMessage=\"1\" showErrorMessage=\"1\"");
        if let Some((title, msg)) = &self.error {
            out.extend_from_slice(b" errorTitle=\"");
            escape_attr_into(out, title);
            out.extend_from_slice(b"\" error=\"");
            escape_attr_into(out, msg);
            out.push(b'"');
        }
        if let Some((title, msg)) = &self.input {
            out.extend_from_slice(b" promptTitle=\"");
            escape_attr_into(out, title);
            out.extend_from_slice(b"\" prompt=\"");
            escape_attr_into(out, msg);
            out.push(b'"');
        }
        out.extend_from_slice(format!(" sqref=\"{}\"><{prefix}formula1>", sqref(&self.areas)).as_bytes());
        escape_plain_into(out, &self.formula1);
        out.extend_from_slice(format!("</{prefix}formula1>").as_bytes());
        if let Some(f2) = &self.formula2 {
            out.extend_from_slice(format!("<{prefix}formula2>").as_bytes());
            escape_plain_into(out, f2);
            out.extend_from_slice(format!("</{prefix}formula2>").as_bytes());
        }
        out.extend_from_slice(format!("</{prefix}dataValidation>").as_bytes());
    }

    /// Excel repairs a file whose rule or messages are longer than it allows: 255 characters for a
    /// list or formula, 32 for a message title, 255 for a message.
    pub(crate) fn check(&self) -> Result<()> {
        let over = |text: &str, max: usize| text.chars().count() > max;
        // A typed list is stored in quotes, which do not count.
        let quoted = self.kind == DvKind::List && self.formula1.starts_with('"');
        let limit = if quoted { 257 } else { 255 };
        if over(&self.formula1, limit) || self.formula2.as_deref().is_some_and(|f| over(f, 255)) {
            return Err(Error::Invalid("a data validation list or formula over 255 characters, which Excel cannot store".into()));
        }
        for (title, message) in self.error.iter().chain(self.input.iter()) {
            if over(title, 32) || over(message, 255) {
                return Err(Error::Invalid(
                    "a data validation message title over 32 characters or message over 255, which Excel cannot store".into(),
                ));
            }
        }
        Ok(())
    }
}

/// A worksheet in a [`super::Workbook`]. Write cells in any order; rows are sorted when saving.
///
/// You get one from [`Workbook::sheet`](super::Workbook::sheet). Rows and columns are zero-based.
/// Methods that cannot fail return `&mut Self`, and ones that can return `Result<&mut Self>`, so
/// calls chain with `?`. Features whose rules can only be checked once everything is written (merges,
/// filters, validations) are checked when the workbook is saved.
///
/// ```
/// use excel::write::{Format, Workbook};
///
/// let mut book = Workbook::new();
/// let bold = book.add_format(Format::new().bold());
/// let id = book.add_sheet("Report")?;
/// let sheet = book.sheet(id);
/// sheet.write(0, 0, "Item", Some(bold))?.write(0, 1, "Price", Some(bold))?;
/// sheet.write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
/// sheet.set_column_width(0, 1, 14.0).freeze_panes(1, 0);
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Worksheet {
    pub(crate) name: String,
    pub(crate) cells: Vec<CellRec>,
    pub(crate) texts: Interner,
    pub(crate) results: Interner,
    pub(crate) formulas: Interner,
    pub(crate) cols: Vec<ColInfo>,
    pub(crate) rows: HashMap<u32, RowInfo>,
    pub(crate) freeze: Option<(u32, u16)>,
    pub(crate) zoom: Option<u16>,
    pub(crate) tab_color: Option<super::Color>,
    pub(crate) hidden: bool,
    pub(crate) tables: Vec<Table>,
    pub(crate) conditional: Vec<ConditionalFormat>,
    pub(crate) scales: Vec<super::sparkline::ScaleFormat>,
    pub(crate) sparklines: Vec<super::sparkline::Sparklines>,
    pub(crate) validations: Vec<DataValidation>,
    pub(crate) merges: Vec<Area>,
    pub(crate) gridlines: bool,
    pub(crate) links: Vec<super::features::LinkRec>,
    pub(crate) notes: Vec<super::features::NoteRec>,
    pub(crate) filter: Option<Area>,
    pub(crate) rich: Vec<Vec<super::features::Run>>,
    pub(crate) drawings: Vec<Placed>,
    pub(crate) page: super::page::PageSetup,
    pub(crate) protected: bool,
}

pub(crate) fn check(row: u32, col: u16) -> Result<()> {
    if row > MAX_ROW || col > MAX_COL {
        return Err(Error::Invalid(format!("row {row}, column {col} is beyond Excel's last cell")));
    }
    Ok(())
}

impl Worksheet {
    pub(crate) fn new(name: String) -> Self {
        Worksheet {
            name,
            cells: Vec::new(),
            texts: Interner::default(),
            results: Interner::default(),
            formulas: Interner::default(),
            cols: Vec::new(),
            rows: HashMap::new(),
            freeze: None,
            zoom: None,
            tab_color: None,
            hidden: false,
            tables: Vec::new(),
            conditional: Vec::new(),
            scales: Vec::new(),
            sparklines: Vec::new(),
            validations: Vec::new(),
            merges: Vec::new(),
            gridlines: true,
            links: Vec::new(),
            notes: Vec::new(),
            filter: None,
            rich: Vec::new(),
            drawings: Vec::new(),
            page: super::page::PageSetup::default(),
            protected: false,
        }
    }

    /// The sheet's name, as given to [`Workbook::add_sheet`](super::Workbook::add_sheet).
    pub fn name(&self) -> &str {
        &self.name
    }

    pub(crate) fn push(&mut self, row: u32, col: u16, style: Option<FormatId>, data: Data) -> Result<()> {
        check(row, col)?;
        self.cells.push(CellRec::new(row, col, style.map_or(0, |f| f.0), data));
        Ok(())
    }

    /// Writes a value (zero-based row and column) with an optional format. A later write to the same
    /// cell wins; cells may be written in any order.
    ///
    /// The value is anything that converts into a [`CellValue`]. Empty text is written as a blank
    /// cell, and text goes up to 32,767 characters (counted in UTF-16 code units).
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for a cell past Excel's last (row 1,048,575, column 16,383), a number that is
    /// not finite, or text that is too long.
    ///
    /// ```
    /// use excel::write::{CellValue, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("S")?;
    /// let sheet = book.sheet(id);
    /// sheet.write(0, 0, "Name", None)?.write(0, 1, 42, None)?;
    /// assert!(sheet.write(0, 2, f64::NAN, None).is_err());
    /// assert!(sheet.write(2_000_000, 0, "too far down", None).is_err());
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn write<'a>(&mut self, row: u32, col: u16, value: impl Into<CellValue<'a>>, format: Option<FormatId>) -> Result<&mut Self> {
        let data = match value.into() {
            CellValue::Number(n) | CellValue::Date(n) => {
                if !n.is_finite() {
                    return Err(Error::Invalid(format!("{n} cannot be stored in a cell")));
                }
                Data::Number(n)
            }
            // Empty text is a blank cell (Excel never stores an empty string in a cell).
            CellValue::Text("") => Data::Blank,
            CellValue::Text(s) => {
                if too_long(s, 32_767) {
                    return Err(Error::Invalid("text over 32,767 characters".into()));
                }
                Data::Text(self.texts.id(s))
            }
            CellValue::Bool(b) => Data::Bool(b),
            CellValue::Error(e) => Data::Error(e),
            CellValue::Blank => Data::Blank,
        };
        self.push(row, col, format, data)?;
        Ok(self)
    }

    /// Writes a value at an `A1` address (`B3`; dollar signs and any case are fine).
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for text that is not a cell address, and those of [`write`](Worksheet::write).
    pub fn write_at<'a>(&mut self, cell: &str, value: impl Into<CellValue<'a>>, format: Option<FormatId>) -> Result<&mut Self> {
        let (r, c) = crate::cell::parse_cell(cell)?;
        self.write(r, c, value, format)
    }

    /// Writes a formula as you would type it in Excel (`=SUM(A1:A9)`, `=XLOOKUP([@Broker],…)`,
    /// `=F5#`). `cached` is the result Excel shows until it recalculates; the workbook asks Excel to
    /// recalculate when it opens, so it may be `CellValue::Blank`. Formulas whose functions return
    /// arrays (FILTER, XLOOKUP, GROUPBY, …) become dynamic arrays that spill.
    ///
    /// The formula is translated for the file (`_xlfn.` prefixes, `[@Column]` in a table, and so
    /// on; see [`formula::to_file`](crate::formula::to_file)) but not checked or calculated. Give a real
    /// `cached` result when other programs will read the file without calculating it. A run of
    /// identical formulas down a column is stored once, as Excel does
    /// ([`set_shared_formulas`](super::Workbook::set_shared_formulas)).
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for a cell past Excel's last, a formula over 8,192 characters, or a cached
    /// number that is not finite.
    ///
    /// ```
    /// use excel::write::{CellValue, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Calc")?;
    /// let sheet = book.sheet(id);
    /// sheet.write(0, 0, 10.0, None)?.write(1, 0, 20.0, None)?;
    /// sheet.formula(2, 0, "=SUM(A1:A2)", None, 30.0)?; // with its result
    /// sheet.formula(3, 0, "=XLOOKUP(10,A1:A2,A1:A2)", None, CellValue::Blank)?; // Excel works it out
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn formula<'a>(
        &mut self,
        row: u32,
        col: u16,
        formula: &str,
        format: Option<FormatId>,
        cached: impl Into<CellValue<'a>>,
    ) -> Result<&mut Self> {
        check_formula(formula)?;
        let cached = match cached.into() {
            CellValue::Number(n) | CellValue::Date(n) if !n.is_finite() => {
                return Err(Error::Invalid(format!("{n} cannot be stored as a formula's result")));
            }
            CellValue::Number(n) | CellValue::Date(n) => Cached::Number(n),
            CellValue::Text(s) => Cached::Text(self.results.id(s)),
            CellValue::Bool(b) => Cached::Bool(b),
            CellValue::Error(e) => Cached::Error(e),
            CellValue::Blank => Cached::None,
        };
        let id = self.formulas.id(formula);
        self.push(row, col, format, Data::Formula { id, cached, dynamic: false })?;
        Ok(self)
    }

    /// Writes a formula at an `A1` address. See [`formula`](Worksheet::formula).
    ///
    /// # Errors
    ///
    /// Those of [`formula`](Worksheet::formula), and [`Error::Invalid`] for text that is not a cell
    /// address.
    pub fn formula_at<'a>(
        &mut self,
        cell: &str,
        formula: &str,
        format: Option<FormatId>,
        cached: impl Into<CellValue<'a>>,
    ) -> Result<&mut Self> {
        let (r, c) = crate::cell::parse_cell(cell)?;
        self.formula(r, c, formula, format, cached)
    }

    /// Writes a formula that always spills as a dynamic array, even if none of its functions is one
    /// Excel marks as returning arrays (`=MMULT(…)`, `=A1:A9*2`). It has no cached result; Excel works
    /// it out when the file opens.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for a cell past Excel's last or a formula over 8,192 characters.
    ///
    /// ```
    /// # let mut book = excel::write::Workbook::new();
    /// # let id = book.add_sheet("S")?;
    /// book.sheet(id).dynamic_formula(0, 2, "=A1:A3*2", None)?; // spills into C1:C3
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn dynamic_formula(&mut self, row: u32, col: u16, formula: &str, format: Option<FormatId>) -> Result<&mut Self> {
        check_formula(formula)?;
        let id = self.formulas.id(formula);
        self.push(row, col, format, Data::Formula { id, cached: Cached::None, dynamic: true })?;
        Ok(self)
    }

    /// Sets the width (in characters, as Excel's column width box) of columns `first..=last`. Excel's
    /// widest column is 255; a width that is not a number is ignored.
    pub fn set_column_width(&mut self, first: u16, last: u16, width: f64) -> &mut Self {
        if width.is_finite() {
            let width = width.clamp(0.0, 255.0);
            self.edit_cols(first, last, |c| c.width = Some(width));
        }
        self
    }

    /// Gives columns `first..=last` a format for their empty cells (and cells written without one).
    /// A cell written with a format of its own keeps it.
    pub fn set_column_format(&mut self, first: u16, last: u16, format: FormatId) -> &mut Self {
        self.edit_cols(first, last, |c| c.style = Some(format.0));
        self
    }

    /// Hides columns `first..=last` (zero-based; the ends may come in either order).
    pub fn hide_columns(&mut self, first: u16, last: u16) -> &mut Self {
        self.edit_cols(first, last, |c| c.hidden = true);
        self
    }

    /// Changes the settings of columns `first..=last` only, splitting any span that sticks out of the
    /// range so the columns beside it keep what they had. Columns past Excel's last are ignored.
    fn edit_cols(&mut self, first: u16, last: u16, apply: impl Fn(&mut ColInfo)) {
        let (first, last) = (first.min(last), first.max(last).min(MAX_COL));
        if first > last {
            return;
        }
        let mut out: Vec<ColInfo> = Vec::with_capacity(self.cols.len() + 2);
        let mut touched: Vec<ColInfo> = Vec::new();
        // The first column of the range no span has covered yet.
        let mut next = u32::from(first);
        let gap = |from: u32, to: u32, touched: &mut Vec<ColInfo>| {
            if from < to {
                touched.push(ColInfo { first: from as u16, last: (to - 1) as u16, ..Default::default() });
            }
        };
        for c in self.cols.drain(..) {
            if c.last < first || c.first > last {
                out.push(c);
                continue;
            }
            if c.first < first {
                out.push(ColInfo { last: first - 1, ..c.clone() });
            }
            if c.last > last {
                out.push(ColInfo { first: last + 1, ..c.clone() });
            }
            let (from, to) = (c.first.max(first), c.last.min(last));
            gap(next, u32::from(from), &mut touched);
            touched.push(ColInfo { first: from, last: to, ..c });
            next = u32::from(to) + 1;
        }
        gap(next, u32::from(last) + 1, &mut touched);
        for mut t in touched {
            apply(&mut t);
            out.push(t);
        }
        out.sort_by_key(|c| c.first);
        // Neighbours with the same settings are one span again.
        let mut merged: Vec<ColInfo> = Vec::with_capacity(out.len());
        for c in out {
            match merged.last_mut() {
                Some(prev) if prev.last + 1 == c.first && prev.width == c.width && prev.style == c.style && prev.hidden == c.hidden => {
                    prev.last = c.last;
                }
                _ => merged.push(c),
            }
        }
        self.cols = merged;
    }

    /// Sets a row's height in points (zero-based row). Excel's tallest row is 409.5 points, and a
    /// bigger height is brought into line; a height that is not a number is ignored. The setting is
    /// kept even for a row with no cells.
    pub fn set_row_height(&mut self, row: u32, points: f64) -> &mut Self {
        if points.is_finite() {
            self.rows.entry(row).or_default().height = Some(points.clamp(0.0, 409.5));
        }
        self
    }

    /// Hides a row (zero-based).
    pub fn hide_row(&mut self, row: u32) -> &mut Self {
        self.rows.entry(row).or_default().hidden = true;
        self
    }

    /// Freezes the rows above `row` and the columns left of `col` (Excel's Freeze Panes with the cursor
    /// at that cell). `freeze_panes(1, 0)` keeps the first row in view; `freeze_panes(0, 0)` removes a
    /// freeze.
    pub fn freeze_panes(&mut self, row: u32, col: u16) -> &mut Self {
        self.freeze = (row > 0 || col > 0).then_some((row, col));
        self
    }

    /// Zoom percentage, 10 to 400 (anything outside is brought into line). The default is 100.
    pub fn set_zoom(&mut self, percent: u16) -> &mut Self {
        self.zoom = Some(percent.clamp(10, 400));
        self
    }

    /// Colours the sheet's tab (the name at the bottom of the window).
    pub fn set_tab_color(&mut self, color: super::Color) -> &mut Self {
        self.tab_color = Some(color);
        self
    }

    /// Hides the sheet's tab; the person can unhide it in Excel. At least one sheet must stay
    /// visible, or saving fails with [`Error::Invalid`]. The crate cannot write a "very hidden" sheet.
    pub fn hide(&mut self) -> &mut Self {
        self.hidden = true;
        self
    }

    /// Hides the sheet's gridlines.
    pub fn hide_gridlines(&mut self) -> &mut Self {
        self.gridlines = false;
        self
    }

    /// Protects the sheet (Review › Protect Sheet) with no password: cells cannot be typed over by
    /// accident, while filtering and sorting still work. Anyone can unprotect it from the same menu, so
    /// this stops slips, not people. Only `.xlsx` files carry it.
    pub fn protect(&mut self) -> &mut Self {
        self.protected = true;
        self
    }

    /// Merges cells; write the value into the top-left one. Merges that overlap each other or a table,
    /// or run back to front or past Excel's last cell, are refused when the workbook is saved.
    pub fn merge(&mut self, area: Area) -> &mut Self {
        self.merges.push(area);
        self
    }

    /// Adds a table. Its header row is written from the column headings; calculated columns fill
    /// every data row you leave empty.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] when Excel would repair the file: an area that is back to front or past the
    /// last cell, no row under the headings, a column count that does not match the area, a table name
    /// Excel does not accept, an empty, over-long or repeated heading, or an overlap with another table.
    /// (A name that is already used on another sheet is found when the workbook is saved.)
    ///
    /// ```
    /// use excel::Area;
    /// use excel::write::{Table, TableColumn, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("S")?;
    /// let sheet = book.sheet(id);
    /// let columns = || vec![TableColumn::new("Name"), TableColumn::new("Qty")];
    /// assert!(sheet.add_table(Table::new("Stock", Area::new(0, 0, 3, 1), columns())).is_ok());
    /// assert!(sheet.add_table(Table::new("A1", Area::new(5, 0, 8, 1), columns())).is_err()); // reads as a cell
    /// assert!(sheet.add_table(Table::new("Tiny", Area::new(5, 0, 5, 1), columns())).is_err()); // no data row
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn add_table(&mut self, table: Table) -> Result<&mut Self> {
        let a = &table.area;
        if a.first_row > a.last_row || a.first_col > a.last_col || a.last_row > MAX_ROW || a.last_col > MAX_COL {
            return Err(Error::Invalid(format!("table {} has an area that is back to front or past Excel's last cell", table.name)));
        }
        // Excel repairs a table with no row under its headings.
        if a.first_row == a.last_row {
            return Err(Error::Invalid(format!("table {} needs at least one row under its headings", table.name)));
        }
        if table.columns.len() != table.area.width() as usize {
            return Err(Error::Invalid(format!(
                "table {} covers {} columns but names {}",
                table.name,
                table.area.width(),
                table.columns.len()
            )));
        }
        if !valid_table_name(&table.name) {
            return Err(Error::Invalid(format!("{:?} is not a valid table name", table.name)));
        }
        let mut seen = std::collections::HashSet::new();
        for c in &table.columns {
            // Excel needs every heading to be text with something in it, at most 255 characters.
            if c.header.is_empty() || c.header.chars().count() > 255 {
                return Err(Error::Invalid(format!("table {} has a heading that is empty or over 255 characters", table.name)));
            }
            if !seen.insert(c.header.to_lowercase()) {
                return Err(Error::Invalid(format!("table {} has two columns called {:?}", table.name, c.header)));
            }
        }
        if self.tables.iter().any(|t| overlaps(&t.area, &table.area)) {
            return Err(Error::Invalid(format!("table {} overlaps another table", table.name)));
        }
        self.tables.push(table);
        Ok(self)
    }

    /// Adds a conditional format over one or more areas: the cells get `format` when `rule` is true.
    /// Of the format, the font, fill, number format and borders apply. Formulas in the rule are
    /// translated as in [`formula`](Worksheet::formula).
    ///
    /// ```
    /// use excel::Area;
    /// use excel::write::{Color, Format, Rule, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Scores")?;
    /// let red = Format::new().fill(Color::hex("#FFC7CE")).font_color(Color::hex("#9C0006"));
    /// book.sheet(id).conditional_format(&[Area::new(0, 0, 9, 0)], Rule::CellIs("lessThan", "50".into(), None), red);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn conditional_format(&mut self, areas: &[Area], rule: Rule, format: Format) -> &mut Self {
        let rule = match rule {
            Rule::Expression(f) => Rule::Expression(crate::formula::to_file(&f, None).text),
            Rule::CellIs(op, a, b) => {
                Rule::CellIs(op, crate::formula::to_file(&a, None).text, b.map(|b| crate::formula::to_file(&b, None).text))
            }
        };
        self.conditional.push(ConditionalFormat { areas: areas.to_vec(), rule, format, stop: false });
        self
    }

    /// A data bar in each cell of the areas, as long as its value is against the smallest and largest
    /// in them, in `colour`.
    ///
    /// ```
    /// use excel::Area;
    /// use excel::write::{Color, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Paid")?;
    /// book.sheet(id).data_bars(&[Area::new(1, 2, 20, 2)], Color::hex("#7D1A22"));
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn data_bars(&mut self, areas: &[Area], colour: super::Color) -> &mut Self {
        self.scales.push(super::sparkline::ScaleFormat { areas: areas.to_vec(), scale: super::sparkline::Scale::Bars(colour) });
        self
    }

    /// Fills each cell of the areas with a colour for its value: the lowest in the first of `colours`,
    /// the highest in the last, and with three colours the middle value (the 50th percentile) in the
    /// second. Two or three colours; any other number is refused.
    ///
    /// ```
    /// use excel::Area;
    /// use excel::write::{Color, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Months")?;
    /// let (white, green) = (Color::WHITE, Color::hex("#63BE7B"));
    /// book.sheet(id).colour_scale(&[Area::new(1, 1, 20, 12)], &[white, green])?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn colour_scale(&mut self, areas: &[Area], colours: &[super::Color]) -> Result<&mut Self> {
        if !(2..=3).contains(&colours.len()) {
            return Err(Error::Invalid(format!("a colour scale takes two or three colours, not {}", colours.len())));
        }
        self.scales
            .push(super::sparkline::ScaleFormat { areas: areas.to_vec(), scale: super::sparkline::Scale::Colours(colours.to_vec()) });
        Ok(self)
    }

    /// Adds a group of [`Sparklines`](super::Sparklines): small charts, each inside one cell. Every
    /// cell must be on the sheet's grid and hold at most one sparkline.
    pub fn add_sparklines(&mut self, group: super::Sparklines) -> Result<&mut Self> {
        for (row, col, values) in &group.cells {
            check(*row, *col)?;
            if values.is_empty() {
                return Err(Error::Invalid("a sparkline needs the range its values come from".into()));
            }
            let taken = self.sparklines.iter().flat_map(|g| &g.cells).any(|(r, c, _)| r == row && c == col);
            if taken {
                return Err(Error::Invalid(format!("{} already has a sparkline", Area::new(*row, *col, *row, *col).name())));
            }
        }
        self.sparklines.push(group);
        Ok(self)
    }

    /// Adds a data validation rule. The limits on its texts are checked when the workbook is saved.
    pub fn data_validation(&mut self, validation: DataValidation) -> &mut Self {
        self.validations.push(validation);
        self
    }

    /// Puts a picture on the sheet with its top left corner at a cell (zero-based row and column).
    /// Pictures and charts on one sheet share the sheet's drawing. Make the [`Image`] with
    /// [`Image::from_path`] or [`Image::from_bytes`].
    ///
    /// ```
    /// # use excel::write::{Image, Workbook};
    /// # let mut book = Workbook::new();
    /// # let id = book.add_sheet("S")?;
    /// # let bytes = [b"GIF89a".as_slice(), &[10, 0, 10, 0]].concat(); // a made-up GIF header
    /// let logo = Image::from_bytes(bytes)?.scale(0.5, 0.5); // or Image::from_path("logo.png")?
    /// book.sheet(id).insert_image(1, 1, logo);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn insert_image(&mut self, row: u32, col: u16, image: Image) -> &mut Self {
        self.drawings.push(Placed::Image { row, col, image });
        self
    }

    /// Puts a chart on the sheet with its top left corner at a cell. Excel reads the chart's ranges
    /// itself, so it follows the cells.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] if the chart has no series, a range is not a range such as `A2:A10` or
    /// `Data!$B$2:$B$9`, or the cell is past Excel's last.
    ///
    /// ```
    /// use excel::write::{Chart, ChartKind, Series, Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Data")?;
    /// let sheet = book.sheet(id);
    /// for r in 0..4u32 { sheet.write(r, 0, f64::from(r) * 2.0, None)?; }
    /// sheet.insert_chart(0, 2, Chart::new(ChartKind::Line).series(Series::new("A1:A4")))?;
    /// assert!(sheet.insert_chart(0, 2, Chart::new(ChartKind::Line)).is_err()); // no series
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn insert_chart(&mut self, row: u32, col: u16, mut chart: Chart) -> Result<&mut Self> {
        check(row, col)?;
        chart.resolve(&self.name)?;
        self.drawings.push(Placed::Chart { row, col, chart });
        Ok(self)
    }
}

pub(crate) fn overlaps(a: &Area, b: &Area) -> bool {
    a.first_row <= b.last_row && b.first_row <= a.last_row && a.first_col <= b.last_col && b.first_col <= a.last_col
}

pub(crate) fn valid_table_name(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else { return false };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !name.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\') || name.len() > 255 {
        return false;
    }
    // Names that read as cell references (A1, R1C1) are not allowed.
    crate::cell::parse_cell_bytes(name.as_bytes()).is_none() && !reads_as_r1c1(name)
}

/// Whether a name looks like a row-and-column reference in R1C1 style (`R`, `C`, `R2`, `C3`,
/// `R1C1`, `RC5`), which Excel refuses as a name.
pub(crate) fn reads_as_r1c1(name: &str) -> bool {
    let b = name.as_bytes();
    let digits = |from: usize| b[from..].iter().take_while(|c| c.is_ascii_digit()).count();
    match b.first().map(u8::to_ascii_uppercase) {
        Some(b'R') => {
            let r = digits(1);
            let rest = &b[1 + r..];
            rest.is_empty() || (rest[0].eq_ignore_ascii_case(&b'C') && rest.len() == 1 + digits(1 + r + 1))
        }
        Some(b'C') => b.len() == 1 + digits(1),
        _ => false,
    }
}

/// Excel's limit on text in a cell, note or heading is 32,767 UTF-16 code units.
pub(crate) fn too_long(text: &str, max: usize) -> bool {
    // A character is at least one byte per code unit, so a short string cannot be too long.
    text.len() > max && text.encode_utf16().count() > max
}

/// Excel refuses a formula of more than 8,192 characters.
fn check_formula(formula: &str) -> Result<()> {
    if too_long(formula, 8192) {
        return Err(Error::Invalid("a formula over 8,192 characters, which Excel cannot store".into()));
    }
    Ok(())
}

/// Column width in characters to the value stored (Calibri 11: 7 pixels a digit, 5 of padding).
pub(crate) fn stored_width(width: f64) -> f64 {
    let px = if width < 1.0 { (width * 12.0 + 0.5).floor() } else { (width * 7.0 + 0.5).floor() + 5.0 };
    ((px / 7.0) * 256.0).floor() / 256.0
}

/// What [`Worksheet::prepare`] gives: sorted cells, each cell's shared-formula role, the shared
/// groups, and the translated formulas.
pub(crate) type PreparedParts = (Vec<CellRec>, Vec<u8>, HashMap<usize, (u32, Option<Area>)>, Vec<(String, bool)>);

/// Everything the sheet XML needs that the workbook decides: global string numbers, table and
/// conditional-format style numbers, and translated formulas.
pub(crate) struct Prepared {
    /// Sorted, deduplicated cells (the table header and calculated-column cells added).
    pub cells: Vec<CellRec>,
    /// Local text number → shared string number.
    pub sst: Vec<u32>,
    /// Local rich string number → shared string number.
    pub rich_sst: Vec<u32>,
    /// Local formula number → (stored text, dynamic).
    pub formulas: Vec<(String, bool)>,
    /// Rows with a height or other setting but no cells, in order.
    pub empty_rows: Vec<u32>,
    /// For each cell: 0 = plain formula or not a formula, 1 = shared master, 2 = shared child.
    pub roles: Vec<u8>,
    /// Shared group number and, for a master, the area it covers.
    pub shared: HashMap<usize, (u32, Option<Area>)>,
    pub dxf_of_conditional: Vec<u32>,
    pub table_rels: Vec<String>,
    /// Everything the sheet part points at; tables, links and notes add to it and take their ids from it.
    pub rels: super::features::SheetRels,
    /// For each hyperlink, the relationship id of an external one.
    pub link_rids: Vec<Option<String>>,
    /// The relationship id of the notes' VML drawing.
    pub legacy_rid: Option<String>,
    /// The relationship id of the sheet's drawing, when it has pictures or charts.
    pub drawing_rel: Option<String>,
}

impl Worksheet {
    /// Sorts the cells, fills table headers and calculated columns, and groups identical formulas
    /// down a column into shared formulas.
    pub(crate) fn prepare(&mut self, share_formulas: bool) -> PreparedParts {
        // Table headers and calculated columns.
        let tables = self.tables.clone();
        let mut written: std::collections::HashSet<(u32, u16)> = std::collections::HashSet::new();
        if tables.iter().any(|t| t.columns.iter().any(|c| c.formula.is_some())) {
            written = self.cells.iter().map(|c| (c.row, c.col)).collect();
        }
        for t in &tables {
            for (i, c) in t.columns.iter().enumerate() {
                let col = t.area.first_col + i as u16;
                let id = self.texts.id(&c.header);
                self.cells.push(CellRec::new(t.area.first_row, col, 0, Data::Text(id)));
                if let Some(f) = &c.formula {
                    let fid = self.formulas.id(f);
                    for row in t.area.first_row + 1..=t.area.last_row {
                        if !written.contains(&(row, col)) {
                            self.cells.push(CellRec::new(
                                row,
                                col,
                                c.format.map_or(0, |f| f.0),
                                Data::Formula { id: fid, cached: Cached::None, dynamic: false },
                            ));
                        }
                    }
                }
            }
        }
        // Sort; the last write to a cell wins.
        let mut cells = std::mem::take(&mut self.cells);
        if !cells.windows(2).all(|w| (w[0].row, w[0].col) < (w[1].row, w[1].col)) {
            cells.sort_by_key(|c| (c.row, c.col));
            let mut out: Vec<CellRec> = Vec::with_capacity(cells.len());
            for c in cells {
                match out.last_mut() {
                    Some(last) if last.row == c.row && last.col == c.col => *last = c,
                    _ => out.push(c),
                }
            }
            cells = out;
        }
        // Translate each distinct formula once, in the context of the table it sits in.
        let mut translated: HashMap<(u32, Option<usize>), usize> = HashMap::new();
        let mut list: Vec<(String, bool)> = Vec::new();
        for c in cells.iter_mut() {
            if let Data::Formula { id, cached, dynamic } = c.data() {
                let table = tables.iter().position(|t| t.area.contains(c.row, c.col));
                let slot = *translated.entry((id, table)).or_insert_with(|| {
                    let t = crate::formula::to_file(self.formulas.get(id), table.map(|i| tables[i].name.as_str()));
                    list.push((t.text, t.dynamic));
                    list.len() - 1
                });
                c.set_data(Data::Formula { id: slot as u32, cached, dynamic: dynamic | list[slot].1 });
            }
        }
        // Shared formulas: runs down a column of the same formula with no relative reference.
        let mut roles = vec![0u8; cells.len()];
        let mut shared: HashMap<usize, (u32, Option<Area>)> = HashMap::new();
        if share_formulas {
            let shareable: Vec<bool> = list.iter().map(|(t, dynamic)| !dynamic && crate::formula::can_share(t)).collect();
            // column → (formula, first index, last row, member indexes count)
            let mut open: HashMap<u16, (u32, usize, u32, u32)> = HashMap::new();
            let mut runs: Vec<(usize, u32, u16, u32)> = Vec::new(); // (master index, first row, col, last row)
            let mut members: HashMap<usize, Vec<usize>> = HashMap::new();
            for (i, c) in cells.iter().enumerate() {
                let fid = match c.data() {
                    Data::Formula { id, dynamic: false, .. } if shareable[id as usize] => Some(id),
                    _ => None,
                };
                let entry = open.get(&c.col).copied();
                match (fid, entry) {
                    (Some(f), Some((of, master, last_row, _))) if of == f && last_row + 1 == c.row => {
                        open.insert(c.col, (f, master, c.row, 0));
                        members.entry(master).or_default().push(i);
                    }
                    (fid, entry) => {
                        if let Some((_, master, last_row, _)) = entry {
                            runs.push((master, cells[master].row, c.col, last_row));
                            open.remove(&c.col);
                        }
                        if let Some(f) = fid {
                            open.insert(c.col, (f, i, c.row, 0));
                        }
                    }
                }
            }
            for (col, (_, master, last_row, _)) in open {
                runs.push((master, cells[master].row, col, last_row));
            }
            runs.sort_by_key(|r| r.0);
            let mut si = 0u32;
            for (master, first_row, col, last_row) in runs {
                let Some(children) = members.get(&master) else { continue };
                if children.is_empty() {
                    continue;
                }
                roles[master] = 1;
                shared.insert(master, (si, Some(Area::new(first_row, col, last_row, col))));
                for &child in children {
                    roles[child] = 2;
                    shared.insert(child, (si, None));
                }
                si += 1;
            }
        }
        (cells, roles, shared, list)
    }
}

/// Renders cells `range` of the prepared sheet as `<row>` elements.
///
/// `empty` is the sorted rows with a height or other setting but no cells that fall in this part of
/// the sheet; they are written as empty `<row>` elements in their place.
pub(crate) fn render_rows(
    p: &Prepared,
    results: &Interner,
    rows: &HashMap<u32, RowInfo>,
    range: std::ops::Range<usize>,
    mut empty: &[u32],
) -> Vec<u8> {
    let mut out: Vec<u8> = Vec::with_capacity(range.len() * 32);
    let mut i = range.start;
    while i < range.end {
        let row = p.cells[i].row;
        if !empty.is_empty() {
            empty = render_empty_rows(&mut out, rows, empty, row);
        }
        out.extend_from_slice(b"<row r=\"");
        push_u32(&mut out, row + 1);
        out.push(b'"');
        if let Some(info) = rows.get(&row) {
            row_attrs(&mut out, info);
        }
        out.push(b'>');
        // A cell right after the one before it needs no address: readers count it on.
        let mut next_col = 0;
        while i < range.end && p.cells[i].row == row {
            let col = p.cells[i].col;
            render_cell(&mut out, p, results, i, col != next_col);
            next_col = col + 1;
            i += 1;
        }
        out.extend_from_slice(b"</row>");
    }
    render_empty_rows(&mut out, rows, empty, u32::MAX);
    out
}

/// Writes the empty rows before `before` and returns the rest.
fn render_empty_rows<'a>(out: &mut Vec<u8>, rows: &HashMap<u32, RowInfo>, empty: &'a [u32], before: u32) -> &'a [u32] {
    let n = empty.partition_point(|&r| r < before);
    for &row in &empty[..n] {
        out.extend_from_slice(b"<row r=\"");
        push_u32(out, row + 1);
        out.push(b'"');
        if let Some(info) = rows.get(&row) {
            row_attrs(out, info);
        }
        out.extend_from_slice(b"/>");
    }
    &empty[n..]
}

pub(crate) fn row_attrs(out: &mut Vec<u8>, info: &RowInfo) {
    if let Some(s) = info.style {
        out.extend_from_slice(b" s=\"");
        push_u32(out, s);
        out.extend_from_slice(b"\" customFormat=\"1\"");
    }
    if let Some(h) = info.height {
        out.extend_from_slice(format!(" ht=\"{h}\" customHeight=\"1\"").as_bytes());
    }
    if info.hidden {
        out.extend_from_slice(b" hidden=\"1\"");
    }
}

fn render_cell(out: &mut Vec<u8>, p: &Prepared, results: &Interner, i: usize, address: bool) {
    let c = &p.cells[i];
    if address {
        out.extend_from_slice(b"<c r=\"");
        push_cell_name(out, c.row, c.col);
        out.push(b'"');
    } else {
        out.extend_from_slice(b"<c");
    }
    if c.style != 0 {
        out.extend_from_slice(b" s=\"");
        push_u32(out, c.style);
        out.push(b'"');
    }
    match c.data() {
        Data::Number(n) => {
            out.extend_from_slice(b"><v>");
            push_number(out, n);
            out.extend_from_slice(b"</v></c>");
        }
        Data::Text(id) => {
            out.extend_from_slice(b" t=\"s\"><v>");
            push_u32(out, p.sst[id as usize]);
            out.extend_from_slice(b"</v></c>");
        }
        Data::Rich(id) => {
            out.extend_from_slice(b" t=\"s\"><v>");
            push_u32(out, p.rich_sst[id as usize]);
            out.extend_from_slice(b"</v></c>");
        }
        Data::Bool(b) => {
            out.extend_from_slice(if b { b" t=\"b\"><v>1</v></c>" } else { b" t=\"b\"><v>0</v></c>" });
        }
        Data::Error(e) => {
            out.extend_from_slice(b" t=\"e\"><v>");
            out.extend_from_slice(e.as_str().as_bytes());
            out.extend_from_slice(b"</v></c>");
        }
        Data::Blank => out.extend_from_slice(b"/>"),
        Data::Formula { id, cached, dynamic } => {
            if dynamic {
                out.extend_from_slice(b" cm=\"1\"");
            }
            match cached {
                Cached::Text(_) => out.extend_from_slice(b" t=\"str\""),
                Cached::Bool(_) => out.extend_from_slice(b" t=\"b\""),
                Cached::Error(_) => out.extend_from_slice(b" t=\"e\""),
                _ => {}
            }
            out.push(b'>');
            let text = &p.formulas[id as usize].0;
            match (p.roles[i], dynamic) {
                (2, _) => {
                    out.extend_from_slice(b"<f t=\"shared\" si=\"");
                    push_u32(out, p.shared[&i].0);
                    out.extend_from_slice(b"\"/>");
                }
                (1, _) => {
                    let (si, area) = p.shared[&i];
                    out.extend_from_slice(b"<f t=\"shared\" ref=\"");
                    out.extend_from_slice(area.expect("a master covers an area").name().as_bytes());
                    out.extend_from_slice(b"\" si=\"");
                    push_u32(out, si);
                    out.extend_from_slice(b"\">");
                    escape_plain_into(out, text);
                    out.extend_from_slice(b"</f>");
                }
                (_, true) => {
                    out.extend_from_slice(b"<f t=\"array\" ref=\"");
                    push_cell_name(out, c.row, c.col);
                    out.extend_from_slice(b"\">");
                    escape_plain_into(out, text);
                    out.extend_from_slice(b"</f>");
                }
                _ => {
                    out.extend_from_slice(b"<f>");
                    escape_plain_into(out, text);
                    out.extend_from_slice(b"</f>");
                }
            }
            match cached {
                Cached::None => {}
                Cached::Number(n) => {
                    out.extend_from_slice(b"<v>");
                    push_number(out, n);
                    out.extend_from_slice(b"</v>");
                }
                Cached::Text(t) => {
                    out.extend_from_slice(b"<v>");
                    escape_into(out, results.get(t));
                    out.extend_from_slice(b"</v>");
                }
                Cached::Bool(b) => out.extend_from_slice(if b { b"<v>1</v>" } else { b"<v>0</v>" }),
                Cached::Error(e) => {
                    out.extend_from_slice(b"<v>");
                    out.extend_from_slice(e.as_str().as_bytes());
                    out.extend_from_slice(b"</v>");
                }
            }
            out.extend_from_slice(b"</c>");
        }
    }
}

/// The XML before `<sheetData>`.
pub(crate) fn render_head(ws: &Worksheet, p: &Prepared, selected: bool) -> Vec<u8> {
    let mut out = Vec::with_capacity(2048);
    out.extend_from_slice(b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
    if ws.tab_color.is_some() || ws.page.fits() {
        out.extend_from_slice(b"<sheetPr>");
        if let Some(c) = ws.tab_color {
            out.extend_from_slice(format!("<tabColor rgb=\"FF{:06X}\"/>", c.0).as_bytes());
        }
        if ws.page.fits() {
            out.extend_from_slice(b"<pageSetUpPr fitToPage=\"1\"/>");
        }
        out.extend_from_slice(b"</sheetPr>");
    }
    let dim = match (p.cells.first(), p.cells.last()) {
        (Some(_), Some(last)) => {
            let min_col = p.cells.iter().map(|c| c.col).min().unwrap_or(0);
            let max_col = p.cells.iter().map(|c| c.col).max().unwrap_or(0);
            Area::new(p.cells[0].row, min_col, last.row, max_col).name()
        }
        _ => "A1".to_string(),
    };
    out.extend_from_slice(format!("<dimension ref=\"{dim}\"/>").as_bytes());
    out.extend_from_slice(b"<sheetViews><sheetView");
    if !ws.gridlines {
        out.extend_from_slice(b" showGridLines=\"0\"");
    }
    if selected {
        out.extend_from_slice(b" tabSelected=\"1\"");
    }
    if let Some(z) = ws.zoom {
        out.extend_from_slice(format!(" zoomScale=\"{z}\" zoomScaleNormal=\"{z}\"").as_bytes());
    }
    out.extend_from_slice(b" workbookViewId=\"0\"");
    match ws.freeze {
        None => out.extend_from_slice(b"/>"),
        Some((rows, cols)) => {
            out.push(b'>');
            let top_left = crate::cell::cell_name(rows, cols);
            match (rows > 0, cols > 0) {
                (true, true) => out.extend_from_slice(
                    format!(
                        "<pane xSplit=\"{cols}\" ySplit=\"{rows}\" topLeftCell=\"{top_left}\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"{a}\" sqref=\"{a}\"/><selection pane=\"bottomLeft\" activeCell=\"{b}\" sqref=\"{b}\"/><selection pane=\"bottomRight\"/>",
                        a = crate::cell::cell_name(0, cols),
                        b = crate::cell::cell_name(rows, 0)
                    )
                    .as_bytes(),
                ),
                (true, false) => out.extend_from_slice(
                    format!("<pane ySplit=\"{rows}\" topLeftCell=\"{top_left}\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>").as_bytes(),
                ),
                _ => out.extend_from_slice(format!("<pane xSplit=\"{cols}\" topLeftCell=\"{top_left}\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\"/>").as_bytes()),
            }
            out.extend_from_slice(b"</sheetView>");
        }
    }
    out.extend_from_slice(b"</sheetViews><sheetFormatPr defaultRowHeight=\"15\"/>");
    if !ws.cols.is_empty() {
        out.extend_from_slice(b"<cols>");
        for c in &ws.cols {
            let width = if c.hidden { 0.0 } else { stored_width(c.width.unwrap_or(8.43)) };
            out.extend_from_slice(format!("<col min=\"{}\" max=\"{}\" width=\"{width}\"", c.first + 1, c.last + 1).as_bytes());
            if let Some(s) = c.style {
                out.extend_from_slice(format!(" style=\"{s}\"").as_bytes());
            }
            if c.hidden {
                out.extend_from_slice(b" hidden=\"1\"");
            }
            if c.width.is_some() || c.hidden {
                out.extend_from_slice(b" customWidth=\"1\"");
            }
            out.extend_from_slice(b"/>");
        }
        out.extend_from_slice(b"</cols>");
    }
    out.extend_from_slice(b"<sheetData>");
    out
}

fn sqref(areas: &[Area]) -> String {
    areas.iter().map(Area::name).collect::<Vec<_>>().join(" ")
}

/// The XML after `</sheetData>`.
pub(crate) fn render_tail(ws: &Worksheet, p: &Prepared) -> Vec<u8> {
    let mut out = Vec::with_capacity(1024);
    out.extend_from_slice(b"</sheetData>");
    if ws.protected {
        // Locked against typing, but filters and sorting still work, and nothing asks for a password.
        out.extend_from_slice(b"<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\" autoFilter=\"0\" sort=\"0\"/>");
    }
    if let Some(area) = &ws.filter {
        out.extend_from_slice(format!("<autoFilter ref=\"{}\"/>", area.name()).as_bytes());
    }
    if !ws.merges.is_empty() {
        out.extend_from_slice(format!("<mergeCells count=\"{}\">", ws.merges.len()).as_bytes());
        for m in &ws.merges {
            out.extend_from_slice(format!("<mergeCell ref=\"{}\"/>", m.name()).as_bytes());
        }
        out.extend_from_slice(b"</mergeCells>");
    }
    for (priority, (cf, dxf)) in ws.conditional.iter().zip(&p.dxf_of_conditional).enumerate() {
        out.extend_from_slice(format!("<conditionalFormatting sqref=\"{}\">", sqref(&cf.areas)).as_bytes());
        let stop = if cf.stop { " stopIfTrue=\"1\"" } else { "" };
        match &cf.rule {
            Rule::Expression(f) => {
                out.extend_from_slice(
                    format!("<cfRule type=\"expression\" dxfId=\"{dxf}\" priority=\"{}\"{stop}><formula>", priority + 1).as_bytes(),
                );
                escape_plain_into(&mut out, f);
                out.extend_from_slice(b"</formula></cfRule>");
            }
            Rule::CellIs(op, a, b) => {
                out.extend_from_slice(
                    format!("<cfRule type=\"cellIs\" dxfId=\"{dxf}\" priority=\"{}\" operator=\"{op}\"{stop}><formula>", priority + 1)
                        .as_bytes(),
                );
                escape_plain_into(&mut out, a);
                out.extend_from_slice(b"</formula>");
                if let Some(b) = b {
                    out.extend_from_slice(b"<formula>");
                    escape_plain_into(&mut out, b);
                    out.extend_from_slice(b"</formula>");
                }
                out.extend_from_slice(b"</cfRule>");
            }
        }
        out.extend_from_slice(b"</conditionalFormatting>");
    }
    for (index, scale) in ws.scales.iter().enumerate() {
        scale.render(&mut out, ws.conditional.len() + index + 1);
    }
    if !ws.validations.is_empty() {
        out.extend_from_slice(format!("<dataValidations count=\"{}\">", ws.validations.len()).as_bytes());
        for v in &ws.validations {
            v.render(&mut out, "");
        }
        out.extend_from_slice(b"</dataValidations>");
    }
    super::features::render_hyperlinks(&mut out, &ws.links, &p.link_rids);
    ws.page.render(&mut out);
    if let Some(id) = &p.drawing_rel {
        out.extend_from_slice(format!("<drawing r:id=\"{id}\"/>").as_bytes());
    }
    if let Some(id) = &p.legacy_rid {
        out.extend_from_slice(format!("<legacyDrawing r:id=\"{id}\"/>").as_bytes());
    }
    if !p.table_rels.is_empty() {
        out.extend_from_slice(format!("<tableParts count=\"{}\">", p.table_rels.len()).as_bytes());
        for id in &p.table_rels {
            out.extend_from_slice(format!("<tablePart r:id=\"{id}\"/>").as_bytes());
        }
        out.extend_from_slice(b"</tableParts>");
    }
    super::sparkline::render_ext(&mut out, &ws.sparklines);
    out.extend_from_slice(b"</worksheet>");
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn widths_match_excel() {
        assert_eq!(stored_width(12.0), 12.7109375);
        assert_eq!(stored_width(9.0), 9.7109375);
        assert_eq!(stored_width(30.0), 30.7109375);
    }
}
