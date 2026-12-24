//! Reading workbooks: [`Workbook`] opens a file, and gives its sheets as a stream of rows
//! ([`Workbook::rows`]) or a grid ([`Workbook::range`]). See the
//! [guide chapter on reading](crate::guide::reading).

mod range;
mod rows;
mod strings;
mod styles;
mod validation;

use std::path::Path;

pub use range::Range;
pub use rows::{Cell, Row, Rows};
pub(crate) use rows::{RawCell, Slot};
pub(crate) use strings::SharedStrings;
pub(crate) use styles::{Styles, code_is_date};
pub use validation::Validation;

use crate::cell::Area;
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::package::{DefinedName, SheetInfo, read_rels, read_workbook};
use crate::xml::{Event, Reader, local};
use crate::zip::Archive;

/// What a cell holds.
///
/// `Value` is `Copy`. Text is borrowed from the workbook, so a `Value` cannot outlive the
/// [`Range`] or [`Row`] it came from. For a formula cell, the value is the *last calculated result*
/// stored in the file: the crate does not calculate formulas.
///
/// ```
/// use excel::{CellError, Value};
///
/// fn describe(v: Value<'_>) -> String {
///     match v {
///         Value::Empty => "empty".into(),
///         Value::Number(n) => format!("number {n}"),
///         Value::Date(n) => format!("date, serial {n}"),
///         Value::Text(t) => format!("text {t:?}"),
///         Value::Bool(b) => format!("boolean {b}"),
///         Value::Error(e) => format!("error {e}"),
///     }
/// }
/// assert_eq!(describe(Value::Text("hi")), "text \"hi\"");
/// assert_eq!(describe(Value::Error(CellError::Div0)), "error #DIV/0!");
/// ```
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Value<'a> {
    /// Nothing: the cell is not in the file, or has only a format.
    Empty,
    /// A number.
    Number(f64),
    /// A number that the cell's format shows as a date or time: the serial number. Turn it into a
    /// calendar date with [`date::from_serial`](crate::date::from_serial), passing
    /// [`Workbook::is_1904`].
    Date(f64),
    /// Text, borrowed from the workbook.
    Text(&'a str),
    /// TRUE or FALSE.
    Bool(bool),
    /// An error such as `#N/A`; see [`CellError`].
    Error(CellError),
}

impl<'a> Value<'a> {
    /// The text, if this is text. Numbers, dates and the rest give `None`: use
    /// [`to_text`](Value::to_text) to turn any value into text.
    pub fn as_str(&self) -> Option<&'a str> {
        match self {
            Value::Text(s) => Some(s),
            _ => None,
        }
    }

    /// The number, if this is a number or a date (a date's serial number). Text that looks like a
    /// number gives `None`.
    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Value::Number(n) | Value::Date(n) => Some(*n),
            _ => None,
        }
    }

    /// True for an empty cell, or one holding empty text. A cell holding only spaces is not empty.
    #[inline]
    pub fn is_empty(&self) -> bool {
        matches!(self, Value::Empty) || matches!(self, Value::Text(s) if s.is_empty())
    }

    /// The value as plain text: numbers in their shortest form, dates as `YYYY-MM-DD` (with the time
    /// when there is one), booleans as `TRUE`/`FALSE`, errors as Excel writes them, and an empty cell as
    /// `""`.
    ///
    /// This is not what Excel *shows*: the cell's number format is not applied. Dates are read on the
    /// 1900 date system, because a `Value` does not know its workbook; for a 1904 workbook convert the
    /// serial with [`date::from_serial`](crate::date::from_serial).
    ///
    /// ```
    /// use excel::Value;
    /// assert_eq!(Value::Number(12.5).to_text(), "12.5");
    /// assert_eq!(Value::Number(1e20).to_text(), "1E20");
    /// assert_eq!(Value::Date(46327.0).to_text(), "2026-11-01");
    /// assert_eq!(Value::Date(46327.5).to_text(), "2026-11-01 12:00:00");
    /// assert_eq!(Value::Bool(true).to_text(), "TRUE");
    /// ```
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
            Value::Error(e) => e.as_str().to_string(),
        }
    }
}

/// chrono conversions (the `chrono` feature). These read serials on the 1900 date system, as
/// [`Value::to_text`] does; for a workbook on the 1904 system ([`Workbook::is_1904`]) use
/// [`crate::date::to_chrono`] with `true`. See the [chrono chapter](crate::guide::chrono_dates).
///
/// ```
/// # #[cfg(feature = "chrono")] {
/// use excel::Value;
/// let when = Value::Date(46327.5).as_datetime().unwrap();
/// assert_eq!(when.to_string(), "2026-11-01 12:00:00");
/// assert_eq!(Value::Text("no").as_datetime(), None);
/// # }
/// ```
#[cfg(feature = "chrono")]
impl Value<'_> {
    /// A date or number as a date and time, to the millisecond. `None` for text, booleans, errors and
    /// empty cells, and for negative or non-finite numbers.
    pub fn as_datetime(&self) -> Option<chrono::NaiveDateTime> {
        match self {
            Value::Date(n) | Value::Number(n) => crate::date::to_chrono(*n, false),
            _ => None,
        }
    }

    /// A date or number as a date, ignoring any time of day.
    pub fn as_date(&self) -> Option<chrono::NaiveDate> {
        self.as_datetime().map(|d| d.date())
    }

    /// A date or number as a time of day, ignoring the date.
    pub fn as_time(&self) -> Option<chrono::NaiveTime> {
        self.as_datetime().map(|d| d.time())
    }

    /// A date or number as a length of time, as Excel shows it with `[h]:mm:ss`.
    pub fn as_duration(&self) -> Option<chrono::TimeDelta> {
        match self {
            Value::Date(n) | Value::Number(n) => crate::date::to_chrono_duration(*n),
            _ => None,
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

/// Appends [`format_number`]'s text for `n` without allocating.
pub(crate) fn push_number(out: &mut Vec<u8>, n: f64) {
    use std::io::Write;
    let a = n.abs();
    // Whole numbers below 2^53 are exact, so their shortest form is just their digits.
    if a < 9_007_199_254_740_992.0 && n.fract() == 0.0 {
        if n < 0.0 {
            out.push(b'-');
        }
        crate::cell::push_u64(out, a as u64);
    } else if (1e-6..1e16).contains(&a) {
        let _ = write!(out, "{n}");
    } else {
        let _ = write!(out, "{n:E}");
    }
}

/// A table (Insert › Table) as the file defines it, from [`Workbook::tables`], [`Workbook::table`] or
/// [`Editor::tables`](crate::Editor::tables).
///
/// Do not confuse it with [`write::Table`](crate::write::Table), which describes a table to *write*.
///
/// ```
/// # use excel::{Area, write::{Table as T, TableColumn as C, Workbook as W}};
/// # let mut w = W::new();
/// # let id = w.add_sheet("Data")?;
/// # w.sheet(id).add_table(T::new("Sales", Area::new(0, 0, 2, 1), vec![C::new("Item"), C::new("Price")]))?;
/// # let book = excel::Workbook::from_bytes(w.to_bytes()?)?;
/// let table = book.table("sales")?; // not case sensitive
/// assert_eq!((table.name.as_str(), table.sheet.as_str()), ("Sales", "Data"));
/// assert_eq!(table.area.name(), "A1:B3");
/// assert_eq!(table.data_area().map(|a| a.name()).as_deref(), Some("A2:B3"));
/// assert_eq!(table.column("price"), Some(1));
/// # Ok::<(), excel::Error>(())
/// ```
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

/// A column of a [`Table`] you read. Do not confuse it with
/// [`write::TableColumn`](crate::write::TableColumn).
#[derive(Debug, Clone, PartialEq)]
pub struct TableColumn {
    /// The heading.
    pub name: String,
    /// The calculated column formula every row takes, as stored (no `=`, and table references in
    /// their long form), if the column has one.
    pub formula: Option<String>,
}

impl Table {
    /// The rows between the header and any totals row, or `None` when there are none.
    pub fn data_area(&self) -> Option<Area> {
        let first = self.area.first_row + self.header_rows;
        let last = self.area.last_row.checked_sub(self.totals_rows)?;
        (first <= last).then(|| Area::new(first, self.area.first_col, last, self.area.last_col))
    }

    /// The zero-based **sheet** column of a heading (not its position in the table), matched ignoring
    /// case. `None` if the table has no such column.
    pub fn column(&self, heading: &str) -> Option<u16> {
        self.columns.iter().position(|c| c.name.eq_ignore_ascii_case(heading)).map(|i| self.area.first_col + i as u16)
    }
}

/// A workbook opened for reading.
///
/// Open one with [`open`](Workbook::open), [`from_bytes`](Workbook::from_bytes) or
/// [`from_reader`](Workbook::from_reader), then read a sheet with [`rows`](Workbook::rows) (a stream),
/// [`range`](Workbook::range) (the whole sheet as a grid) or [`range_in`](Workbook::range_in) (part of
/// it). The whole file is held in memory while the `Workbook` lives. Reading never changes the file.
///
/// It reads `.xlsx` and `.xlsm`, and also Excel binary `.xlsb`, Excel 97–2003 `.xls`, "XML Spreadsheet
/// 2003" and OpenDocument `.ods` files and CSV or tab-separated text, through the same methods; see
/// [Old and odd files](crate::guide::old_and_odd_files) and [CSV and TSV](crate::guide::csv).
///
/// This is the reader. The type for writing is [`write::Workbook`](crate::write::Workbook), and the
/// one for changing a file in place is [`Editor`](crate::Editor).
///
/// ```
/// use excel::{Value, Workbook};
/// # let bytes = {
/// #     let mut w = excel::write::Workbook::new();
/// #     let id = w.add_sheet("Data")?;
/// #     w.sheet(id).write(0, 0, "Item", None)?.write(0, 1, "Price", None)?;
/// #     w.sheet(id).write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
/// #     w.to_bytes()?
/// # };
/// let book = Workbook::from_bytes(bytes)?; // or Workbook::open("book.xlsx")?
/// assert_eq!(book.sheet_names(), ["Data"]);
///
/// let range = book.range("Data")?;
/// assert_eq!(range.get(1, 0), Value::Text("Pen"));
/// assert_eq!(range.get(1, 1), Value::Number(12.5));
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Workbook {
    pub(crate) archive: Archive,
    sheets: Vec<SheetInfo>,
    names: Vec<DefinedName>,
    date1904: bool,
    strings: SharedStrings,
    pub(crate) styles: Styles,
    /// An `.xls` workbook's rows, read whole when it was opened; `None` for `.xlsx`.
    pub(crate) xls: Option<crate::xls::XlsSheets>,
    /// The sheet and name lists an `.xlsb` formula points into; `None` for other formats.
    pub(crate) xlsb: Option<crate::xlsb::Ctx>,
    format: crate::FileFormat,
}

impl Workbook {
    /// Opens a workbook file: an `.xlsx`, `.xlsm`, `.xlsb`, Excel 97–2003 `.xls`, XML Spreadsheet 2003 or
    /// CSV file.
    /// The kind is worked out from the contents, not the file name. The whole file is read into memory.
    ///
    /// # Errors
    ///
    /// [`Error::Io`] if the file cannot be read; otherwise the errors of
    /// [`from_bytes`](Workbook::from_bytes).
    ///
    /// ```no_run
    /// let book = excel::Workbook::open("report.xlsx")?;
    /// println!("{:?}", book.sheet_names());
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_bytes(std::fs::read(path)?)
    }

    /// Reads a workbook from anything that reads: an upload, a network stream, a file you already
    /// opened. The whole file is read into memory first, which is what makes reading it fast.
    ///
    /// # Errors
    ///
    /// [`Error::Io`] if the reader fails; otherwise the errors of [`from_bytes`](Workbook::from_bytes).
    ///
    /// ```
    /// # let bytes = excel::write::Workbook::new().to_bytes()?;
    /// let book = excel::Workbook::from_reader(std::io::Cursor::new(bytes))?;
    /// assert_eq!(book.sheet_names(), ["Sheet1"]);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn from_reader(mut reader: impl std::io::Read) -> Result<Self> {
        let mut bytes = Vec::new();
        reader.read_to_end(&mut bytes)?;
        Self::from_bytes(bytes)
    }

    /// Reads a workbook already in memory.
    ///
    /// It looks at the bytes to decide what the file is: a zip package (`.xlsx`, `.xlsm`), an OLE
    /// compound file (`.xls`), XML Spreadsheet 2003, or text. A zip package is an `.xlsx`, `.xlsm` or an
    /// Excel binary workbook (`.xlsb`). Text with the same number of fields on every line (two or more
    /// lines, split by a comma, semicolon, tab or `|`) is read as CSV; see [`from_csv`](Workbook::from_csv)
    /// for control over it. Only the package index, shared strings and styles are read here; a sheet is
    /// read when you ask for it (an `.xls` or CSV is read whole).
    ///
    /// # Errors
    ///
    /// - [`Error::Encrypted`] for a password-protected workbook.
    /// - [`Error::Unsupported`] for plain text that is not clearly delimited (HTML, prose, a single column;
    ///   use [`from_csv`](Workbook::from_csv) for those) and for Excel 5.0/95 files.
    /// - [`Error::Zip`], [`Error::MissingPart`] or [`Error::Xml`] for a file that is not a workbook or is
    ///   damaged.
    ///
    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        Self::from_bytes_inner(bytes, None)
    }

    /// Opens a password-protected `.xlsx`, `.xlsm`, `.xlsb` or `.xls` file. A workbook with no password opens
    /// as it would with [`Workbook::open`]. The password is wrong: [`Error::WrongPassword`].
    ///
    /// Reading only: nothing is written back, and the file stays encrypted on disk.
    #[cfg(feature = "encryption")]
    pub fn open_with_password(path: impl AsRef<Path>, password: &str) -> Result<Self> {
        Self::from_bytes_with_password(std::fs::read(path)?, password)
    }

    /// Reads a password-protected workbook already in memory; see [`Workbook::open_with_password`].
    #[cfg(feature = "encryption")]
    pub fn from_bytes_with_password(bytes: Vec<u8>, password: &str) -> Result<Self> {
        Self::from_bytes_inner(bytes, Some(password))
    }

    fn from_bytes_inner(bytes: Vec<u8>, password: Option<&str>) -> Result<Self> {
        let bytes = if crate::xls::is_compound(&bytes) {
            match crate::xls::open(&bytes, password)? {
                crate::xls::Opened::Book(book) => {
                    return Ok(Workbook {
                        archive: Archive::empty(),
                        sheets: book.sheets,
                        names: book.names,
                        date1904: book.date1904,
                        strings: book.strings,
                        styles: book.styles,
                        xls: Some(book.data),
                        xlsb: None,
                        format: crate::FileFormat::Xls,
                    });
                }
                // A password-protected .xlsx: read the zip inside it as usual.
                crate::xls::Opened::Package(zip) => zip,
            }
        } else {
            bytes
        };
        if !bytes.starts_with(b"PK") {
            if crate::xls::xml2003::is_xml_spreadsheet(&bytes) {
                let book = crate::xls::xml2003::read(&bytes)?;
                return Ok(Workbook {
                    archive: Archive::empty(),
                    sheets: book.sheets,
                    names: Vec::new(),
                    date1904: book.date1904,
                    strings: book.strings,
                    styles: book.styles,
                    xls: Some(book.data),
                    xlsb: None,
                    format: crate::FileFormat::Xml2003,
                });
            }
            if crate::ods::is_flat(&bytes) {
                return Ok(Self::from_ods(crate::ods::read_flat(&bytes)?));
            }
            let text = looks_like_text(&bytes);
            if let Some(book) = crate::csv::open_auto(&bytes, text)? {
                return Ok(Workbook::from_text_book(book));
            }
            if text {
                return Err(Error::Unsupported(
                    "this is plain text saved with an Excel file name, not a workbook (HTML, or text with no clear delimiter; \
                     for a CSV with one column or an odd layout, read it with Workbook::from_csv)"
                        .into(),
                ));
            }
        }
        let archive = Archive::new(bytes)?;
        if let Some(part) = crate::xlsb::workbook_part(&archive) {
            let book = crate::xlsb::open(&archive, &part)?;
            return Ok(Workbook {
                archive,
                sheets: book.sheets,
                names: book.names,
                date1904: book.date1904,
                strings: book.strings,
                styles: book.styles,
                xls: None,
                xlsb: Some(book.ctx),
                format: crate::FileFormat::Xlsb,
            });
        }
        if archive.contains("mimetype") && crate::ods::is_package(&archive)? {
            return Ok(Self::from_ods(crate::ods::read_package(&archive)?));
        }
        let wb = read_workbook(&archive)?;
        let strings = match wb.rels.iter().find(|r| r.is("sharedStrings")) {
            Some(rel) if archive.contains(&rel.target) => SharedStrings::parse(&archive.read_xml(&rel.target)?)?,
            _ => SharedStrings::default(),
        };
        let styles = match wb.rels.iter().find(|r| r.is("styles")) {
            Some(rel) if archive.contains(&rel.target) => Styles::parse(&archive.read_xml(&rel.target)?)?,
            _ => Styles::default(),
        };
        Ok(Workbook {
            archive,
            sheets: wb.sheets,
            names: wb.names,
            date1904: wb.date1904,
            strings,
            styles,
            xls: None,
            xlsb: None,
            format: crate::FileFormat::Xlsx,
        })
    }

    /// A workbook read whole from an `.ods`, held the way an `.xls` is.
    fn from_ods(book: crate::ods::OdsBook) -> Self {
        Workbook {
            archive: Archive::empty(),
            sheets: book.book.sheets,
            names: book.names,
            date1904: book.book.date1904,
            strings: book.book.strings,
            styles: book.book.styles,
            xls: Some(book.book.data),
            xlsb: None,
            format: crate::FileFormat::Ods,
        }
    }

    /// A workbook of one sheet of CSV cells, held whole like an `.xls`.
    fn from_text_book(book: crate::xls::XlsBook) -> Self {
        Workbook {
            archive: Archive::empty(),
            sheets: book.sheets,
            names: Vec::new(),
            date1904: book.date1904,
            strings: book.strings,
            styles: book.styles,
            xls: Some(book.data),
            xlsb: None,
            format: crate::FileFormat::Csv,
        }
    }

    /// Reads CSV or tab-separated text into a workbook of one sheet, called `Sheet1`. Use it for text
    /// that [`from_bytes`](Workbook::from_bytes) does not take for a spreadsheet by itself (it only
    /// does so for text with a clear delimiter), or when you need to set the delimiter, the encoding or
    /// the decimal comma.
    ///
    /// Read the sheet as usual with [`rows`](Workbook::rows), [`range`](Workbook::range) and
    /// [`range_in`](Workbook::range_in), or [`Range::deserialize`] with the `serde` feature. The first
    /// row is just row 1: nothing is taken to be a heading. Fields that look like numbers, booleans
    /// and ISO dates become those types unless you turn [`CsvOptions::infer_types`](crate::CsvOptions::infer_types) off. Empty fields
    /// are empty cells. Rows can have different lengths.
    ///
    /// Takes `&[u8]`, a `Vec<u8>`, or a `&str`. See [the CSV chapter](crate::guide::csv) for the
    /// rules, including the limits: more than 1,048,576 rows or 16,384 columns is an error.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for options that cannot work (see [`CsvOptions`](crate::CsvOptions)), for bytes that are not
    /// valid under an encoding you chose, and for a file past Excel's size.
    ///
    /// ```
    /// use excel::{CsvOptions, Value, Workbook};
    ///
    /// let book = Workbook::from_csv("Item;Price;Due\nPen;12,50;2026-11-01\n", &CsvOptions::new().decimal_comma(true))?;
    /// let range = book.range("Sheet1")?;
    /// assert_eq!(range.get(1, 0), Value::Text("Pen"));
    /// assert_eq!(range.get(1, 1), Value::Number(12.5));
    /// assert_eq!(range.get(1, 2), Value::Date(46327.0));
    /// assert_eq!(book.format(), excel::FileFormat::Csv);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn from_csv(bytes: impl AsRef<[u8]>, options: &crate::CsvOptions) -> Result<Self> {
        Ok(Self::from_text_book(crate::csv::read_csv(bytes.as_ref(), options, "Sheet1")?))
    }

    /// Opens a CSV or tab-separated file; see [`from_csv`](Workbook::from_csv). The sheet is named
    /// after the file (`sales.csv` gives a sheet called `sales`), made to fit Excel's rules for sheet
    /// names, or `Sheet1` if nothing is left.
    ///
    /// # Errors
    ///
    /// [`Error::Io`] if the file cannot be read; otherwise those of [`from_csv`](Workbook::from_csv).
    ///
    /// ```no_run
    /// let book = excel::Workbook::open_csv("sales.csv", &excel::CsvOptions::new())?;
    /// let range = book.range("sales")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn open_csv(path: impl AsRef<Path>, options: &crate::CsvOptions) -> Result<Self> {
        let path = path.as_ref();
        let name = path.file_stem().and_then(|s| s.to_str()).map_or_else(|| "Sheet1".to_string(), crate::csv::sheet_name_from_stem);
        Ok(Self::from_text_book(crate::csv::read_csv(&std::fs::read(path)?, options, &name)?))
    }

    /// The sheets in tab order, with each one's name, visibility and kind. Hidden sheets are included.
    pub fn sheets(&self) -> &[SheetInfo] {
        &self.sheets
    }

    /// The sheet names in tab order, hidden sheets included.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.sheets.iter().map(|s| s.name.as_str()).collect()
    }

    /// Names defined in the workbook (Formulas › Name Manager), local ones included. Excel's own names
    /// come with the `_xlnm.` prefix an `.xlsx` gives them (`_xlnm.Print_Area`). `.xls` (Excel 5.0 to
    /// 2003), `.xlsb` and `.ods` files list their names too; a name whose definition cannot be turned
    /// into text has an empty `formula`. Always empty for XML Spreadsheet 2003 and CSV files.
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.names
    }

    /// True when the workbook counts dates from 1904 (old Mac workbooks) rather than 1900. Pass it to
    /// [`date::from_serial`](crate::date::from_serial).
    pub fn is_1904(&self) -> bool {
        self.date1904
    }

    /// The number format code of a cell style, such as `0.00%` or `dd mmm yyyy`; `General` for style 0
    /// and for a style number the workbook does not have. The style number comes from
    /// [`Cell::style`] or [`Range::style`], and means nothing in another workbook.
    ///
    /// ```
    /// # use excel::write::{Format, Workbook as W};
    /// # let mut w = W::new();
    /// # let pct = w.add_format(Format::new().num_format("0.0%"));
    /// # let id = w.add_sheet("S")?;
    /// # w.sheet(id).write(0, 0, 0.5, Some(pct))?;
    /// # let book = excel::Workbook::from_bytes(w.to_bytes()?)?;
    /// let range = book.range("S")?;
    /// assert_eq!(book.number_format(range.style(0, 0)), "0.0%");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn number_format(&self, style: u32) -> &str {
        self.styles.formats.get(style as usize).map_or("General", |f| &**f)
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
    /// Call [`Rows::next_row`] until it gives `None`. Rows with no cells are skipped, so use
    /// [`Row::index`] for the row number. For formulas, add [`Rows::with_formulas`]. The sheet name is
    /// matched exactly first, then ignoring case.
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchSheet`] if there is no such sheet, and [`Error::Unsupported`] if it is not a
    /// worksheet (a chart sheet, say). Problems in the sheet's XML show up from `next_row`.
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     w.sheet(id).write(0, 0, 1.0, None)?.write(3, 0, 2.0, None)?;
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let mut total = 0.0;
    /// let mut rows = book.rows("Data")?;
    /// while let Some(row) = rows.next_row()? {
    ///     total += row.get(0).as_f64().unwrap_or(0.0);
    /// }
    /// assert_eq!(total, 3.0);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn rows(&self, sheet: &str) -> Result<Rows<'_>> {
        let info = self.sheet_info(sheet)?;
        if !info.is_worksheet() {
            return Err(Error::Unsupported(format!("{sheet:?} is not a worksheet")));
        }
        self.rows_of_part(&info.part)
    }

    /// True for an Excel `.xls` workbook (5.0 to 2003), and also for XML Spreadsheet 2003, `.ods` and
    /// CSV files, because all are read whole when opened and share a reader. Such a workbook has no
    /// tables and cannot be edited. An `.xls` or `.ods` has formula text and defined names; XML
    /// Spreadsheet 2003 and CSV files have neither.
    pub fn is_xls(&self) -> bool {
        self.xls.is_some()
    }

    /// The kind of file this workbook was read from, worked out from its contents.
    pub fn format(&self) -> crate::FileFormat {
        self.format
    }

    pub(crate) fn rows_of_part(&self, part: &str) -> Result<Rows<'_>> {
        if self.xls.is_some() {
            let sheet = part.strip_prefix("xls:").and_then(|i| i.parse().ok()).ok_or_else(|| Error::NoSuchSheet(part.to_string()))?;
            return Ok(Rows::xls(self, part.to_string(), sheet));
        }
        if self.xlsb.is_some() {
            return Ok(Rows::xlsb(self, part.to_string(), self.archive.stream(part)?));
        }
        let size = self.archive.entry(part).map_or(u64::MAX, |e| e.size);
        Ok(Rows::new(self, part.to_string(), self.archive.stream(part)?, size))
    }

    fn worksheet_part(&self, sheet: &str) -> Result<String> {
        let info = self.sheet_info(sheet)?;
        if !info.is_worksheet() {
            return Err(Error::Unsupported(format!("{sheet:?} is not a worksheet")));
        }
        Ok(info.part.clone())
    }

    /// Reads a whole sheet into a [`Range`]: a grid covering every cell that holds something.
    ///
    /// For an `.xlsx` this reads on every core. The grid costs about 13 bytes a cell over the used
    /// area; for a sheet too big for that, use [`rows`](Workbook::rows) or
    /// [`range_in`](Workbook::range_in). Formulas are not read; see
    /// [`range_with_formulas`](Workbook::range_with_formulas).
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchSheet`], [`Error::Unsupported`] for a sheet that is not a worksheet or whose area
    /// is too sparse to hold as a grid (over 67 million cells with fewer than one in 64 filled), or an
    /// [`Error::Xml`] for a damaged sheet.
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     w.sheet(id).write(1, 1, "x", None)?.write(2, 3, 5.0, None)?;
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let range = book.range("Data")?;
    /// assert_eq!(range.area().unwrap().name(), "B2:D3");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn range(&self, sheet: &str) -> Result<Range<'_>> {
        Range::read(self, &self.worksheet_part(sheet)?, None, false)
    }

    /// Reads a whole sheet into a grid, with each cell's formula too. Read them with
    /// [`Range::formula`]. Formulas come back as the file stores them, without the `=`; undo that with
    /// [`formula::to_display`](crate::formula::to_display). Shared formulas are spelled out for every
    /// cell.
    ///
    /// This reads on one thread. `.xls`, `.xlsb` and `.ods` files give their formulas as text in the
    /// same form (`SUM(A1:B2)`, newer functions with `_xlfn.`); a formula that cannot be turned into text
    /// with certainty has `formula` `None` while its value is still read, as do all the cells of an XML
    /// Spreadsheet 2003 or CSV file. An array formula is given on its first cell only. The errors are
    /// those of [`range`](Workbook::range).
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     w.sheet(id).write(0, 0, 2.0, None)?;
    /// #     w.sheet(id).formula(1, 0, "=A1*2", None, 4.0)?;
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let range = book.range_with_formulas("Data")?;
    /// assert_eq!(range.formula(1, 0), Some("A1*2"));
    /// assert_eq!(range.get(1, 0).as_f64(), Some(4.0)); // the stored result
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn range_with_formulas(&self, sheet: &str) -> Result<Range<'_>> {
        Range::read(self, &self.worksheet_part(sheet)?, None, true)
    }

    /// Reads the cells inside `area` of a sheet into a grid covering exactly that area, even where the
    /// sheet is empty. Rows above it are skipped as they're read and reading stops at its last row, so it
    /// holds only the area in memory. Positions stay in sheet coordinates: `range.get(row, col)` takes the same numbers as for
    /// the whole sheet.
    ///
    /// The first row of the area is the first row of the range, so a range you want to
    /// [`deserialize`](Range::deserialize) should include the heading row.
    ///
    /// # Panics
    ///
    /// In a debug build, if `area`'s last row or column is before its first (see [`Area`]).
    ///
    /// # Errors
    ///
    /// Those of [`range`](Workbook::range), and [`Error::Invalid`] when the area is back to front
    /// (its last row or column before its first; [`Area::parse`] puts corners in order for you).
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     for r in 0..10u32 { w.sheet(id).write(r, 0, f64::from(r), None)?; }
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let part = book.range_in("Data", excel::Area::parse("A3:B5")?)?;
    /// assert_eq!((part.height(), part.width()), (3, 2));
    /// assert_eq!(part.get(2, 0), excel::Value::Number(2.0));
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn range_in(&self, sheet: &str, area: Area) -> Result<Range<'_>> {
        if area.first_row > area.last_row || area.first_col > area.last_col {
            return Err(Error::Invalid(format!(
                "the area is back to front: its last corner, {}, comes before its first, {}",
                crate::cell::cell_name(area.last_row, area.last_col),
                crate::cell::cell_name(area.first_row, area.first_col)
            )));
        }
        Range::read(self, &self.worksheet_part(sheet)?, Some(area), false)
    }

    /// The merged areas of a sheet (Home › Merge & Center), in the order the file lists them.
    ///
    /// Only the top-left cell of a merged area holds a value. This reads the sheet's part again,
    /// so call it once per sheet rather than once per cell. It works for `.xls` and XML Spreadsheet
    /// 2003 files too.
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchSheet`], or [`Error::Unsupported`] if the sheet is not a worksheet.
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("S")?;
    /// #     w.sheet(id).write(0, 0, "Title", None)?.merge(excel::Area::new(0, 0, 0, 2));
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// assert_eq!(book.merged_cells("S")?, [excel::Area::new(0, 0, 0, 2)]);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn merged_cells(&self, sheet: &str) -> Result<Vec<Area>> {
        let part = self.worksheet_part(sheet)?;
        if let Some(xls) = &self.xls {
            let i: usize = part.strip_prefix("xls:").and_then(|i| i.parse().ok()).ok_or_else(|| Error::NoSuchSheet(part.clone()))?;
            return Ok(xls.merges.get(i).cloned().unwrap_or_default());
        }
        if self.xlsb.is_some() {
            return crate::xlsb::sheet::merged_cells(self.archive.stream(&part)?);
        }
        merged_cells_of(&part, self.archive.stream(&part)?)
    }

    /// A sheet's data validation rules (Data › Data Validation): dropdown lists and limits on what may
    /// be typed, in the order the file lists them. See [`Validation`].
    ///
    /// Rules are read from `.xlsx` and `.xlsm` files, including the ones Excel keeps in an extension
    /// (some lists whose source is on another sheet). A CSV file has none.
    ///
    /// # Errors
    ///
    /// - [`Error::NoSuchSheet`] if there is no such sheet.
    /// - [`Error::Unsupported`] for `.xlsb`, `.xls`, XML Spreadsheet 2003 and `.ods` files, whose
    ///   rules are not read (rather than an empty list that would look like none).
    /// - [`Error::Xml`] or [`Error::Zip`] for a damaged sheet.
    ///
    /// ```
    /// # use excel::{Area, write::{DataValidation, Workbook as W}};
    /// # let mut w = W::new();
    /// # let id = w.add_sheet("Ledger")?;
    /// # w.define_name("InsurerList", "=Lists!$A$2:$A$9");
    /// # w.sheet(id).data_validation(DataValidation::list_from(Area::parse("C2:C500")?, "=InsurerList").warning());
    /// # let bytes = w.to_bytes()?;
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// for rule in book.data_validations("Ledger")? {
    ///     println!("{} {} {:?}", rule.sqref, rule.kind, rule.formula1); // C2:C500 list Some("InsurerList")
    /// }
    /// # assert_eq!(book.data_validations("Ledger")?[0].formula1.as_deref(), Some("InsurerList"));
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn data_validations(&self, sheet: &str) -> Result<Vec<Validation>> {
        let part = self.worksheet_part(sheet)?;
        match self.format {
            crate::FileFormat::Csv => return Ok(Vec::new()),
            crate::FileFormat::Xlsx => {}
            other => {
                return Err(Error::Unsupported(format!(
                    "data validations are read from .xlsx and .xlsm files, not .{}",
                    other.extension()
                )));
            }
        }
        validation::validations_of(&part, self.archive.stream(&part)?)
    }

    /// Every table in the workbook, sheet by sheet. Always empty for `.xls`, `.xlsb` and XML
    /// Spreadsheet 2003 files.
    ///
    /// # Errors
    ///
    /// [`Error::Xml`] or [`Error::MissingPart`] if a table's definition is damaged.
    pub fn tables(&self) -> Result<Vec<Table>> {
        let mut out = Vec::new();
        if self.xls.is_some() || self.xlsb.is_some() {
            // Tables in an .xls or .xlsb are not read.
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
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchTable`] if there is none.
    pub fn table(&self, name: &str) -> Result<Table> {
        self.tables()?.into_iter().find(|t| t.name.eq_ignore_ascii_case(name)).ok_or_else(|| Error::NoSuchTable(name.to_string()))
    }

    /// A table's cells, header row included, as a grid covering exactly the table, with the table
    /// itself. Handy with [`Range::deserialize`], whose first row is the headings.
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchTable`], and the errors of [`range`](Workbook::range).
    pub fn table_range(&self, name: &str) -> Result<(Table, Range<'_>)> {
        let table = self.table(name)?;
        let range = Range::read(self, &table.sheet_part, Some(table.area), false)?;
        Ok((table, range))
    }

    #[inline]
    pub(crate) fn value_of<'a>(&'a self, slot: Slot, text: &'a str) -> Value<'a> {
        match slot {
            Slot::Empty => Value::Empty,
            Slot::Number(n) => Value::Number(n),
            Slot::Date(n) => Value::Date(n),
            Slot::Bool(b) => Value::Bool(b),
            Slot::Shared(i) => self.strings.get(i).map_or(Value::Empty, Value::Text),
            Slot::Inline(s, l) => Value::Text(&text[s as usize..(s + l) as usize]),
            Slot::Error(e) => Value::Error(e),
        }
    }
}

/// True when the start of a file is readable text: valid UTF-8 (a character may be cut at the end),
/// with no control characters other than tabs and line breaks.
fn looks_like_text(bytes: &[u8]) -> bool {
    let head = &bytes[..bytes.len().min(4096)];
    let valid = match std::str::from_utf8(head) {
        Ok(_) => true,
        Err(e) => e.error_len().is_none() && e.valid_up_to() + 4 > head.len(),
    };
    !head.is_empty() && valid && head.iter().all(|&b| b >= 0x20 || matches!(b, b'\t' | b'\n' | b'\r'))
}

/// The `<mergeCell ref="…">` areas of a worksheet part, which come after `</sheetData>`.
fn merged_cells_of(part: &str, stream: impl std::io::Read) -> Result<Vec<Area>> {
    let Some(tail) = after_cell_data(part, stream)? else { return Ok(Vec::new()) };
    let mut out = Vec::new();
    let mut r = Reader::new(&tail);
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"mergeCell" => {
                if let Some(text) = t.attr_str(b"ref") {
                    out.push(Area::parse(&text).map_err(|_| crate::error::xml_error(part, format!("bad merged area {text:?}")))?);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// What follows the cell data of a worksheet part (merges, validations, …), from the end of the
/// `sheetData` element on; `None` if the part has no cell data. The part is inflated in pieces and
/// only what follows the end of the cell data is kept: memory stays small however big the sheet, and
/// cell text can't be mistaken for what comes after.
pub(crate) fn after_cell_data(part: &str, mut stream: impl std::io::Read) -> Result<Option<Vec<u8>>> {
    const TAG: &[u8] = b"sheetData";
    // Room for `</x:sheetData>` or `<sheetData/>` to straddle two reads.
    const OVERLAP: usize = 32;
    let mut tail: Vec<u8> = Vec::new();
    let mut past_cells = false;
    let mut buf = vec![0u8; 1 << 20];
    loop {
        let n = stream.read(&mut buf)?;
        if n == 0 {
            break;
        }
        let from = tail.len().saturating_sub(OVERLAP);
        tail.extend_from_slice(&buf[..n]);
        if tail.len() > crate::zip::MAX_PART {
            return Err(crate::error::xml_error(part, "what follows the cells is too big to read"));
        }
        if let Some(at) = memchr::memmem::rfind(&tail[from..], TAG).map(|i| from + i) {
            // The tag's `<` is a few bytes back (`<`, `</` or `</x:`).
            let lt = memchr::memrchr(b'<', &tail[at.saturating_sub(8)..at]).map(|i| at.saturating_sub(8) + i);
            let closing = lt.is_some_and(|i| tail.get(i + 1) == Some(&b'/'));
            let empty = tail.get(at + TAG.len()) == Some(&b'/');
            if closing || empty {
                past_cells = true;
                tail.drain(..at);
                continue;
            }
        }
        if !past_cells {
            tail.drain(..tail.len().saturating_sub(OVERLAP));
        }
    }
    Ok(past_cells.then_some(tail))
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
