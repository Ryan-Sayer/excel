//! Python bindings for the `excel` crate. The Python package is `excel_rs`; this is its native part,
//! `excel_rs._native`. The pandas and polars helpers live in `excel_rs/__init__.py`.

mod arrow;

use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};

use excel::cell::Area;
use excel::write::{self, FormatId, SheetId};
use excel::{FileFormat, Value};
use pyo3::exceptions::{PyException, PyIndexError, PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyBytes, PyDate, PyDateTime, PyDict, PyFloat, PyInt, PyList, PyString, PyTime};

pyo3::create_exception!(_native, ExcelError, PyException, "Something about a workbook went wrong.");
pyo3::create_exception!(_native, SheetNotFoundError, ExcelError, "No sheet or table has that name or position.");
pyo3::create_exception!(_native, PasswordRequiredError, ExcelError, "The workbook is encrypted: pass `password=`.");
pyo3::create_exception!(_native, WrongPasswordError, ExcelError, "The password does not open the workbook.");

fn err(e: excel::Error) -> PyErr {
    match e {
        excel::Error::Io(io) => io.into(),
        excel::Error::NoSuchSheet(_) | excel::Error::NoSuchTable(_) => SheetNotFoundError::new_err(e.to_string()),
        excel::Error::Encrypted => PasswordRequiredError::new_err(e.to_string()),
        excel::Error::WrongPassword => WrongPasswordError::new_err(e.to_string()),
        other => ExcelError::new_err(other.to_string()),
    }
}

type R<T> = PyResult<T>;

trait OrPy<T> {
    fn py_err(self) -> R<T>;
}

impl<T> OrPy<T> for excel::Result<T> {
    fn py_err(self) -> R<T> {
        self.map_err(err)
    }
}

// ---------------------------------------------------------------------------------------------------
// Cell errors

/// An error value in a cell, such as `#N/A` or `#DIV/0!`.
///
/// Reading gives one for every error cell; writing one puts the error in the cell. Two compare equal
/// when they are the same error, and `str()` gives the text Excel shows.
#[pyclass(frozen, eq, hash, module = "excel_rs")]
#[derive(Clone, PartialEq, Eq, Hash)]
struct CellError {
    inner: excel::CellError,
}

#[pymethods]
impl CellError {
    #[new]
    fn new(code: &str) -> R<Self> {
        excel::CellError::parse(code)
            .map(|inner| CellError { inner })
            .ok_or_else(|| PyValueError::new_err(format!("{code:?} is not an Excel error such as \"#N/A\"")))
    }

    /// The text Excel shows, such as `"#N/A"`.
    #[getter]
    fn code(&self) -> &'static str {
        self.inner.as_str()
    }

    fn __str__(&self) -> &'static str {
        self.inner.as_str()
    }

    fn __repr__(&self) -> String {
        format!("CellError({:?})", self.inner.as_str())
    }
}

// ---------------------------------------------------------------------------------------------------
// Values: Rust to Python

/// What a date cell's number format shows: the date, the time of day, or both.
#[derive(Clone, Copy, PartialEq)]
enum Shows {
    Date,
    Time,
    Both,
}

/// Reads a number format code for date and time parts, skipping quoted text, escapes and `[...]`
/// colours (but counting `[h]` elapsed hours as a time).
fn shows(code: &str) -> Shows {
    let (mut date, mut time) = (false, false);
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                let mut inner = String::new();
                for q in chars.by_ref() {
                    if q == ']' {
                        break;
                    }
                    inner.push(q.to_ascii_lowercase());
                }
                if !inner.is_empty() && inner.chars().all(|q| matches!(q, 'h' | 'm' | 's')) {
                    time = true;
                }
            }
            'y' | 'Y' | 'd' | 'D' | 'e' => date = true,
            'h' | 'H' | 's' | 'S' => time = true,
            'A' | 'a' if chars.peek().is_some_and(|n| matches!(n, 'M' | 'm' | '/')) => time = true,
            _ => {}
        }
    }
    match (date, time) {
        (true, false) => Shows::Date,
        (false, true) => Shows::Time,
        _ => Shows::Both,
    }
}

/// A date cell as Python's `date`, `datetime` or `time`, chosen by what the cell's format shows: a
/// format with only a date gives `date` (unless the cell also holds a time, which is kept), one with
/// only a time gives `time`, anything else `datetime`.
fn date_value<'py>(py: Python<'py>, serial: f64, date1904: bool, code: &str) -> R<Bound<'py, PyAny>> {
    date_value_as(py, serial, date1904, shows(code))
}

fn date_value_as<'py>(py: Python<'py>, serial: f64, date1904: bool, format_shows: Shows) -> R<Bound<'py, PyAny>> {
    let d = excel::date::from_serial(serial, date1904);
    let whole = d.second.trunc();
    let micro = ((d.second - whole) * 1e6).round().min(999_999.0) as u32;
    let (h, m, s) = (d.hour as u8, d.minute as u8, whole as u8);
    let kind = match format_shows {
        Shows::Date if serial.fract() == 0.0 => Shows::Date,
        Shows::Time if (0.0..1.0).contains(&serial) => Shows::Time,
        _ => Shows::Both,
    };
    let made = match kind {
        Shows::Date => PyDate::new(py, d.year, d.month as u8, d.day as u8).map(Bound::into_any),
        Shows::Time => PyTime::new(py, h, m, s, micro, None).map(Bound::into_any),
        Shows::Both => PyDateTime::new(py, d.year, d.month as u8, d.day as u8, h, m, s, micro, None).map(Bound::into_any),
    };
    // A date Python cannot hold (before year 1, after 9999) stays the serial number.
    Ok(made.unwrap_or_else(|_| PyFloat::new(py, serial).into_any()))
}

/// A cell value as Python. `style` is the cell's style number, used to tell dates from times.
fn to_py<'py>(py: Python<'py>, v: Value<'_>, book: &excel::Workbook, style: u32) -> R<Bound<'py, PyAny>> {
    Ok(match v {
        Value::Empty => py.None().into_bound(py),
        Value::Number(n) => PyFloat::new(py, n).into_any(),
        Value::Date(n) => date_value(py, n, book.is_1904(), book.number_format(style))?,
        Value::Text(s) => PyString::new(py, s).into_any(),
        Value::Bool(b) => PyBool::new(py, b).to_owned().into_any(),
        Value::Error(e) => Bound::new(py, CellError { inner: e })?.into_any(),
    })
}

/// Turns many cells of one workbook into Python, remembering what repeats: what each style's number
/// format shows (worked out once a style), and one Python string for each shared string, which every
/// cell holding that text then shares (faster, and far less memory for repeated text).
struct Convert<'py, 'b> {
    py: Python<'py>,
    book: &'b excel::Workbook,
    shows: Vec<Option<Shows>>,
    strings: Vec<Option<Bound<'py, PyString>>>,
    /// One Python `date` per whole-day serial: a column of dates repeats the same days, and a `date`
    /// cannot be changed, so cells can share one.
    days: std::collections::HashMap<i64, Bound<'py, PyAny>>,
}

impl<'py, 'b> Convert<'py, 'b> {
    fn new(py: Python<'py>, book: &'b excel::Workbook) -> Self {
        Convert { py, book, shows: Vec::new(), strings: Vec::new(), days: std::collections::HashMap::new() }
    }

    fn shows_of(&mut self, style: u32) -> Shows {
        let i = style as usize;
        if i >= self.shows.len() {
            self.shows.resize(i + 1, None);
        }
        *self.shows[i].get_or_insert_with(|| shows(self.book.number_format(style)))
    }

    fn value(&mut self, v: Value<'_>, style: u32, string_id: Option<u32>) -> R<Bound<'py, PyAny>> {
        let py = self.py;
        Ok(match v {
            Value::Empty => py.None().into_bound(py),
            Value::Number(n) => PyFloat::new(py, n).into_any(),
            Value::Date(n) => {
                let format_shows = self.shows_of(style);
                if matches!(format_shows, Shows::Date) && n.fract() == 0.0 && n.abs() < 1e7 {
                    let key = n as i64;
                    if let Some(d) = self.days.get(&key) {
                        return Ok(d.clone());
                    }
                    let d = date_value_as(py, n, self.book.is_1904(), format_shows)?;
                    self.days.insert(key, d.clone());
                    d
                } else {
                    date_value_as(py, n, self.book.is_1904(), format_shows)?
                }
            }
            Value::Text(s) => match string_id {
                Some(id) => {
                    let i = id as usize;
                    if i >= self.strings.len() {
                        self.strings.resize(i + 1, None);
                    }
                    self.strings[i].get_or_insert_with(|| PyString::new(py, s)).clone().into_any()
                }
                None => PyString::new(py, s).into_any(),
            },
            Value::Bool(b) => PyBool::new(py, b).to_owned().into_any(),
            Value::Error(e) => Bound::new(py, CellError { inner: e })?.into_any(),
        })
    }
}

// ---------------------------------------------------------------------------------------------------
// Values: Python to Rust

/// A value going into a cell, owned so the text outlives the Python object it came from.
enum Owned {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Date(f64, DateKind),
    Error(excel::CellError),
}

#[derive(Clone, Copy)]
enum DateKind {
    Date,
    DateTime,
    Time,
}

impl Owned {
    fn as_cell(&self) -> write::CellValue<'_> {
        match self {
            Owned::Blank => write::CellValue::Blank,
            Owned::Number(n) => write::CellValue::Number(*n),
            Owned::Text(s) => write::CellValue::Text(s),
            Owned::Bool(b) => write::CellValue::Bool(*b),
            Owned::Date(n, _) => write::CellValue::Date(*n),
            Owned::Error(e) => write::CellValue::Error(*e),
        }
    }
}

fn from_py(v: &Bound<'_, PyAny>) -> R<Owned> {
    if v.is_none() {
        return Ok(Owned::Blank);
    }
    if let Ok(b) = v.cast::<PyBool>() {
        return Ok(Owned::Bool(b.is_true()));
    }
    if let Ok(e) = v.cast::<CellError>() {
        return Ok(Owned::Error(e.get().inner));
    }
    if let Ok(s) = v.cast::<PyString>() {
        return Ok(Owned::Text(s.to_cow()?.into_owned()));
    }
    // datetime before date: a datetime is a date too.
    if v.is_instance_of::<PyDateTime>() {
        let (y, mo, d): (i32, u32, u32) = (v.getattr("year")?.extract()?, v.getattr("month")?.extract()?, v.getattr("day")?.extract()?);
        let (h, mi, s, us): (u32, u32, u32, u32) = (
            v.getattr("hour")?.extract()?,
            v.getattr("minute")?.extract()?,
            v.getattr("second")?.extract()?,
            v.getattr("microsecond")?.extract()?,
        );
        let serial = excel::date::serial_time(y, mo, d, h, mi, s as f64 + us as f64 / 1e6);
        return Ok(Owned::Date(serial, DateKind::DateTime));
    }
    if v.is_instance_of::<PyDate>() {
        let (y, mo, d): (i32, u32, u32) = (v.getattr("year")?.extract()?, v.getattr("month")?.extract()?, v.getattr("day")?.extract()?);
        return Ok(Owned::Date(excel::date::serial(y, mo, d), DateKind::Date));
    }
    if v.is_instance_of::<PyTime>() {
        let (h, mi, s, us): (u32, u32, u32, u32) = (
            v.getattr("hour")?.extract()?,
            v.getattr("minute")?.extract()?,
            v.getattr("second")?.extract()?,
            v.getattr("microsecond")?.extract()?,
        );
        let serial = (h as f64 * 3600.0 + mi as f64 * 60.0 + s as f64 + us as f64 / 1e6) / 86_400.0;
        return Ok(Owned::Date(serial, DateKind::Time));
    }
    if v.is_instance_of::<PyInt>() {
        return Ok(Owned::Number(v.extract::<f64>()?));
    }
    // Floats, and anything with __float__ (numpy numbers, Decimal).
    match v.extract::<f64>() {
        Ok(n) if n.is_nan() => Ok(Owned::Blank), // pandas' missing value
        Ok(n) if n.is_infinite() => Err(PyValueError::new_err("Excel cannot store infinity")),
        Ok(n) => Ok(Owned::Number(n)),
        Err(_) => Err(PyTypeError::new_err(format!(
            "cannot write a {} to a cell: use None, bool, int, float, str, date, datetime, time or CellError",
            v.get_type().name()?
        ))),
    }
}

// ---------------------------------------------------------------------------------------------------
// Reading

/// A workbook opened for reading. Make one with `excel_rs.open()`.
///
/// The whole file is read into memory when it is opened; sheets are parsed when you ask for them.
#[pyclass(frozen, module = "excel_rs")]
struct Workbook {
    inner: Arc<excel::Workbook>,
}

fn open_source(py: Python<'_>, source: &Bound<'_, PyAny>, password: Option<&str>) -> R<excel::Workbook> {
    let bytes: Option<Vec<u8>> = if let Ok(b) = source.cast::<PyBytes>() {
        Some(b.as_bytes().to_vec())
    } else if source.is_instance_of::<pyo3::types::PyByteArray>() || source.is_instance_of::<pyo3::types::PyMemoryView>() {
        Some(py.get_type::<PyBytes>().call1((source,))?.extract()?)
    } else if source.hasattr("read")? {
        Some(source.call_method0("read")?.extract()?)
    } else {
        None
    };
    match bytes {
        Some(b) => py.detach(|| match password {
            Some(p) => excel::Workbook::from_bytes_with_password(b, p),
            None => excel::Workbook::from_bytes(b),
        }),
        None => {
            let path: PathBuf =
                source.extract().map_err(|_| PyTypeError::new_err("open() takes a path, bytes, or a file opened in binary mode"))?;
            py.detach(|| match password {
                Some(p) => excel::Workbook::open_with_password(&path, p),
                None => excel::Workbook::open(&path),
            })
        }
    }
    .py_err()
}

/// Opens a workbook for reading: `.xlsx`, `.xlsm`, `.xlsb`, `.xls` (Excel 5.0 to 2003), `.ods` or a
/// CSV/TSV file. The format is worked out from the contents, not the name.
///
/// `source` is a path, `bytes`, or a file object opened in binary mode. Pass `password` for an
/// encrypted workbook.
#[pyfunction]
#[pyo3(signature = (source, *, password = None))]
fn open(py: Python<'_>, source: &Bound<'_, PyAny>, password: Option<&str>) -> R<Workbook> {
    Ok(Workbook { inner: Arc::new(open_source(py, source, password)?) })
}

/// The name of the sheet given by name or position (the first sheet when none is given).
fn sheet_name(book: &excel::Workbook, sheet: Option<&Bound<'_, PyAny>>) -> R<String> {
    let Some(sheet) = sheet else {
        return book.sheet_names().first().map(|s| s.to_string()).ok_or_else(|| SheetNotFoundError::new_err("the workbook has no sheets"));
    };
    if let Ok(i) = sheet.extract::<isize>() {
        let names = book.sheet_names();
        let n = names.len() as isize;
        let at = if i < 0 { i + n } else { i };
        return names
            .get(usize::try_from(at).unwrap_or(usize::MAX))
            .map(|s| s.to_string())
            .ok_or_else(|| SheetNotFoundError::new_err(format!("there is no sheet {i}; the workbook has {n}")));
    }
    sheet.extract::<String>().map_err(|_| PyTypeError::new_err("a sheet is given by its name or its position"))
}

fn area_text(a: Area) -> String {
    a.name()
}

#[pymethods]
impl Workbook {
    /// Every sheet's name, in tab order (hidden ones too).
    #[getter]
    fn sheet_names(&self) -> Vec<String> {
        self.inner.sheet_names().into_iter().map(String::from).collect()
    }

    /// Each sheet as a dict: `name`, `visible` (`"visible"`, `"hidden"` or `"very_hidden"`) and `kind`
    /// (`"worksheet"`, `"chart"`, `"dialog"`, `"macro"` or `"module"`). Only worksheets have cells.
    #[getter]
    fn sheets<'py>(&self, py: Python<'py>) -> R<Vec<Bound<'py, PyDict>>> {
        self.inner
            .sheets()
            .iter()
            .map(|s| {
                let d = PyDict::new(py);
                d.set_item("name", &s.name)?;
                d.set_item(
                    "visible",
                    match s.visibility {
                        excel::Visibility::Visible => "visible",
                        excel::Visibility::Hidden => "hidden",
                        _ => "very_hidden",
                    },
                )?;
                d.set_item(
                    "kind",
                    match s.kind {
                        excel::SheetKind::Worksheet => "worksheet",
                        excel::SheetKind::Chart => "chart",
                        excel::SheetKind::Dialog => "dialog",
                        excel::SheetKind::Macro => "macro",
                        _ => "module",
                    },
                )?;
                Ok(d)
            })
            .collect()
    }

    /// The kind of file this is, from its contents: `"xlsx"`, `"xlsb"`, `"xls"`, `"ods"` or `"csv"`.
    #[getter]
    fn format(&self) -> &'static str {
        self.inner.format().extension()
    }

    /// True when the workbook counts dates from 1904 (old Mac workbooks). Dates are converted for you.
    #[getter]
    fn is_1904(&self) -> bool {
        self.inner.is_1904()
    }

    /// The defined names (Formulas › Name Manager) as dicts: `name`, `refers_to`, `sheet` (the
    /// position of the sheet a local name belongs to, or None) and `hidden`.
    #[getter]
    fn defined_names<'py>(&self, py: Python<'py>) -> R<Vec<Bound<'py, PyDict>>> {
        self.inner
            .defined_names()
            .iter()
            .map(|n| {
                let d = PyDict::new(py);
                d.set_item("name", &n.name)?;
                d.set_item("refers_to", &n.formula)?;
                d.set_item("sheet", n.sheet)?;
                d.set_item("hidden", n.hidden)?;
                Ok(d)
            })
            .collect()
    }

    /// A sheet's cells as a list of rows, each a list of values.
    ///
    /// Positions match the sheet: `rows[0][0]` is A1, so a sheet whose data starts at C3 begins with two
    /// rows of `None`. Give `area` (such as `"C3:F20"`) to read only that rectangle; the result then
    /// starts at its top-left corner and stops at the last row and column inside it that hold data.
    /// Every row is as wide as the widest one.
    ///
    /// Values are `None`, `float`, `str`, `bool`, `datetime.date`, `datetime.datetime`, `datetime.time`
    /// or `CellError`. A formula cell gives its last calculated value; with `formulas=True` it gives the
    /// formula as text instead, starting with `=`.
    #[pyo3(signature = (sheet = None, *, area = None, formulas = false))]
    fn read<'py>(&self, py: Python<'py>, sheet: Option<&Bound<'py, PyAny>>, area: Option<&str>, formulas: bool) -> R<Bound<'py, PyList>> {
        let book = &*self.inner;
        let name = sheet_name(book, sheet)?;
        let clip = area.map(Area::parse).transpose().py_err()?;
        let range = py
            .detach(|| match (clip, formulas) {
                (Some(a), false) => book.range_in(&name, a),
                (None, false) => book.range(&name),
                (_, true) => book.range_with_formulas(&name),
            })
            .py_err()?;
        let out = PyList::empty(py);
        let (top, left) = clip.map_or((0, 0), |a| (a.first_row, a.first_col));
        let Some(used) = range.area() else {
            return Ok(out);
        };
        let (bottom, right) = match clip {
            // Stop at the last row and column holding data, so "A1:Z1048576" doesn't give a million rows.
            Some(a) => {
                let (mut bottom, mut right) = (0, 0);
                let mut any = false;
                for (r, c, v) in range.cells() {
                    if a.contains(r, c) && !v.is_empty() {
                        (bottom, right, any) = (bottom.max(r), right.max(c), true);
                    }
                }
                if !any {
                    return Ok(out);
                }
                (bottom, right)
            }
            None => (used.last_row, used.last_col),
        };
        if bottom < top || right < left {
            return Ok(out);
        }
        let mut convert = Convert::new(py, book);
        let mut values: Vec<Bound<'py, PyAny>> = Vec::with_capacity(usize::from(right - left) + 1);
        let mut rows: Vec<Bound<'py, PyList>> = Vec::with_capacity((bottom - top) as usize + 1);
        for r in top..=bottom {
            for c in left..=right {
                let value = match formulas.then(|| range.formula(r, c)).flatten() {
                    Some(f) => {
                        let shown = excel::formula::to_display(f);
                        let text = if shown.starts_with('=') { shown } else { format!("={shown}") };
                        PyString::new(py, &text).into_any()
                    }
                    None => convert.value(range.get(r, c), range.style(r, c), range.string_id(r, c))?,
                };
                values.push(value);
            }
            rows.push(PyList::new(py, values.drain(..))?);
        }
        PyList::new(py, rows)
    }

    /// Reads a sheet row by row without holding it all in memory. Each row is a list of values from
    /// column A to the row's last cell (so rows differ in length); rows with no cells come as `[]`, so
    /// the n-th row yielded is row n+1 of the sheet.
    #[pyo3(signature = (sheet = None))]
    fn iter_rows(&self, sheet: Option<&Bound<'_, PyAny>>) -> R<RowIter> {
        let name = sheet_name(&self.inner, sheet)?;
        let rows = RowsCell::try_new(Arc::clone(&self.inner), |book| book.rows(&name)).py_err()?;
        Ok(RowIter {
            state: Mutex::new(IterState {
                rows,
                next: 0,
                pending: None,
                done: false,
                shows: Vec::new(),
                days: std::collections::HashMap::new(),
            }),
        })
    }

    /// The tables (Insert › Table) in the workbook, as dicts: `name`, `sheet`, `area` (such as
    /// `"A1:D20"`, header and totals included), `columns` (the headings), `header_rows` and
    /// `totals_rows`. `.xls`, `.ods` and CSV files have none.
    fn tables<'py>(&self, py: Python<'py>) -> R<Vec<Bound<'py, PyDict>>> {
        let tables = py.detach(|| self.inner.tables()).py_err()?;
        tables
            .iter()
            .map(|t| {
                let d = PyDict::new(py);
                d.set_item("name", &t.name)?;
                d.set_item("sheet", &t.sheet)?;
                d.set_item("area", area_text(t.area))?;
                d.set_item("columns", t.columns.iter().map(|c| c.name.as_str()).collect::<Vec<_>>())?;
                d.set_item("header_rows", t.header_rows)?;
                d.set_item("totals_rows", t.totals_rows)?;
                Ok(d)
            })
            .collect()
    }

    /// A table's cells by name, header row first (and the totals row last, if it has one).
    fn read_table<'py>(&self, py: Python<'py>, name: &str) -> R<Bound<'py, PyList>> {
        let book = &*self.inner;
        let (table, range) = py.detach(|| book.table_range(name)).py_err()?;
        let a = table.area;
        let mut convert = Convert::new(py, book);
        let mut rows = Vec::with_capacity(a.height() as usize);
        for r in a.first_row..=a.last_row {
            let values: Vec<Bound<'py, PyAny>> = (a.first_col..=a.last_col)
                .map(|c| convert.value(range.get(r, c), range.style(r, c), range.string_id(r, c)))
                .collect::<R<_>>()?;
            rows.push(PyList::new(py, values)?);
        }
        PyList::new(py, rows)
    }

    /// A sheet as an Arrow table, built in Rust: give it to `polars.DataFrame()`, `pyarrow.table()`
    /// or DuckDB. Empty rows and columns around the data are dropped (unless you give `area`).
    /// `header` is the row, counted from the first row of data, holding the column names; `None` for
    /// none (columns are then `column_0`, `column_1`, …).
    ///
    /// Each column gets one type: numbers → float64, TRUE/FALSE → boolean, dates → date, dates with
    /// times → timestamp, times → time, text → string. A column mixing kinds becomes text, and error
    /// cells give their text (`"#N/A"`).
    #[pyo3(signature = (sheet = None, *, area = None, header = Some(0)))]
    fn to_arrow(&self, py: Python<'_>, sheet: Option<&Bound<'_, PyAny>>, area: Option<&str>, header: Option<u32>) -> R<arrow::ArrowTable> {
        arrow::to_arrow(&self.inner, py, sheet, area, header)
    }

    /// The merged areas on a sheet, such as `["A1:C1", "B4:B6"]`.
    #[pyo3(signature = (sheet = None))]
    fn merged_cells(&self, sheet: Option<&Bound<'_, PyAny>>) -> R<Vec<String>> {
        let name = sheet_name(&self.inner, sheet)?;
        Ok(self.inner.merged_cells(&name).py_err()?.into_iter().map(area_text).collect())
    }

    /// A sheet's data validation rules (dropdown lists and limits on what may be typed), as dicts:
    /// `type` (`"list"`, `"whole"`, `"decimal"`, `"date"`, `"time"`, `"textLength"`, `"custom"` or
    /// `"none"`), `operator` (for the kinds that compare, else None), `sqref` (the cells, such as
    /// `"C2:C500"`, several separated by spaces), `formula1` and `formula2` (as stored, without `=`:
    /// a list's source such as `"InsurerList"`, or its choices such as `'"Open,Closed"'`),
    /// `error_style` (`"stop"`, `"warning"` or `"information"`), `error_title`, `error`,
    /// `prompt_title`, `prompt`, `allow_blank`, `show_dropdown`, `show_error` and `show_prompt`.
    ///
    /// Read from `.xlsx` and `.xlsm` files; a CSV file has none, and other formats raise ExcelError.
    #[pyo3(signature = (sheet = None))]
    fn data_validations<'py>(&self, py: Python<'py>, sheet: Option<&Bound<'py, PyAny>>) -> R<Vec<Bound<'py, PyDict>>> {
        let name = sheet_name(&self.inner, sheet)?;
        let rules = self.inner.data_validations(&name).py_err()?;
        rules
            .iter()
            .map(|v| {
                let d = PyDict::new(py);
                d.set_item("type", &v.kind)?;
                d.set_item("operator", &v.operator)?;
                d.set_item("sqref", &v.sqref)?;
                d.set_item("formula1", &v.formula1)?;
                d.set_item("formula2", &v.formula2)?;
                d.set_item("error_style", &v.error_style)?;
                d.set_item("error_title", &v.error_title)?;
                d.set_item("error", &v.error)?;
                d.set_item("prompt_title", &v.prompt_title)?;
                d.set_item("prompt", &v.prompt)?;
                d.set_item("allow_blank", v.allow_blank)?;
                d.set_item("show_dropdown", v.show_dropdown)?;
                d.set_item("show_error", v.show_error)?;
                d.set_item("show_prompt", v.show_prompt)?;
                Ok(d)
            })
            .collect()
    }

    fn __repr__(&self) -> String {
        format!("<excel_rs.Workbook {} sheets={:?}>", self.inner.format().extension(), self.inner.sheet_names())
    }
}

type RowsOf<'a> = excel::Rows<'a>;

self_cell::self_cell!(
    struct RowsCell {
        owner: Arc<excel::Workbook>,
        #[not_covariant]
        dependent: RowsOf,
    }
);

struct IterState {
    rows: RowsCell,
    /// The sheet row the next yielded list stands for.
    next: u32,
    /// A row read ahead of a gap: its index and values.
    pending: Option<(u32, Py<PyList>)>,
    done: bool,
    /// What each style's number format shows, worked out once.
    shows: Vec<Option<Shows>>,
    /// One Python `date` per whole-day serial, shared by every cell on that day.
    days: std::collections::HashMap<i64, Py<PyAny>>,
}

/// Rows of a sheet, one at a time. Made by `Workbook.iter_rows()`.
#[pyclass(module = "excel_rs")]
struct RowIter {
    state: Mutex<IterState>,
}

#[pymethods]
impl RowIter {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__(&self, py: Python<'_>) -> R<Option<Py<PyList>>> {
        let mut st = self.state.lock().map_err(|_| ExcelError::new_err("the row reader broke in another thread"))?;
        if st.pending.is_none() && !st.done {
            let IterState { rows: cell, shows: cache, days, .. } = &mut *st;
            let read: R<Option<(u32, Py<PyList>)>> = cell.with_dependent_mut(|book, rows| {
                let Some(row) = rows.next_row().py_err()? else {
                    return Ok(None);
                };
                let mut values: Vec<Bound<'_, PyAny>> = Vec::new();
                for cell in row.cells() {
                    while values.len() < usize::from(cell.col) {
                        values.push(py.None().into_bound(py));
                    }
                    let value = match cell.value {
                        Value::Date(n) => {
                            let i = cell.style as usize;
                            if i >= cache.len() {
                                cache.resize(i + 1, None);
                            }
                            let format_shows = *cache[i].get_or_insert_with(|| shows(book.number_format(cell.style)));
                            if format_shows == Shows::Date && n.fract() == 0.0 && n.abs() < 1e7 {
                                match days.get(&(n as i64)) {
                                    Some(d) => d.bind(py).clone(),
                                    None => {
                                        let d = date_value_as(py, n, book.is_1904(), format_shows)?;
                                        days.insert(n as i64, d.clone().unbind());
                                        d
                                    }
                                }
                            } else {
                                date_value_as(py, n, book.is_1904(), format_shows)?
                            }
                        }
                        other => to_py(py, other, book, cell.style)?,
                    };
                    values.push(value);
                }
                Ok(Some((row.index, PyList::new(py, values)?.unbind())))
            });
            match read? {
                Some(p) => st.pending = Some(p),
                None => st.done = true,
            }
        }
        let next = st.next;
        match st.pending.take() {
            Some((index, list)) if index == next => {
                st.next += 1;
                Ok(Some(list))
            }
            Some(ahead) => {
                st.pending = Some(ahead);
                st.next += 1;
                Ok(Some(PyList::empty(py).unbind()))
            }
            None => Ok(None),
        }
    }
}

// ---------------------------------------------------------------------------------------------------
// Writing

/// A cell format made by `Writer.add_format()`. Pass it as `format=` when writing cells.
#[pyclass(frozen, module = "excel_rs")]
struct Format {
    id: FormatId,
    /// The `Writer` it belongs to, so a format is not used with the wrong workbook.
    owner: usize,
}

#[pymethods]
impl Format {
    fn __repr__(&self) -> String {
        "<excel_rs.Format>".to_string()
    }
}

/// A workbook being written. Add sheets, write cells, then `save()` or `to_bytes()` once.
#[pyclass(module = "excel_rs")]
struct Writer {
    book: write::Workbook,
    sheets: Vec<(String, SheetId)>,
    date_formats: [Option<FormatId>; 3],
    saved: bool,
    /// Tells this Writer's formats from another's.
    key: usize,
}

static WRITERS: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);

fn parse_color(text: &str) -> R<write::Color> {
    let hex = text.trim_start_matches('#');
    if hex.len() != 6 || !hex.chars().all(|c| c.is_ascii_hexdigit()) {
        return Err(PyValueError::new_err(format!("{text:?} is not a colour like \"#1F4E79\"")));
    }
    Ok(write::Color::hex(hex))
}

fn parse_border(text: &str) -> R<write::BorderStyle> {
    Ok(match text {
        "thin" => write::BorderStyle::Thin,
        "medium" => write::BorderStyle::Medium,
        "thick" => write::BorderStyle::Thick,
        "dashed" => write::BorderStyle::Dashed,
        "dotted" => write::BorderStyle::Dotted,
        "double" => write::BorderStyle::Double,
        "hair" => write::BorderStyle::Hair,
        _ => {
            return Err(PyValueError::new_err(format!("unknown border {text:?}: use thin, medium, thick, dashed, dotted, double or hair")));
        }
    })
}

fn format_for_path(path: &Path) -> FileFormat {
    match path.extension().and_then(|e| e.to_str()).map(str::to_ascii_lowercase).as_deref() {
        Some("xls") => FileFormat::Xls,
        Some("ods") => FileFormat::Ods,
        Some("csv") => FileFormat::Csv,
        _ => FileFormat::Xlsx,
    }
}

fn parse_format_name(name: &str) -> R<FileFormat> {
    Ok(match name.to_ascii_lowercase().trim_start_matches('.') {
        "xlsx" | "xlsm" => FileFormat::Xlsx,
        "xls" => FileFormat::Xls,
        "ods" => FileFormat::Ods,
        "csv" => FileFormat::Csv,
        other => return Err(PyValueError::new_err(format!("cannot write {other:?}: use \"xlsx\", \"xls\", \"ods\" or \"csv\""))),
    })
}

impl Writer {
    fn key(&self) -> usize {
        self.key
    }

    fn check_open(&self) -> R<()> {
        if self.saved {
            return Err(ExcelError::new_err("this Writer has already been saved; make a new one"));
        }
        Ok(())
    }

    fn format_id(&self, format: Option<&Bound<'_, Format>>) -> R<Option<FormatId>> {
        format
            .map(|f| {
                let f = f.get();
                if f.owner != self.key() {
                    return Err(PyValueError::new_err("that format belongs to a different Writer"));
                }
                Ok(f.id)
            })
            .transpose()
    }

    /// The format a value is written with: the one asked for, or for a date with none, a date format.
    fn format_for(&mut self, value: &Owned, asked: Option<FormatId>) -> Option<FormatId> {
        if asked.is_some() {
            return asked;
        }
        let Owned::Date(_, kind) = value else {
            return None;
        };
        let (slot, code) = match kind {
            DateKind::Date => (0, "yyyy-mm-dd"),
            DateKind::DateTime => (1, "yyyy-mm-dd hh:mm:ss"),
            DateKind::Time => (2, "hh:mm:ss"),
        };
        Some(*self.date_formats[slot].get_or_insert_with(|| self.book.add_format(write::Format::new().num_format(code))))
    }

    fn put(&mut self, sheet: SheetId, row: u32, col: u16, value: &Owned, format: Option<FormatId>) -> R<()> {
        self.check_open()?;
        let format = self.format_for(value, format);
        self.book.sheet(sheet).write(row, col, value.as_cell(), format).py_err()?;
        Ok(())
    }

    fn finish(&mut self, format: FileFormat, password: Option<&str>) -> R<Vec<u8>> {
        self.check_open()?;
        let bytes = match (format, password) {
            (FileFormat::Xlsx, Some(p)) => self.book.to_bytes_with_password(p),
            (_, Some(_)) => return Err(PyValueError::new_err("only .xlsx files can be saved with a password")),
            (f, None) => self.book.to_bytes_as(f),
        }
        .py_err()?;
        self.saved = true;
        Ok(bytes)
    }
}

#[pymethods]
impl Writer {
    #[new]
    fn new() -> Self {
        Writer {
            book: write::Workbook::new(),
            sheets: Vec::new(),
            date_formats: [None; 3],
            saved: false,
            key: WRITERS.fetch_add(1, std::sync::atomic::Ordering::Relaxed),
        }
    }

    /// Adds a sheet and returns it. Names are up to 31 characters and must be unique.
    fn add_sheet(slf: &Bound<'_, Self>, name: &str) -> R<Worksheet> {
        let mut w = slf.borrow_mut();
        w.check_open()?;
        let id = w.book.add_sheet(name).py_err()?;
        w.sheets.push((name.to_string(), id));
        Ok(Worksheet { writer: slf.clone().unbind(), id, name: name.to_string() })
    }

    /// A sheet added earlier, by name.
    fn sheet(slf: &Bound<'_, Self>, name: &str) -> R<Worksheet> {
        let w = slf.borrow();
        let found = w.sheets.iter().find(|(n, _)| n.eq_ignore_ascii_case(name));
        match found {
            Some((n, id)) => Ok(Worksheet { writer: slf.clone().unbind(), id: *id, name: n.clone() }),
            None => Err(SheetNotFoundError::new_err(format!("no sheet is called {name:?}"))),
        }
    }

    /// Makes a cell format to pass as `format=`.
    ///
    /// `num_format` is an Excel number format such as `"#,##0.00"` or `"dd mmm yyyy"`. Colours are
    /// `"#RRGGBB"`. `align` is left, center, right, fill, justify or center_across; `valign` is top,
    /// center or bottom; `border` is thin, medium, thick, dashed, dotted, double or hair, all round
    /// the cell (`border_bottom` for just the bottom edge).
    #[pyo3(signature = (*, bold = false, italic = false, underline = false, strikeout = false, font = None, font_size = None,
        font_color = None, fill = None, num_format = None, align = None, valign = None, wrap = false, indent = None,
        border = None, border_bottom = None, border_color = None))]
    #[allow(clippy::too_many_arguments)]
    fn add_format(
        &mut self,
        bold: bool,
        italic: bool,
        underline: bool,
        strikeout: bool,
        font: Option<&str>,
        font_size: Option<f64>,
        font_color: Option<&str>,
        fill: Option<&str>,
        num_format: Option<&str>,
        align: Option<&str>,
        valign: Option<&str>,
        wrap: bool,
        indent: Option<u8>,
        border: Option<&str>,
        border_bottom: Option<&str>,
        border_color: Option<&str>,
    ) -> R<Format> {
        let mut f = write::Format::new();
        if bold {
            f = f.bold();
        }
        if italic {
            f = f.italic();
        }
        if underline {
            f = f.underline();
        }
        if strikeout {
            f = f.strikeout();
        }
        if let Some(name) = font {
            f = f.font(name);
        }
        if let Some(size) = font_size {
            f = f.font_size(size);
        }
        if let Some(c) = font_color {
            f = f.font_color(parse_color(c)?);
        }
        if let Some(c) = fill {
            f = f.fill(parse_color(c)?);
        }
        if let Some(code) = num_format {
            f = f.num_format(code);
        }
        if let Some(a) = align {
            f = f.align(match a {
                "left" => write::Align::Left,
                "center" | "centre" => write::Align::Center,
                "right" => write::Align::Right,
                "fill" => write::Align::Fill,
                "justify" => write::Align::Justify,
                "center_across" | "centre_across" => write::Align::CenterAcross,
                _ => return Err(PyValueError::new_err(format!("unknown align {a:?}"))),
            });
        }
        if let Some(a) = valign {
            f = f.valign(match a {
                "top" => write::VAlign::Top,
                "center" | "centre" => write::VAlign::Center,
                "bottom" => write::VAlign::Bottom,
                _ => return Err(PyValueError::new_err(format!("unknown valign {a:?}"))),
            });
        }
        if wrap {
            f = f.wrap();
        }
        if let Some(level) = indent {
            f = f.indent(level);
        }
        let color = border_color.map(parse_color).transpose()?;
        if let Some(b) = border {
            f = f.border(parse_border(b)?, color);
        }
        if let Some(b) = border_bottom {
            f = f.border_bottom(parse_border(b)?, color);
        }
        Ok(Format { id: self.book.add_format(f), owner: self.key() })
    }

    /// Defines a workbook name, such as `define_name("Rates", "=Data!$B$2:$B$9")`.
    fn define_name(&mut self, name: &str, refers_to: &str) -> R<()> {
        self.check_open()?;
        self.book.define_name(name, refers_to);
        Ok(())
    }

    /// Sets the title and author shown in the file's properties.
    #[pyo3(signature = (*, title = None, author = None, company = None))]
    fn set_properties(&mut self, title: Option<&str>, author: Option<&str>, company: Option<&str>) {
        if let Some(t) = title {
            self.book.set_title(t);
        }
        if let Some(a) = author {
            self.book.set_author(a);
        }
        if let Some(c) = company {
            self.book.set_company(c);
        }
    }

    /// Writes the workbook to a file. The format follows the extension: `.xlsx`/`.xlsm`, `.xls`,
    /// `.ods` or `.csv` (CSV needs a single sheet); pass `format=` to choose. `password` encrypts an
    /// `.xlsx` so Excel asks for it on opening. A Writer saves once.
    #[pyo3(signature = (path, *, format = None, password = None))]
    fn save(&mut self, py: Python<'_>, path: PathBuf, format: Option<&str>, password: Option<&str>) -> R<()> {
        let format = match format {
            Some(name) => parse_format_name(name)?,
            None => format_for_path(&path),
        };
        let bytes = py.detach(|| self.finish(format, password))?;
        py.detach(|| std::fs::write(&path, bytes))?;
        Ok(())
    }

    /// The workbook as bytes: `"xlsx"` (the default), `"xls"`, `"ods"` or `"csv"`, optionally
    /// encrypted with `password` (xlsx only). A Writer saves once.
    #[pyo3(signature = (format = "xlsx", *, password = None))]
    #[allow(clippy::wrong_self_convention)] // Python's name; it saves once, so it takes `&mut self`.
    fn to_bytes<'py>(&mut self, py: Python<'py>, format: &str, password: Option<&str>) -> R<Bound<'py, PyBytes>> {
        let format = parse_format_name(format)?;
        let bytes = py.detach(|| self.finish(format, password))?;
        Ok(PyBytes::new(py, &bytes))
    }

    fn __repr__(&self) -> String {
        format!("<excel_rs.Writer sheets={:?}>", self.sheets.iter().map(|(n, _)| n.as_str()).collect::<Vec<_>>())
    }
}

/// A sheet of a `Writer`, from `Writer.add_sheet()`. Rows and columns count from 0: `(0, 0)` is A1.
#[pyclass(frozen, module = "excel_rs")]
struct Worksheet {
    writer: Py<Writer>,
    id: SheetId,
    name: String,
}

fn cell_of(text: &str) -> R<(u32, u16)> {
    excel::cell::parse_cell(text).py_err()
}

fn col_u16(col: usize) -> R<u16> {
    u16::try_from(col).map_err(|_| PyIndexError::new_err("column out of range"))
}

#[pymethods]
impl Worksheet {
    /// The sheet's name.
    #[getter]
    fn name(&self) -> &str {
        &self.name
    }

    /// Writes one value: None (blank), bool, int, float, str, date, datetime, time or CellError. Text
    /// that starts with `=` is written as text: use `formula()` for formulas. A date with no format
    /// gets a date format so it shows as a date.
    #[pyo3(signature = (row, col, value, format = None))]
    fn write(&self, py: Python<'_>, row: u32, col: u16, value: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let v = from_py(value)?;
        let mut w = self.writer.borrow_mut(py);
        let f = w.format_id(format)?;
        w.put(self.id, row, col, &v, f)
    }

    /// Writes one value to a cell given by name, such as `"B2"`.
    #[pyo3(signature = (cell, value, format = None))]
    fn write_at(&self, py: Python<'_>, cell: &str, value: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let (row, col) = cell_of(cell)?;
        self.write(py, row, col, value, format)
    }

    /// Writes values left to right from `(row, col)`.
    #[pyo3(signature = (row, col, values, format = None))]
    fn write_row(&self, py: Python<'_>, row: u32, col: u16, values: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        let f = w.format_id(format)?;
        for (i, v) in values.try_iter()?.enumerate() {
            let v = from_py(&v?)?;
            w.put(self.id, row, col_u16(col as usize + i)?, &v, f)?;
        }
        Ok(())
    }

    /// Writes values top to bottom from `(row, col)`.
    #[pyo3(signature = (row, col, values, format = None))]
    fn write_column(&self, py: Python<'_>, row: u32, col: u16, values: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        let f = w.format_id(format)?;
        for (i, v) in values.try_iter()?.enumerate() {
            let v = from_py(&v?)?;
            let r = row.checked_add(i as u32).ok_or_else(|| PyIndexError::new_err("row out of range"))?;
            w.put(self.id, r, col, &v, f)?;
        }
        Ok(())
    }

    /// Writes a grid (an iterable of rows, each an iterable of values) with its top-left at `(row, col)`.
    #[pyo3(signature = (row, col, rows, format = None))]
    fn write_rows(&self, py: Python<'_>, row: u32, col: u16, rows: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        let f = w.format_id(format)?;
        for (i, values) in rows.try_iter()?.enumerate() {
            let r = row.checked_add(i as u32).ok_or_else(|| PyIndexError::new_err("row out of range"))?;
            for (j, v) in values?.try_iter()?.enumerate() {
                let v = from_py(&v?)?;
                w.put(self.id, r, col_u16(col as usize + j)?, &v, f)?;
            }
        }
        Ok(())
    }

    /// Writes a formula such as `"=SUM(A1:A9)"`, written as Excel shows it. `result` is the value
    /// files show until Excel recalculates (most programs recalculate on opening).
    #[pyo3(signature = (row, col, formula, format = None, result = None))]
    fn formula(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        formula: &str,
        format: Option<&Bound<'_, Format>>,
        result: Option<&Bound<'_, PyAny>>,
    ) -> R<()> {
        let cached = result.map(from_py).transpose()?.unwrap_or(Owned::Blank);
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let f = w.format_id(format)?;
        let f = w.format_for(&cached, f);
        w.book.sheet(self.id).formula(row, col, formula, f, cached.as_cell()).py_err()?;
        Ok(())
    }

    /// Writes a formula that spills into the cells around it, such as `"=SORT(A2:A20)"`.
    #[pyo3(signature = (row, col, formula, format = None))]
    fn dynamic_formula(&self, py: Python<'_>, row: u32, col: u16, formula: &str, format: Option<&Bound<'_, Format>>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let f = w.format_id(format)?;
        w.book.sheet(self.id).dynamic_formula(row, col, formula, f).py_err()?;
        Ok(())
    }

    /// Sets the width of a column, or of columns `col` to `last`, in characters.
    #[pyo3(signature = (col, width, last = None))]
    fn set_column_width(&self, py: Python<'_>, col: u16, width: f64, last: Option<u16>) {
        self.writer.borrow_mut(py).book.sheet(self.id).set_column_width(col, last.unwrap_or(col), width);
    }

    /// Sets a row's height in points.
    fn set_row_height(&self, py: Python<'_>, row: u32, points: f64) {
        self.writer.borrow_mut(py).book.sheet(self.id).set_row_height(row, points);
    }

    /// Freezes the rows above `row` and the columns left of `col`: `freeze_panes(1, 0)` keeps a header
    /// row in view.
    fn freeze_panes(&self, py: Python<'_>, row: u32, col: u16) {
        self.writer.borrow_mut(py).book.sheet(self.id).freeze_panes(row, col);
    }

    /// Merges an area such as `"A1:D1"`.
    fn merge(&self, py: Python<'_>, area: &str) -> R<()> {
        let a = Area::parse(area).py_err()?;
        self.writer.borrow_mut(py).book.sheet(self.id).merge(a);
        Ok(())
    }

    /// Adds a table (Insert › Table) over `area`, such as `"A1:C20"`: the first row is the header row,
    /// filled from `columns`. Each column is a heading, or a dict with `name` and optionally `formula`
    /// (a calculated column, such as `"=[@Qty]*[@Price]"`) and `format`. `style` is a table style
    /// name such as `"TableStyleMedium2"`.
    #[pyo3(signature = (area, *, name, columns, style = None, filter = true))]
    fn add_table(&self, py: Python<'_>, area: &str, name: &str, columns: &Bound<'_, PyAny>, style: Option<&str>, filter: bool) -> R<()> {
        let a = Area::parse(area).py_err()?;
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let mut cols = Vec::new();
        for c in columns.try_iter()? {
            let c = c?;
            let col = if let Ok(heading) = c.extract::<String>() {
                write::TableColumn::new(&heading)
            } else if let Ok(d) = c.cast::<PyDict>() {
                let heading: String =
                    d.get_item("name")?.ok_or_else(|| PyValueError::new_err("a table column dict needs a \"name\""))?.extract()?;
                let mut col = write::TableColumn::new(&heading);
                if let Some(f) = d.get_item("formula")? {
                    col = col.formula(&f.extract::<String>()?);
                }
                if let Some(f) = d.get_item("format")? {
                    let f = f.cast::<Format>()?;
                    let id = w.format_id(Some(f))?.expect("a format was given");
                    col = col.format(id);
                }
                col
            } else {
                return Err(PyTypeError::new_err("a table column is a heading or a dict"));
            };
            cols.push(col);
        }
        let mut table = write::Table::new(name, a, cols);
        if let Some(s) = style {
            table = table.style(s);
        }
        if !filter {
            table = table.without_filter();
        }
        w.book.sheet(self.id).add_table(table).py_err()?;
        Ok(())
    }

    /// Hides the sheet's tab.
    fn hide(&self, py: Python<'_>) {
        self.writer.borrow_mut(py).book.sheet(self.id).hide();
    }

    /// Turns off the grid lines.
    fn hide_gridlines(&self, py: Python<'_>) {
        self.writer.borrow_mut(py).book.sheet(self.id).hide_gridlines();
    }

    /// Sets the zoom, 10 to 400 percent.
    fn set_zoom(&self, py: Python<'_>, percent: u16) {
        self.writer.borrow_mut(py).book.sheet(self.id).set_zoom(percent);
    }

    /// Colours the sheet's tab, such as `"#1F4E79"`.
    fn set_tab_color(&self, py: Python<'_>, color: &str) -> R<()> {
        let c = parse_color(color)?;
        self.writer.borrow_mut(py).book.sheet(self.id).set_tab_color(c);
        Ok(())
    }

    /// Sets the format of whole columns, `col` to `last`: cells written later without a format show it.
    #[pyo3(signature = (col, format, last = None))]
    fn set_column_format(&self, py: Python<'_>, col: u16, format: &Bound<'_, Format>, last: Option<u16>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        let f = w.format_id(Some(format))?.expect("a format was given");
        w.book.sheet(self.id).set_column_format(col, last.unwrap_or(col), f);
        Ok(())
    }

    /// Hides column `col`, or columns `col` to `last`.
    #[pyo3(signature = (col, last = None))]
    fn hide_columns(&self, py: Python<'_>, col: u16, last: Option<u16>) {
        self.writer.borrow_mut(py).book.sheet(self.id).hide_columns(col, last.unwrap_or(col));
    }

    /// Hides a row.
    fn hide_row(&self, py: Python<'_>, row: u32) {
        self.writer.borrow_mut(py).book.sheet(self.id).hide_row(row);
    }

    /// Puts filter buttons on the header row of an area such as `"A1:D20"` (for data that is not a table).
    fn autofilter(&self, py: Python<'_>, area: &str) -> R<()> {
        let a = Area::parse(area).py_err()?;
        self.writer.borrow_mut(py).book.sheet(self.id).autofilter(a);
        Ok(())
    }

    /// Writes text in several styles in one cell. `runs` is a list of pieces, each a `str` (in the
    /// default font) or a `(str, Format)` pair; only the font parts of a format apply to a piece.
    #[pyo3(signature = (row, col, runs, format = None))]
    fn write_rich(&self, py: Python<'_>, row: u32, col: u16, runs: &Bound<'_, PyAny>, format: Option<&Bound<'_, Format>>) -> R<()> {
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let cell_format = w.format_id(format)?;
        let mut pieces: Vec<(String, Option<write::Format>)> = Vec::new();
        for run in runs.try_iter()? {
            let run = run?;
            if let Ok(text) = run.extract::<String>() {
                pieces.push((text, None));
            } else {
                let (text, f): (String, Bound<'_, Format>) =
                    run.extract().map_err(|_| PyTypeError::new_err("a rich-text piece is a str or a (str, Format) pair"))?;
                let id = w.format_id(Some(&f))?.expect("a format was given");
                pieces.push((text, Some(w.book.format(id).clone())));
            }
        }
        let runs: Vec<(&str, Option<&write::Format>)> = pieces.iter().map(|(t, f)| (t.as_str(), f.as_ref())).collect();
        w.book.sheet(self.id).write_rich(row, col, &runs, cell_format).py_err()?;
        Ok(())
    }

    /// Makes a cell a link. Give `url` for a web page, `mailto:` address or file, or `location` for a
    /// place in this workbook such as `"Rates!A1"`. `text` is what the cell shows (the address if not
    /// given) and `tip` the text shown when the pointer rests on it.
    #[pyo3(signature = (row, col, url = None, *, location = None, text = None, tip = None, format = None))]
    #[allow(clippy::too_many_arguments)]
    fn hyperlink(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        url: Option<&str>,
        location: Option<&str>,
        text: Option<&str>,
        tip: Option<&str>,
        format: Option<&Bound<'_, Format>>,
    ) -> R<()> {
        let mut link = match (url, location) {
            (Some(u), None) => write::Hyperlink::url(u),
            (None, Some(l)) => write::Hyperlink::internal(l),
            _ => return Err(PyValueError::new_err("give either url or location")),
        };
        if let Some(t) = text {
            link = link.text(t);
        }
        if let Some(t) = tip {
            link = link.tip(t);
        }
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let f = w.format_id(format)?;
        w.book.sheet(self.id).hyperlink(row, col, link, f).py_err()?;
        Ok(())
    }

    /// Adds a note to a cell (the yellow box Excel shows when the pointer rests on it). `width` and
    /// `height` are the box's size in pixels.
    #[pyo3(signature = (row, col, text, *, author = None, width = None, height = None))]
    #[allow(clippy::too_many_arguments)]
    fn note(&self, py: Python<'_>, row: u32, col: u16, text: &str, author: Option<&str>, width: Option<u32>, height: Option<u32>) -> R<()> {
        let mut note = write::Note::new(text);
        if let Some(a) = author {
            note = note.author(a);
        }
        if width.is_some() || height.is_some() {
            note = note.size(width.unwrap_or(144), height.unwrap_or(79));
        }
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        w.book.sheet(self.id).note(row, col, note).py_err()?;
        Ok(())
    }

    /// Formats cells that meet a condition. `area` is a range such as `"A2:A20"` (or several, as a
    /// list or separated by spaces). Give either `formula`, true for the cells to format and written
    /// for the top-left cell (`"=$C2<0"`), or `operator` and `value`: the operator is `>`, `<`, `>=`,
    /// `<=`, `==`, `!=`, `between` or `not_between` (the last two take `value2` too).
    #[pyo3(signature = (area, format, *, formula = None, operator = None, value = None, value2 = None))]
    #[allow(clippy::too_many_arguments)]
    fn conditional_format(
        &self,
        py: Python<'_>,
        area: &Bound<'_, PyAny>,
        format: &Bound<'_, Format>,
        formula: Option<&str>,
        operator: Option<&str>,
        value: Option<&Bound<'_, PyAny>>,
        value2: Option<&Bound<'_, PyAny>>,
    ) -> R<()> {
        let areas = areas_of(area)?;
        let rule = match (formula, operator) {
            (Some(f), None) => write::Rule::Expression(f.to_string()),
            (None, Some(op)) => {
                let op = operator_name(op)?;
                let value = value.ok_or_else(|| PyValueError::new_err("an operator needs a value"))?;
                let two = matches!(op, "between" | "notBetween");
                match (two, value2) {
                    (true, None) => return Err(PyValueError::new_err("between and not_between need value2")),
                    (false, Some(_)) => return Err(PyValueError::new_err("only between and not_between take value2")),
                    _ => {}
                }
                write::Rule::CellIs(op, rule_value(value)?, value2.map(rule_value).transpose()?)
            }
            _ => return Err(PyValueError::new_err("give either formula or operator")),
        };
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        let id = w.format_id(Some(format))?.expect("a format was given");
        let style = w.book.format(id).clone();
        w.book.sheet(self.id).conditional_format(&areas, rule, style);
        Ok(())
    }

    /// Limits what may be typed in an area (Data › Data Validation). Give one of:
    ///
    /// - `list`: a dropdown, either a list of choices or a source such as `"=Lists!$A$2:$A$9"`;
    /// - `whole` or `decimal`: `(operator, number)`, such as `(">=", 1)`;
    /// - `date`: `(operator, date)` or `("between", first, last)`;
    /// - `max_length`: the most characters allowed;
    /// - `formula`: a formula that must be true, such as `"=ISNUMBER(A2)"`.
    ///
    /// `style` is `"stop"` (refuse, the default), `"warning"` or `"information"`. `input` and
    /// `error` are `(title, message)` pairs shown when the cell is chosen and when a value is refused.
    #[pyo3(signature = (area, *, list = None, whole = None, decimal = None, date = None, max_length = None, formula = None,
        style = "stop", input = None, error = None, dropdown = true))]
    #[allow(clippy::too_many_arguments)]
    fn data_validation(
        &self,
        py: Python<'_>,
        area: &str,
        list: Option<&Bound<'_, PyAny>>,
        whole: Option<&Bound<'_, PyAny>>,
        decimal: Option<&Bound<'_, PyAny>>,
        date: Option<&Bound<'_, PyAny>>,
        max_length: Option<u32>,
        formula: Option<&str>,
        style: &str,
        input: Option<(String, String)>,
        error: Option<(String, String)>,
        dropdown: bool,
    ) -> R<()> {
        let a = Area::parse(area).py_err()?;
        let given = [list.is_some(), whole.is_some(), decimal.is_some(), date.is_some(), max_length.is_some(), formula.is_some()];
        if given.iter().filter(|g| **g).count() != 1 {
            return Err(PyValueError::new_err("give exactly one of list, whole, decimal, date, max_length or formula"));
        }
        let mut dv = if let Some(l) = list {
            if let Ok(source) = l.extract::<String>() {
                write::DataValidation::list_from(a, &source)
            } else {
                let choices: Vec<String> =
                    l.extract().map_err(|_| PyTypeError::new_err("list is a list of choices or a source like \"=A1:A9\""))?;
                let refs: Vec<&str> = choices.iter().map(String::as_str).collect();
                write::DataValidation::list_of(a, &refs)
            }
        } else if let Some(t) = whole.or(decimal) {
            let (op, n): (String, f64) = t.extract().map_err(|_| PyTypeError::new_err("whole and decimal take (operator, number)"))?;
            let op = operator_name(&op)?;
            if matches!(op, "between" | "notBetween") {
                return Err(PyValueError::new_err("whole and decimal take one operator and one number"));
            }
            if whole.is_some() { write::DataValidation::whole(a, op, n) } else { write::DataValidation::decimal(a, op, n) }
        } else if let Some(t) = date {
            let parts: Vec<Bound<'_, PyAny>> = t.extract().map_err(|_| PyTypeError::new_err("date takes (operator, date)"))?;
            let op: String = parts.first().ok_or_else(|| PyValueError::new_err("date takes (operator, date)"))?.extract()?;
            let op = operator_name(&op)?;
            let serial = |i: usize| -> R<f64> {
                match parts.get(i).map(from_py).transpose()? {
                    Some(Owned::Date(n, _)) => Ok(n),
                    _ => Err(PyTypeError::new_err("date limits are datetime.date values")),
                }
            };
            match (op, parts.len()) {
                ("between", 3) => write::DataValidation::date_between(a, serial(1)?, serial(2)?),
                ("between" | "notBetween", _) => return Err(PyValueError::new_err("date takes (\"between\", first, last)")),
                (_, 2) => write::DataValidation::date(a, op, serial(1)?),
                _ => return Err(PyValueError::new_err("date takes (operator, date)")),
            }
        } else if let Some(n) = max_length {
            write::DataValidation::text_up_to(a, n)
        } else {
            write::DataValidation::custom(a, formula.expect("one was given"))
        };
        dv = match style {
            "stop" => dv,
            "warning" => dv.warning(),
            "information" => dv.information(),
            other => return Err(PyValueError::new_err(format!("unknown style {other:?}: use stop, warning or information"))),
        };
        if let Some((title, message)) = input {
            dv = dv.input_message(&title, &message);
        }
        if let Some((title, message)) = error {
            dv = dv.error_message(&title, &message);
        }
        if !dropdown {
            dv = dv.without_dropdown();
        }
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        w.book.sheet(self.id).data_validation(dv);
        Ok(())
    }

    /// Puts a picture (PNG, JPEG or GIF) on the sheet with its top-left corner at a cell. `image` is a
    /// path or the file's bytes. `scale` is `(x, y)`, `size` the size in pixels `(width, height)`,
    /// `offset` how far from the cell's corner in pixels.
    #[pyo3(signature = (row, col, image, *, scale = None, size = None, offset = None, alt_text = None))]
    #[allow(clippy::too_many_arguments)]
    fn insert_image(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image: &Bound<'_, PyAny>,
        scale: Option<(f64, f64)>,
        size: Option<(u32, u32)>,
        offset: Option<(u32, u32)>,
        alt_text: Option<&str>,
    ) -> R<()> {
        let mut img = if let Ok(b) = image.cast::<PyBytes>() {
            write::Image::from_bytes(b.as_bytes().to_vec())
        } else {
            let path: PathBuf = image.extract().map_err(|_| PyTypeError::new_err("image is a path or bytes"))?;
            write::Image::from_path(path)
        }
        .py_err()?;
        if let Some((x, y)) = scale {
            img = img.scale(x, y);
        }
        if let Some((wd, ht)) = size {
            img = img.size(wd, ht);
        }
        if let Some((x, y)) = offset {
            img = img.offset(x, y);
        }
        if let Some(t) = alt_text {
            img = img.alt_text(t);
        }
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        w.book.sheet(self.id).insert_image(row, col, img);
        Ok(())
    }

    /// Puts a chart on the sheet with its top-left corner at a cell. `kind` is column, bar, line, pie,
    /// doughnut, scatter or area. Each series is a range of values such as `"B2:B13"`, or a dict with
    /// `values` and optionally `name` (legend text), `name_from` (a cell holding it), `categories`
    /// (the labels, or a scatter chart's x values) and `color`. Ranges without a sheet name refer to
    /// this sheet. `grouping` is clustered, stacked or percent_stacked; `legend` is right, left, top,
    /// bottom or none.
    #[pyo3(signature = (row, col, kind, series, *, title = None, x_axis_title = None, y_axis_title = None, legend = None,
        grouping = None, size = None, offset = None, alt_text = None))]
    #[allow(clippy::too_many_arguments)]
    fn insert_chart(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        kind: &str,
        series: &Bound<'_, PyAny>,
        title: Option<&str>,
        x_axis_title: Option<&str>,
        y_axis_title: Option<&str>,
        legend: Option<&str>,
        grouping: Option<&str>,
        size: Option<(u32, u32)>,
        offset: Option<(u32, u32)>,
        alt_text: Option<&str>,
    ) -> R<()> {
        use write::{ChartKind, Grouping, Legend};
        let kind = match kind {
            "column" => ChartKind::Column,
            "bar" => ChartKind::Bar,
            "line" => ChartKind::Line,
            "pie" => ChartKind::Pie,
            "doughnut" => ChartKind::Doughnut,
            "scatter" => ChartKind::Scatter,
            "area" => ChartKind::Area,
            other => return Err(PyValueError::new_err(format!("unknown chart kind {other:?}"))),
        };
        let mut chart = write::Chart::new(kind);
        let series = if series.is_instance_of::<PyString>() || series.is_instance_of::<PyDict>() {
            vec![series.clone()]
        } else {
            series.try_iter()?.collect::<R<Vec<_>>>()?
        };
        for s in series {
            chart = chart.series(series_of(&s)?);
        }
        if let Some(t) = title {
            chart = chart.title(t);
        }
        if let Some(t) = x_axis_title {
            chart = chart.x_axis_title(t);
        }
        if let Some(t) = y_axis_title {
            chart = chart.y_axis_title(t);
        }
        if let Some(l) = legend {
            chart = chart.legend(match l {
                "right" => Legend::Right,
                "left" => Legend::Left,
                "top" => Legend::Top,
                "bottom" => Legend::Bottom,
                "none" => Legend::None,
                other => return Err(PyValueError::new_err(format!("unknown legend {other:?}"))),
            });
        }
        if let Some(g) = grouping {
            chart = chart.grouping(match g {
                "clustered" => Grouping::Clustered,
                "stacked" => Grouping::Stacked,
                "percent_stacked" => Grouping::PercentStacked,
                other => return Err(PyValueError::new_err(format!("unknown grouping {other:?}"))),
            });
        }
        if let Some((wd, ht)) = size {
            chart = chart.size(wd, ht);
        }
        if let Some((x, y)) = offset {
            chart = chart.offset(x, y);
        }
        if let Some(t) = alt_text {
            chart = chart.alt_text(t);
        }
        let mut w = self.writer.borrow_mut(py);
        w.check_open()?;
        w.book.sheet(self.id).insert_chart(row, col, chart).py_err()?;
        Ok(())
    }

    fn __repr__(&self) -> String {
        format!("<excel_rs.Worksheet {:?}>", self.name)
    }
}

/// One area or several: a string (areas separated by spaces or commas) or a list of strings.
fn areas_of(area: &Bound<'_, PyAny>) -> R<Vec<Area>> {
    let texts: Vec<String> = if let Ok(s) = area.extract::<String>() {
        s.split([' ', ',']).filter(|p| !p.is_empty()).map(String::from).collect()
    } else {
        area.extract().map_err(|_| PyTypeError::new_err("an area is a range such as \"A1:B9\", or a list of them"))?
    };
    if texts.is_empty() {
        return Err(PyValueError::new_err("no area given"));
    }
    texts.iter().map(|t| Area::parse(t).py_err()).collect()
}

/// A comparison as Excel's file names it, from `>` or `greater_than` or `greaterThan`.
fn operator_name(op: &str) -> R<&'static str> {
    let key: String = op.chars().filter(|c| *c != '_' && *c != ' ').collect::<String>().to_ascii_lowercase();
    Ok(match key.as_str() {
        ">" | "greaterthan" | "gt" => "greaterThan",
        "<" | "lessthan" | "lt" => "lessThan",
        ">=" | "greaterthanorequal" | "ge" => "greaterThanOrEqual",
        "<=" | "lessthanorequal" | "le" => "lessThanOrEqual",
        "==" | "=" | "equal" | "eq" => "equal",
        "!=" | "<>" | "notequal" | "ne" => "notEqual",
        "between" => "between",
        "notbetween" => "notBetween",
        _ => return Err(PyValueError::new_err(format!("unknown operator {op:?}: use >, <, >=, <=, ==, !=, between or not_between"))),
    })
}

/// A conditional-format value as formula text: numbers as they are, text quoted, `=...` as a formula.
fn rule_value(v: &Bound<'_, PyAny>) -> R<String> {
    if let Ok(s) = v.extract::<String>() {
        return Ok(match s.strip_prefix('=') {
            Some(f) => f.to_string(),
            None => format!("\"{}\"", s.replace('"', "\"\"")),
        });
    }
    match from_py(v)? {
        Owned::Number(n) | Owned::Date(n, _) => Ok(n.to_string()),
        Owned::Bool(b) => Ok(if b { "TRUE" } else { "FALSE" }.to_string()),
        _ => Err(PyTypeError::new_err("a condition value is a number, date, bool, text or \"=formula\"")),
    }
}

fn series_of(s: &Bound<'_, PyAny>) -> R<write::Series> {
    if let Ok(values) = s.extract::<String>() {
        return Ok(write::Series::new(&values));
    }
    let d = s.cast::<PyDict>().map_err(|_| PyTypeError::new_err("a series is a range such as \"B2:B9\" or a dict"))?;
    let values: String = d.get_item("values")?.ok_or_else(|| PyValueError::new_err("a series dict needs \"values\""))?.extract()?;
    let mut series = write::Series::new(&values);
    if let Some(n) = d.get_item("name")? {
        series = series.name(&n.extract::<String>()?);
    }
    if let Some(n) = d.get_item("name_from")? {
        series = series.name_from(&n.extract::<String>()?);
    }
    if let Some(c) = d.get_item("categories")? {
        series = series.categories(&c.extract::<String>()?);
    }
    if let Some(c) = d.get_item("color").ok().flatten().or(d.get_item("colour")?) {
        series = series.colour(parse_color(&c.extract::<String>()?)?);
    }
    Ok(series)
}

// ---------------------------------------------------------------------------------------------------
// Editing

/// A formula for `Editor.set_cell()` and `Editor.append()`, such as `Formula("=SUM(B2:B9)")`. (A plain
/// `str` is always written as text, even when it starts with `=`.)
#[pyclass(frozen, module = "excel_rs")]
struct Formula {
    text: String,
}

#[pymethods]
impl Formula {
    #[new]
    fn new(text: &str) -> Self {
        Formula { text: text.to_string() }
    }

    /// The formula as typed in Excel.
    #[getter]
    fn text(&self) -> &str {
        &self.text
    }

    fn __repr__(&self) -> String {
        format!("Formula({:?})", self.text)
    }
}

fn new_value(v: &Bound<'_, PyAny>) -> R<excel::NewValue> {
    use excel::NewValue;
    if let Ok(f) = v.cast::<Formula>() {
        return Ok(NewValue::Formula(f.get().text.clone()));
    }
    Ok(match from_py(v)? {
        Owned::Blank => NewValue::Blank,
        Owned::Number(n) => NewValue::Number(n),
        Owned::Text(s) => NewValue::Text(s),
        Owned::Bool(b) => NewValue::Bool(b),
        Owned::Date(n, _) => NewValue::Date(n),
        Owned::Error(_) => return Err(PyTypeError::new_err("the editor cannot write error values")),
    })
}

/// A workbook opened to change in place: append rows to tables, set cells, and add tables, defined
/// names and dropdowns, keeping everything else in the file exactly as it was (formats, charts, macros, pivot tables). Make one with
/// `excel_rs.edit()`. Only `.xlsx` and `.xlsm` files can be edited.
///
/// Nothing changes until `save()`. A workbook opened with a password is locked with it again on
/// saving, unless you call `remove_password()`.
#[pyclass(module = "excel_rs")]
struct Editor {
    inner: excel::Editor,
}

/// Opens an `.xlsx` or `.xlsm` workbook for editing in place. `source` is a path, `bytes` or a binary
/// file object; pass `password` for an encrypted workbook.
#[pyfunction]
#[pyo3(signature = (source, *, password = None))]
fn edit(py: Python<'_>, source: &Bound<'_, PyAny>, password: Option<&str>) -> R<Editor> {
    let bytes: Option<Vec<u8>> = if let Ok(b) = source.cast::<PyBytes>() {
        Some(b.as_bytes().to_vec())
    } else if source.hasattr("read")? {
        Some(source.call_method0("read")?.extract()?)
    } else {
        None
    };
    let inner = match bytes {
        Some(b) => py.detach(|| match password {
            Some(p) => excel::Editor::from_bytes_with_password(b, p),
            None => excel::Editor::from_bytes(b),
        }),
        None => {
            let path: PathBuf =
                source.extract().map_err(|_| PyTypeError::new_err("edit() takes a path, bytes, or a file opened in binary mode"))?;
            py.detach(|| match password {
                Some(p) => excel::Editor::open_with_password(&path, p),
                None => excel::Editor::open(&path),
            })
        }
    }
    .py_err()?;
    Ok(Editor { inner })
}

#[pymethods]
impl Editor {
    /// The tables as they were when the file was opened: dicts with `name`, `sheet`, `area` and `columns`.
    fn tables<'py>(&self, py: Python<'py>) -> R<Vec<Bound<'py, PyDict>>> {
        self.inner
            .tables()
            .py_err()?
            .iter()
            .map(|t| {
                let d = PyDict::new(py);
                d.set_item("name", &t.name)?;
                d.set_item("sheet", &t.sheet)?;
                d.set_item("area", area_text(t.area))?;
                d.set_item("columns", t.columns.iter().map(|c| c.name.as_str()).collect::<Vec<_>>())?;
                Ok(d)
            })
            .collect()
    }

    /// The defined names as they were when the file was opened: dicts with `name`, `refers_to`,
    /// `sheet` (the position of the sheet a local name belongs to, or None) and `hidden`.
    #[getter]
    fn defined_names<'py>(&self, py: Python<'py>) -> R<Vec<Bound<'py, PyDict>>> {
        self.inner
            .defined_names()
            .iter()
            .map(|n| {
                let d = PyDict::new(py);
                d.set_item("name", &n.name)?;
                d.set_item("refers_to", &n.formula)?;
                d.set_item("sheet", n.sheet)?;
                d.set_item("hidden", n.hidden)?;
                Ok(d)
            })
            .collect()
    }

    /// Makes a new Excel table over cells already on a sheet, such as
    /// `add_table("Lists", "Insurers", "A1:A40")`. The first row of `area` is the header row. The
    /// column names are the header cells' text (an empty one becomes `Column1`, `Column2`…, a repeated
    /// one gets a number, as Excel does it) unless `columns` gives them; either way they are written
    /// into the header cells. `style` is a table style such as `"TableStyleLight9"`; `filter=False`
    /// leaves out the filter buttons.
    ///
    /// Raises ExcelError for a name a table or defined name already has, an area that overlaps
    /// another table, merged cells or the sheet's filter, or an area with no row under the header.
    /// Rows can then be added with `append()`.
    #[pyo3(signature = (sheet, name, area, *, columns = None, style = None, filter = true))]
    fn add_table(&mut self, sheet: &str, name: &str, area: &str, columns: Option<Vec<String>>, style: Option<&str>, filter: bool) -> R<()> {
        let mut t = excel::NewTable::new(name, Area::parse(area).py_err()?);
        if let Some(c) = &columns {
            t = t.columns(&c.iter().map(String::as_str).collect::<Vec<_>>());
        }
        if let Some(s) = style {
            t = t.style(s);
        }
        if !filter {
            t = t.without_filter();
        }
        self.inner.add_table(sheet, t).py_err()?;
        Ok(())
    }

    /// Defines a name, or replaces the one already called that: `refers_to` is a formula as typed in
    /// Excel, such as `"=Insurers[Insurer]"` or `"=Lists!$A$2:$A$40"`. With `sheet`, the name is local
    /// to that sheet. Names are kept in Excel's order.
    #[pyo3(signature = (name, refers_to, sheet = None))]
    fn define_name(&mut self, name: &str, refers_to: &str, sheet: Option<&str>) -> R<()> {
        self.inner.define_name(name, refers_to, sheet).py_err()?;
        Ok(())
    }

    /// Removes a defined name: the workbook one, or with `sheet` the one local to that sheet. Raises
    /// ExcelError if there is no such name.
    #[pyo3(signature = (name, sheet = None))]
    fn remove_name(&mut self, name: &str, sheet: Option<&str>) -> R<()> {
        self.inner.remove_name(name, sheet).py_err()?;
        Ok(())
    }

    /// Adds a dropdown to cells: `list_from` is the source of its choices (`"=InsurerList"`,
    /// `"=Lists!$A$2:$A$40"`), or `list_of` the choices themselves (short lists: at most 255
    /// characters in all). `error_style` is `"stop"` (refuse other values), `"warning"` or
    /// `"information"`; `error_title` and `error` are the message shown for a value not in the list,
    /// `prompt_title` and `prompt` the hint shown when a cell is selected. The sheet's other rules
    /// are kept.
    #[pyo3(signature = (sheet, area, *, list_from = None, list_of = None, error_style = "stop", error_title = None, error = None,
        prompt_title = None, prompt = None, allow_blank = true, dropdown = true))]
    #[allow(clippy::too_many_arguments)]
    fn add_data_validation(
        &mut self,
        sheet: &str,
        area: &str,
        list_from: Option<&str>,
        list_of: Option<Vec<String>>,
        error_style: &str,
        error_title: Option<&str>,
        error: Option<&str>,
        prompt_title: Option<&str>,
        prompt: Option<&str>,
        allow_blank: bool,
        dropdown: bool,
    ) -> R<()> {
        let a = Area::parse(area).py_err()?;
        let mut dv = match (list_from, &list_of) {
            (Some(source), None) => write::DataValidation::list_from(a, source),
            (None, Some(choices)) => write::DataValidation::list_of(a, &choices.iter().map(String::as_str).collect::<Vec<_>>()),
            _ => return Err(PyValueError::new_err("give one of list_from or list_of")),
        };
        dv = match error_style {
            "stop" => dv,
            "warning" => dv.warning(),
            "information" => dv.information(),
            other => return Err(PyValueError::new_err(format!("unknown error_style {other:?}: use stop, warning or information"))),
        };
        if error_title.is_some() || error.is_some() {
            dv = dv.error_message(error_title.unwrap_or(""), error.unwrap_or(""));
        }
        if prompt_title.is_some() || prompt.is_some() {
            dv = dv.input_message(prompt_title.unwrap_or(""), prompt.unwrap_or(""));
        }
        if !dropdown {
            dv = dv.without_dropdown();
        }
        self.inner.add_data_validation(sheet, dv.allow_blank(allow_blank)).py_err()?;
        Ok(())
    }

    /// Adds a row to the bottom of a table. `row` maps column headings (any case) to values; columns
    /// left out take the column's calculated formula, or stay empty. New cells take the style of the
    /// row above, and the table, its conditional formats and validations grow to take the row in.
    fn append(&mut self, table: &str, row: &Bound<'_, PyDict>) -> R<()> {
        let mut add = excel::TableAppend::new();
        for (k, v) in row.iter() {
            let column: String = k.extract().map_err(|_| PyTypeError::new_err("column headings are str"))?;
            add = add.set(&column, new_value(&v)?);
        }
        self.inner.append(table, add).py_err()?;
        Ok(())
    }

    /// Adds several rows to a table, in order: an iterable of dicts as for `append()`.
    fn append_rows(&mut self, table: &str, rows: &Bound<'_, PyAny>) -> R<()> {
        for row in rows.try_iter()? {
            let row = row?;
            self.append(table, row.cast::<PyDict>().map_err(|_| PyTypeError::new_err("each row is a dict of heading to value"))?)?;
        }
        Ok(())
    }

    /// Sets one cell, keeping its format. The value is None (empties it), bool, int, float, str, a
    /// date, or a `Formula`. A date is stored as a number, so the cell should already show dates.
    fn set_cell(&mut self, sheet: &str, row: u32, col: u16, value: &Bound<'_, PyAny>) -> R<()> {
        self.inner.set_cell(sheet, row, col, new_value(value)?).py_err()?;
        Ok(())
    }

    /// Sets one cell given by name, such as `set_at("Data", "B2", 10)`.
    fn set_at(&mut self, sheet: &str, cell: &str, value: &Bound<'_, PyAny>) -> R<()> {
        let (row, col) = cell_of(cell)?;
        self.set_cell(sheet, row, col, value)
    }

    /// True when the workbook was opened with a password (so saving locks it again).
    #[getter]
    fn has_password(&self) -> bool {
        self.inner.has_password()
    }

    /// Forgets the password the workbook was opened with, so it saves unlocked.
    fn remove_password(&mut self) {
        self.inner.remove_password();
    }

    /// Writes the edited workbook, which may be over the file it came from: it is written beside it
    /// and swapped in, so a failure never leaves half a file. `password` locks it with that password.
    /// The editor is unchanged, so you may keep editing and save again.
    #[pyo3(signature = (path, *, password = None))]
    fn save(&self, py: Python<'_>, path: PathBuf, password: Option<&str>) -> R<()> {
        py.detach(|| match password {
            Some(p) => self.inner.save_with_password(&path, p),
            None => self.inner.save(&path),
        })
        .py_err()
    }

    /// The edited workbook as bytes, optionally locked with `password`.
    #[pyo3(signature = (*, password = None))]
    fn to_bytes<'py>(&self, py: Python<'py>, password: Option<&str>) -> R<Bound<'py, PyBytes>> {
        let bytes = py
            .detach(|| match password {
                Some(p) => self.inner.to_bytes_with_password(p),
                None => self.inner.to_bytes(),
            })
            .py_err()?;
        Ok(PyBytes::new(py, &bytes))
    }

    fn __repr__(&self) -> String {
        "<excel_rs.Editor>".to_string()
    }
}

// ---------------------------------------------------------------------------------------------------

/// The column letters for a zero-based column: `column_name(27) == "AB"`.
#[pyfunction]
fn column_name(col: u16) -> String {
    excel::cell::col_name(col)
}

/// The name of a zero-based cell: `cell_name(0, 1) == "B1"`.
#[pyfunction]
fn cell_name(row: u32, col: u16) -> String {
    excel::cell::cell_name(row, col)
}

/// The zero-based `(row, col)` of a cell name: `parse_cell("B1") == (0, 1)`.
#[pyfunction]
fn parse_cell(cell: &str) -> R<(u32, u16)> {
    cell_of(cell)
}

#[pymodule]
mod _native {
    #[pymodule_export]
    use super::arrow::ArrowTable;
    #[pymodule_export]
    use super::{
        CellError, Editor, ExcelError, Format, Formula, PasswordRequiredError, RowIter, SheetNotFoundError, Workbook, Worksheet, Writer,
        WrongPasswordError, cell_name, column_name, edit, open, parse_cell,
    };
}
