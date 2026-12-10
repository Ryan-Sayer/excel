//! Sheets as Arrow tables. The columns are built here in Rust and handed over through the Arrow
//! PyCapsule interface (`__arrow_c_stream__`), so polars, pyarrow, pandas and DuckDB take them without
//! a Python object per cell.

use std::sync::Arc;

use arrow_array::builder::{
    BooleanBuilder, Date32Builder, Float64Builder, StringBuilder, Time64MicrosecondBuilder, TimestampMicrosecondBuilder,
};
use arrow_array::ffi_stream::FFI_ArrowArrayStream;
use arrow_array::{ArrayRef, NullArray, RecordBatch, RecordBatchIterator, RecordBatchOptions};
use arrow_schema::{DataType, Field, Schema, TimeUnit};
use excel::Value;
use excel::cell::Area;
use pyo3::prelude::*;
use pyo3::types::PyCapsule;

use super::{OrPy, R, Shows, sheet_name, shows};

/// What one cell holds, as far as choosing a column type goes.
#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Number = 1,
    Bool = 2,
    Text = 4,
    Error = 8,
    Date = 16,
    DateTime = 32,
    Time = 64,
}

/// A date cell's parts, worked out once.
struct When {
    days: i32,
    micros_of_day: i64,
    kind: Kind,
    year: i32,
    month: u32,
    day: u32,
}

fn days_from_civil(y: i32, m: u32, d: u32) -> i32 {
    // Howard Hinnant's algorithm: days since 1970-01-01 in the proleptic Gregorian calendar.
    let y = if m <= 2 { y - 1 } else { y } as i64;
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let m = m as i64;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d as i64 - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    (era * 146_097 + doe - 719_468) as i32
}

/// Splits a date serial the way reading into Python does (see `date_value`), so both paths agree.
fn when(serial: f64, date1904: bool, code: &str) -> When {
    let d = excel::date::from_serial(serial, date1904);
    let whole = d.second.trunc();
    let micro = ((d.second - whole) * 1e6).round().min(999_999.0) as i64;
    let micros_of_day = ((d.hour as i64 * 60 + d.minute as i64) * 60 + whole as i64) * 1_000_000 + micro;
    let kind = match shows(code) {
        Shows::Date if serial.fract() == 0.0 => Kind::Date,
        Shows::Time if (0.0..1.0).contains(&serial) => Kind::Time,
        _ => Kind::DateTime,
    };
    When { days: days_from_civil(d.year, d.month, d.day), micros_of_day, kind, year: d.year, month: d.month, day: d.day }
}

/// A cell's text as Python's `str()` gives it for the value reading returns.
fn render(v: Value<'_>, book: &excel::Workbook, style: u32, out: &mut String) {
    use std::fmt::Write;
    match v {
        Value::Empty => {}
        Value::Text(s) => out.push_str(s),
        Value::Bool(b) => out.push_str(if b { "True" } else { "False" }),
        Value::Error(e) => out.push_str(e.as_str()),
        Value::Number(n) => {
            if n.fract() == 0.0 && n.abs() < 1e16 {
                let _ = write!(out, "{n:.1}");
            } else {
                let _ = write!(out, "{n}");
            }
        }
        Value::Date(n) => {
            let w = when(n, book.is_1904(), book.number_format(style));
            let (secs, micro) = (w.micros_of_day / 1_000_000, w.micros_of_day % 1_000_000);
            let (h, m, s) = (secs / 3600, secs / 60 % 60, secs % 60);
            if w.kind != Kind::Time {
                let _ = write!(out, "{:04}-{:02}-{:02}", w.year, w.month, w.day);
            }
            if w.kind != Kind::Date {
                if w.kind == Kind::DateTime {
                    out.push(' ');
                }
                let _ = write!(out, "{h:02}:{m:02}:{s:02}");
                if micro != 0 {
                    let _ = write!(out, ".{micro:06}");
                }
            }
        }
    }
}

fn kind_of(v: Value<'_>, book: &excel::Workbook, style: u32) -> Option<Kind> {
    Some(match v {
        Value::Empty => return None,
        Value::Number(_) => Kind::Number,
        Value::Bool(_) => Kind::Bool,
        Value::Text(_) => Kind::Text,
        Value::Error(_) => Kind::Error,
        Value::Date(n) => when(n, book.is_1904(), book.number_format(style)).kind,
    })
}

/// The column type for the kinds of value found in it. Anything mixed becomes text, except dates with
/// and without a time, which become timestamps.
fn data_type(kinds: u8) -> DataType {
    const D: u8 = Kind::Date as u8;
    const DT: u8 = Kind::DateTime as u8;
    match kinds {
        0 => DataType::Null,
        k if k == Kind::Number as u8 => DataType::Float64,
        k if k == Kind::Bool as u8 => DataType::Boolean,
        k if k == D => DataType::Date32,
        k if k == DT || k == D | DT => DataType::Timestamp(TimeUnit::Microsecond, None),
        k if k == Kind::Time as u8 => DataType::Time64(TimeUnit::Microsecond),
        _ => DataType::Utf8,
    }
}

struct Grid<'a> {
    range: &'a excel::Range<'a>,
    book: &'a excel::Workbook,
    first_row: u32,
    last_row: u32,
}

impl Grid<'_> {
    fn column(&self, col: u16) -> (DataType, ArrayRef) {
        let rows = self.first_row..=self.last_row;
        let (range, book) = (self.range, self.book);
        let mut kinds = 0u8;
        for r in rows.clone() {
            if let Some(k) = kind_of(range.get(r, col), book, range.style(r, col)) {
                kinds |= k as u8;
            }
        }
        let n = if self.last_row >= self.first_row { (self.last_row - self.first_row + 1) as usize } else { 0 };
        let ty = data_type(kinds);
        let date = |r: u32| match range.get(r, col) {
            Value::Date(s) => Some(when(s, book.is_1904(), book.number_format(range.style(r, col)))),
            _ => None,
        };
        let array: ArrayRef = match &ty {
            DataType::Null => Arc::new(NullArray::new(n)),
            DataType::Float64 => {
                let mut b = Float64Builder::with_capacity(n);
                for r in rows {
                    b.append_option(match range.get(r, col) {
                        Value::Number(x) => Some(x),
                        _ => None,
                    });
                }
                Arc::new(b.finish())
            }
            DataType::Boolean => {
                let mut b = BooleanBuilder::with_capacity(n);
                for r in rows {
                    b.append_option(match range.get(r, col) {
                        Value::Bool(x) => Some(x),
                        _ => None,
                    });
                }
                Arc::new(b.finish())
            }
            DataType::Date32 => {
                let mut b = Date32Builder::with_capacity(n);
                for r in rows {
                    b.append_option(date(r).map(|w| w.days));
                }
                Arc::new(b.finish())
            }
            DataType::Timestamp(..) => {
                let mut b = TimestampMicrosecondBuilder::with_capacity(n);
                for r in rows {
                    b.append_option(date(r).map(|w| w.days as i64 * 86_400_000_000 + w.micros_of_day));
                }
                Arc::new(b.finish())
            }
            DataType::Time64(_) => {
                let mut b = Time64MicrosecondBuilder::with_capacity(n);
                for r in rows {
                    b.append_option(date(r).map(|w| w.micros_of_day));
                }
                Arc::new(b.finish())
            }
            _ => {
                let mut b = StringBuilder::with_capacity(n, n * 8);
                let mut text = String::new();
                for r in rows {
                    match range.get(r, col) {
                        Value::Empty => b.append_null(),
                        Value::Text(s) => b.append_value(s),
                        v => {
                            text.clear();
                            render(v, book, range.style(r, col), &mut text);
                            b.append_value(&text);
                        }
                    }
                }
                Arc::new(b.finish())
            }
        };
        (ty, array)
    }
}

/// Column names from a header row as pandas makes them: blanks become `Unnamed: n`, repeats get `.1`, `.2`.
fn headings(grid: &Grid<'_>, row: u32, left: u16, right: u16) -> Vec<String> {
    let mut seen = std::collections::HashMap::<String, usize>::new();
    (left..=right)
        .enumerate()
        .map(|(i, c)| {
            let mut name = String::new();
            render(grid.range.get(row, c), grid.book, grid.range.style(row, c), &mut name);
            if name.is_empty() {
                name = format!("Unnamed: {i}");
            }
            match seen.get_mut(&name) {
                Some(count) => {
                    *count += 1;
                    format!("{name}.{count}")
                }
                None => {
                    seen.insert(name.clone(), 0);
                    name
                }
            }
        })
        .collect()
}

fn blank(v: &Value<'_>) -> bool {
    matches!(v, Value::Empty) || matches!(v, Value::Text(s) if s.is_empty())
}

/// A sheet as an Arrow table. Made by `Workbook.to_arrow()`; pass it to `polars.DataFrame()`,
/// `pyarrow.table()`, `duckdb.from_arrow()` or anything else that reads the Arrow PyCapsule interface.
#[pyclass(frozen, module = "excel_rs")]
pub(crate) struct ArrowTable {
    batch: RecordBatch,
}

#[pymethods]
impl ArrowTable {
    /// The Arrow PyCapsule stream interface: a fresh stream each time it is asked for.
    #[pyo3(signature = (requested_schema = None))]
    fn __arrow_c_stream__<'py>(&self, py: Python<'py>, requested_schema: Option<Bound<'py, PyAny>>) -> R<Bound<'py, PyCapsule>> {
        let _ = requested_schema; // the columns are given as they are
        let reader = RecordBatchIterator::new(vec![Ok(self.batch.clone())], self.batch.schema());
        let stream = FFI_ArrowArrayStream::new(Box::new(reader));
        PyCapsule::new_with_value(py, stream, c"arrow_array_stream")
    }

    /// How many rows of data (not counting the header row).
    #[getter]
    fn num_rows(&self) -> usize {
        self.batch.num_rows()
    }

    /// The column names.
    #[getter]
    fn column_names(&self) -> Vec<String> {
        self.batch.schema().fields().iter().map(|f| f.name().clone()).collect()
    }

    fn __len__(&self) -> usize {
        self.batch.num_rows()
    }

    fn __repr__(&self) -> String {
        format!("<excel_rs.ArrowTable rows={} columns={:?}>", self.batch.num_rows(), self.column_names())
    }
}

/// A sheet as an Arrow table, built in Rust: give it to `polars.DataFrame()`, `pyarrow.table()`
/// or DuckDB. Empty rows and columns around the data are dropped (unless you give `area`).
/// `header` is the row, counted from the first row of data, holding the column names; `None` for
/// none (columns are then `column_0`, `column_1`, …).
///
/// Each column gets one type: numbers → float64, TRUE/FALSE → boolean, dates → date, dates with
/// times → timestamp, times → time, text → string. A column mixing kinds becomes text, and error
/// cells give their text (`"#N/A"`).
pub(crate) fn to_arrow(
    book: &excel::Workbook,
    py: Python<'_>,
    sheet: Option<&Bound<'_, PyAny>>,
    area: Option<&str>,
    header: Option<u32>,
) -> R<ArrowTable> {
    let name = sheet_name(book, sheet)?;
    let clip = area.map(Area::parse).transpose().py_err()?;
    py.detach(|| -> R<ArrowTable> {
        let range = match clip {
            Some(a) => book.range_in(&name, a),
            None => book.range(&name),
        }
        .py_err()?;
        // The block of cells holding data.
        let mut bounds: Option<(u32, u32, u16, u16)> = None;
        for (r, c, v) in range.cells() {
            if blank(&v) || clip.is_some_and(|a| !a.contains(r, c)) {
                continue;
            }
            bounds = Some(match bounds {
                None => (r, r, c, c),
                Some((t, b, l, rt)) => (t.min(r), b.max(r), l.min(c), rt.max(c)),
            });
        }
        let empty = || ArrowTable { batch: RecordBatch::new_empty(Arc::new(Schema::empty())) };
        let Some((mut top, bottom, mut left, right)) = bounds else {
            return Ok(empty());
        };
        if let Some(a) = clip {
            (top, left) = (a.first_row, a.first_col);
        }
        let first_data = match header {
            Some(h) => top.checked_add(h).and_then(|r| r.checked_add(1)),
            None => Some(top),
        };
        let Some(first_data) = first_data else {
            return Ok(empty());
        };
        if header.is_some() && first_data - 1 > bottom {
            return Ok(empty());
        }
        let grid = Grid { range: &range, book, first_row: first_data, last_row: bottom };
        let names = match header {
            Some(_) => headings(&grid, first_data - 1, left, right),
            None => (0..=(right - left)).map(|i| format!("column_{i}")).collect(),
        };
        let cols: Vec<u16> = (left..=right).collect();
        let cells = cols.len() * (bottom.saturating_sub(first_data) as usize + 1);
        let built: Vec<(DataType, ArrayRef)> = if cells < 50_000 || cols.len() == 1 {
            cols.iter().map(|&c| grid.column(c)).collect()
        } else {
            // One column per task, spread over the cores.
            let threads = std::thread::available_parallelism().map_or(4, |n| n.get()).min(cols.len());
            let next = std::sync::atomic::AtomicUsize::new(0);
            let mut out: Vec<Option<(DataType, ArrayRef)>> = vec![None; cols.len()];
            let slots: Vec<std::sync::Mutex<&mut Option<(DataType, ArrayRef)>>> = out.iter_mut().map(std::sync::Mutex::new).collect();
            std::thread::scope(|s| {
                for _ in 0..threads {
                    s.spawn(|| {
                        loop {
                            let i = next.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
                            let Some(&c) = cols.get(i) else { break };
                            let col = grid.column(c);
                            **slots[i].lock().expect("not poisoned") = Some(col);
                        }
                    });
                }
            });
            drop(slots);
            out.into_iter().map(|c| c.expect("every column built")).collect()
        };
        let rows = bottom.saturating_sub(first_data) as usize + usize::from(first_data <= bottom);
        let fields: Vec<Field> = names.iter().zip(&built).map(|(n, (ty, _))| Field::new(n, ty.clone(), true)).collect();
        let arrays: Vec<ArrayRef> = built.into_iter().map(|(_, a)| a).collect();
        let batch =
            RecordBatch::try_new_with_options(Arc::new(Schema::new(fields)), arrays, &RecordBatchOptions::new().with_row_count(Some(rows)))
                .map_err(|e| super::ExcelError::new_err(e.to_string()))?;
        Ok(ArrowTable { batch })
    })
}
