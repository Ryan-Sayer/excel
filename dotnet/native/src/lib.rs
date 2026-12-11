//! The native half of the ExcelRs NuGet package: a plain C ABI over the `excel` crate that the C#
//! wrapper (`dotnet/src/ExcelRs`) calls through `LibraryImport`. Nothing here is meant to be called
//! by hand.
//!
//! The rules every function follows:
//!
//! - Text goes in as UTF-8: a pointer and a byte length. A null pointer means "none".
//! - Every function that can fail returns a status (0 is success, see `Status`) and leaves a
//!   message for [`excel_last_error`] on the calling thread. A panic is caught and becomes a status:
//!   it never crosses into .NET.
//! - Things .NET holds on to (workbooks, sheets read into memory, row readers, writers, editors,
//!   byte blobs) are boxed and handed over as opaque pointers, each freed by its own `_free`.
//! - Reading moves cells in bulk: one call fills arrays .NET allocated, so the per-cell cost is a
//!   loop in Rust, not a call across the boundary. Writing does the same in the other direction.

#![allow(clippy::missing_safety_doc)] // Every function here is called only by the C# wrapper.

use std::cell::RefCell;
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::path::Path;
use std::sync::Arc;

use excel::cell::Area;
use excel::write::{self, FormatId, SheetId};
use excel::{FileFormat, Value};

// ---------------------------------------------------------------------------------------------------
// Status, errors and plumbing

/// What a call returns. The C# side turns each into its own exception type.
#[repr(i32)]
#[derive(Clone, Copy)]
enum Status {
    Ok = 0,
    Failed = 1,
    Io = 2,
    NoSuchSheet = 3,
    PasswordRequired = 4,
    WrongPassword = 5,
    BadArgument = 6,
    Panic = 7,
    NotFound = 8,
}

thread_local! {
    static LAST_ERROR: RefCell<String> = const { RefCell::new(String::new()) };
}

fn set_error(message: String) {
    LAST_ERROR.with(|e| *e.borrow_mut() = message);
}

/// Something that went wrong, with the status it maps to.
struct Fail(Status, String);

impl From<excel::Error> for Fail {
    fn from(e: excel::Error) -> Self {
        let status = match &e {
            excel::Error::Io(io) if io.kind() == std::io::ErrorKind::NotFound => Status::NotFound,
            excel::Error::Io(_) => Status::Io,
            excel::Error::NoSuchSheet(_) | excel::Error::NoSuchTable(_) => Status::NoSuchSheet,
            excel::Error::Encrypted => Status::PasswordRequired,
            excel::Error::WrongPassword => Status::WrongPassword,
            _ => Status::Failed,
        };
        Fail(status, e.to_string())
    }
}

impl From<std::io::Error> for Fail {
    fn from(e: std::io::Error) -> Self {
        let status = if e.kind() == std::io::ErrorKind::NotFound { Status::NotFound } else { Status::Io };
        Fail(status, e.to_string())
    }
}

fn bad(message: impl Into<String>) -> Fail {
    Fail(Status::BadArgument, message.into())
}

type R<T> = Result<T, Fail>;

/// Runs `f`, turning an error or a panic into a status and a message for [`excel_last_error`].
fn guard(f: impl FnOnce() -> R<()>) -> i32 {
    match catch_unwind(AssertUnwindSafe(f)) {
        Ok(Ok(())) => Status::Ok as i32,
        Ok(Err(Fail(status, message))) => {
            set_error(message);
            status as i32
        }
        Err(panic) => {
            let text = panic
                .downcast_ref::<&str>()
                .map(|s| s.to_string())
                .or_else(|| panic.downcast_ref::<String>().cloned())
                .unwrap_or_else(|| "unknown panic".into());
            set_error(format!("internal error in the excel library: {text}"));
            Status::Panic as i32
        }
    }
}

/// Copies the last error message on this thread into `buf` (UTF-8, not terminated) and returns its
/// full length in bytes, so a caller can ask again with a bigger buffer.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_last_error(buf: *mut u8, cap: usize) -> usize {
    LAST_ERROR.with(|e| {
        let e = e.borrow();
        let n = e.len().min(cap);
        if n > 0 && !buf.is_null() {
            // SAFETY: the caller gives a buffer of `cap` writable bytes.
            unsafe { std::ptr::copy_nonoverlapping(e.as_ptr(), buf, n) };
        }
        e.len()
    })
}

/// UTF-8 text from .NET, `None` for a null pointer.
unsafe fn text<'a>(ptr: *const u8, len: usize) -> R<Option<&'a str>> {
    if ptr.is_null() {
        return Ok(None);
    }
    // SAFETY: the caller passes `len` readable bytes that stay alive for the call.
    let bytes = unsafe { std::slice::from_raw_parts(ptr, len) };
    std::str::from_utf8(bytes).map(Some).map_err(|_| bad("text is not valid UTF-8"))
}

unsafe fn need_text<'a>(ptr: *const u8, len: usize, what: &str) -> R<&'a str> {
    unsafe { text(ptr, len) }?.ok_or_else(|| bad(format!("{what} is missing")))
}

unsafe fn bytes<'a>(ptr: *const u8, len: usize) -> &'a [u8] {
    if ptr.is_null() || len == 0 {
        return &[];
    }
    // SAFETY: as for `text`.
    unsafe { std::slice::from_raw_parts(ptr, len) }
}

unsafe fn handle<'a, T>(ptr: *mut T) -> R<&'a mut T> {
    // SAFETY: the pointer came from `Box::into_raw` in this library and .NET has not freed it.
    unsafe { ptr.as_mut() }.ok_or_else(|| bad("the object has been disposed"))
}

unsafe fn put<T>(out: *mut T, value: T) -> R<()> {
    if out.is_null() {
        return Err(bad("output pointer is null"));
    }
    // SAFETY: `out` points to space for one T owned by the caller.
    unsafe { out.write(value) };
    Ok(())
}

unsafe fn free<T>(ptr: *mut T) {
    if !ptr.is_null() {
        // SAFETY: the pointer came from `Box::into_raw` and is freed once (the C# SafeHandle sees to it).
        drop(unsafe { Box::from_raw(ptr) });
    }
}

// ---------------------------------------------------------------------------------------------------
// Blobs: bytes made here, copied out by .NET, then freed.

/// A byte buffer handed to .NET: a saved workbook, or a list of names encoded as
/// `[u32 count] ([u32 len][utf-8])…` and similar simple records.
pub struct Blob(Vec<u8>);

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_blob_data(blob: *const Blob, len: *mut usize) -> *const u8 {
    // SAFETY: a blob made by this library and not yet freed.
    match unsafe { blob.as_ref() } {
        Some(b) => {
            if !len.is_null() {
                unsafe { len.write(b.0.len()) };
            }
            b.0.as_ptr()
        }
        None => std::ptr::null(),
    }
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_blob_free(blob: *mut Blob) {
    unsafe { free(blob) }
}

/// Builds the simple records blobs carry.
#[derive(Default)]
struct Enc(Vec<u8>);

impl Enc {
    fn u32(&mut self, v: u32) -> &mut Self {
        self.0.extend_from_slice(&v.to_le_bytes());
        self
    }
    fn i32(&mut self, v: i32) -> &mut Self {
        self.0.extend_from_slice(&v.to_le_bytes());
        self
    }
    fn str(&mut self, s: &str) -> &mut Self {
        self.u32(s.len() as u32);
        self.0.extend_from_slice(s.as_bytes());
        self
    }
    fn area(&mut self, a: Area) -> &mut Self {
        self.u32(a.first_row).u32(u32::from(a.first_col)).u32(a.last_row).u32(u32::from(a.last_col))
    }
    fn into_blob(self, out: *mut *mut Blob) -> R<()> {
        unsafe { put(out, Box::into_raw(Box::new(Blob(self.0)))) }
    }
}

// ---------------------------------------------------------------------------------------------------
// Cells as they cross the boundary

/// The kind of a cell, the same numbers as the C# `CellKind`.
mod kind {
    pub const EMPTY: u8 = 0;
    pub const NUMBER: u8 = 1;
    pub const TEXT: u8 = 2;
    pub const BOOL: u8 = 3;
    pub const DATE: u8 = 4;
    pub const ERROR: u8 = 5;
    // Writing only: the C# side knows whether a date has a time, and picks a default format by it.
    pub const DATE_TIME: u8 = 6;
    pub const TIME: u8 = 7;
}

/// A cell value as a kind and a number: the number itself, a date's serial, 1/0 for TRUE/FALSE, the
/// error's code (`CellError as u8`). Text is handled by the caller.
fn split(v: &Value<'_>) -> (u8, f64) {
    match v {
        Value::Empty => (kind::EMPTY, 0.0),
        Value::Number(n) => (kind::NUMBER, *n),
        Value::Text(_) => (kind::TEXT, 0.0),
        Value::Bool(b) => (kind::BOOL, f64::from(u8::from(*b))),
        Value::Date(n) => (kind::DATE, *n),
        Value::Error(e) => (kind::ERROR, f64::from(*e as u8)),
    }
}

fn cell_error(code: f64) -> R<excel::CellError> {
    // The C# enum mirrors the Rust one, so the code is its position.
    const ALL: [excel::CellError; 17] = [
        excel::CellError::Null,
        excel::CellError::Div0,
        excel::CellError::Value,
        excel::CellError::Ref,
        excel::CellError::Name,
        excel::CellError::Num,
        excel::CellError::NotAvailable,
        excel::CellError::GettingData,
        excel::CellError::Spill,
        excel::CellError::Calc,
        excel::CellError::Field,
        excel::CellError::Blocked,
        excel::CellError::Connect,
        excel::CellError::Busy,
        excel::CellError::Unknown,
        excel::CellError::External,
        excel::CellError::Python,
    ];
    ALL.get(code as usize).copied().ok_or_else(|| bad(format!("{code} is not a cell error code")))
}

/// Text collected for .NET: UTF-8 bytes and where each string ends. Strings the workbook shares are
/// added once, however many cells hold them.
#[derive(Default)]
struct Strings {
    bytes: Vec<u8>,
    /// `ends[i]` is the end of string `i` in `bytes`; it starts where string `i - 1` ended.
    ends: Vec<u32>,
    /// Shared-string number → our index + 1 (0: not added yet).
    shared: Vec<u32>,
}

impl Strings {
    fn add(&mut self, s: &str) -> u32 {
        self.bytes.extend_from_slice(s.as_bytes());
        self.ends.push(self.bytes.len() as u32);
        (self.ends.len() - 1) as u32
    }

    fn add_shared(&mut self, id: u32, s: &str) -> u32 {
        let i = id as usize;
        if i >= self.shared.len() {
            self.shared.resize(i + 1, 0);
        }
        match self.shared[i] {
            0 => {
                let at = self.add(s);
                self.shared[i] = at + 1;
                at
            }
            n => n - 1,
        }
    }

    fn clear(&mut self) {
        self.bytes.clear();
        self.ends.clear();
    }
}

/// Where .NET finds collected text: valid until the next call on the same object.
#[repr(C)]
pub struct StringsOut {
    bytes: *const u8,
    bytes_len: usize,
    ends: *const u32,
    count: usize,
}

impl Strings {
    fn out(&self) -> StringsOut {
        StringsOut { bytes: self.bytes.as_ptr(), bytes_len: self.bytes.len(), ends: self.ends.as_ptr(), count: self.ends.len() }
    }
}

// ---------------------------------------------------------------------------------------------------
// Reading: workbooks

/// A workbook open for reading.
pub struct Book(Arc<excel::Workbook>);

fn open_book(path: Option<&str>, data: &[u8], password: Option<&str>) -> R<excel::Workbook> {
    Ok(match (path, password) {
        (Some(p), Some(pw)) => excel::Workbook::open_with_password(Path::new(p), pw)?,
        (Some(p), None) => excel::Workbook::open(Path::new(p))?,
        (None, Some(pw)) => excel::Workbook::from_bytes_with_password(data.to_vec(), pw)?,
        (None, None) => excel::Workbook::from_bytes(data.to_vec())?,
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_book_open(
    path: *const u8,
    path_len: usize,
    data: *const u8,
    data_len: usize,
    password: *const u8,
    password_len: usize,
    out: *mut *mut Book,
) -> i32 {
    guard(|| {
        let path = unsafe { text(path, path_len) }?;
        let password = unsafe { text(password, password_len) }?;
        let book = open_book(path, unsafe { bytes(data, data_len) }, password)?;
        unsafe { put(out, Box::into_raw(Box::new(Book(Arc::new(book))))) }
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_book_free(book: *mut Book) {
    unsafe { free(book) }
}

/// The workbook's summary: format, 1904 flag, then each sheet (name, visibility, kind) and each
/// defined name (name, formula, sheet or -1, hidden).
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_book_info(book: *mut Book, out: *mut *mut Blob) -> i32 {
    guard(|| {
        let b = &unsafe { handle(book) }?.0;
        let mut e = Enc::default();
        let format = match b.format() {
            FileFormat::Xlsx => 0,
            FileFormat::Xls => 1,
            FileFormat::Csv => 2,
            FileFormat::Xlsb => 3,
            FileFormat::Ods => 4,
            _ => 0,
        };
        e.u32(format).u32(u32::from(b.is_1904()));
        e.u32(b.sheets().len() as u32);
        for s in b.sheets() {
            let visible = match s.visibility {
                excel::Visibility::Visible => 0,
                excel::Visibility::Hidden => 1,
                _ => 2,
            };
            let kind = match s.kind {
                excel::SheetKind::Worksheet => 0,
                excel::SheetKind::Chart => 1,
                excel::SheetKind::Dialog => 2,
                excel::SheetKind::Macro => 3,
                _ => 4,
            };
            e.str(&s.name).u32(visible).u32(kind);
        }
        e.u32(b.defined_names().len() as u32);
        for n in b.defined_names() {
            e.str(&n.name).str(&n.formula).i32(n.sheet.map_or(-1, |s| s as i32)).u32(u32::from(n.hidden));
        }
        e.into_blob(out)
    })
}

fn put_tables(tables: &[excel::Table], out: *mut *mut Blob) -> R<()> {
    let mut e = Enc::default();
    e.u32(tables.len() as u32);
    for t in tables {
        e.str(&t.name).str(&t.sheet).area(t.area).u32(t.header_rows).u32(t.totals_rows);
        e.u32(t.columns.len() as u32);
        for c in &t.columns {
            e.str(&c.name);
        }
    }
    e.into_blob(out)
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_book_tables(book: *mut Book, out: *mut *mut Blob) -> i32 {
    guard(|| {
        let b = &unsafe { handle(book) }?.0;
        put_tables(&b.tables()?, out)
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_book_merged(book: *mut Book, sheet: *const u8, sheet_len: usize, out: *mut *mut Blob) -> i32 {
    guard(|| {
        let b = &unsafe { handle(book) }?.0;
        let areas = b.merged_cells(unsafe { need_text(sheet, sheet_len, "sheet name") }?)?;
        let mut e = Enc::default();
        e.u32(areas.len() as u32);
        for a in areas {
            e.area(a);
        }
        e.into_blob(out)
    })
}

// ---------------------------------------------------------------------------------------------------
// Reading: a whole sheet at once

/// A sheet (or table, or area) read into memory, waiting for .NET to copy its cells out.
pub struct Sheet {
    book: Arc<excel::Workbook>,
    /// The range borrows the workbook: kept as a self-referencing pair so the handle owns both.
    range: RangeCell,
    strings: Strings,
}

self_cell::self_cell!(
    struct RangeCell {
        owner: Arc<excel::Workbook>,
        #[covariant]
        dependent: RangeOf,
    }
);

type RangeOf<'a> = excel::Range<'a>;

/// The shape of a sheet read into memory: the rectangle .NET allocates arrays for.
#[repr(C)]
pub struct SheetShape {
    first_row: u32,
    first_col: u32,
    rows: u32,
    cols: u32,
}

/// Reads a sheet (by name) into memory, or a table (`table` = 1, `name` is the table's name).
/// `area`, if given, keeps to that rectangle (`"B2:F100"`). With `formulas` = 1 the formulas are kept
/// too, for [`excel_sheet_fill`]'s `formulas` array.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_sheet_read(
    book: *mut Book,
    name: *const u8,
    name_len: usize,
    area: *const u8,
    area_len: usize,
    table: i32,
    formulas: i32,
    out: *mut *mut Sheet,
    shape: *mut SheetShape,
) -> i32 {
    guard(|| {
        let b = Arc::clone(&unsafe { handle(book) }?.0);
        let name = unsafe { need_text(name, name_len, "sheet name") }?.to_string();
        let clip = unsafe { text(area, area_len) }?.map(Area::parse).transpose()?;
        let range = RangeCell::try_new(Arc::clone(&b), |wb| match (table != 0, clip, formulas != 0) {
            (true, _, _) => wb.table_range(&name).map(|(_, r)| r),
            (false, Some(a), _) => wb.range_in(&name, a),
            (false, None, true) => wb.range_with_formulas(&name),
            (false, None, false) => wb.range(&name),
        })?;
        let s = range.borrow_dependent().area().map_or(SheetShape { first_row: 0, first_col: 0, rows: 0, cols: 0 }, |a| SheetShape {
            first_row: a.first_row,
            first_col: u32::from(a.first_col),
            rows: a.height(),
            cols: u32::from(a.width()),
        });
        unsafe { put(shape, s) }?;
        unsafe { put(out, Box::into_raw(Box::new(Sheet { book: b, range, strings: Strings::default() }))) }
    })
}

/// Copies every cell of the sheet into arrays .NET allocated, `rows × cols` long, row by row:
/// `kinds` (a `CellKind` each) and `values` (the number, a date's serial, 1/0, an error's code, or
/// for text the string's index in [`excel_sheet_strings`]). `formulas`, if not null, gets each
/// cell's formula's string index, or -1. `date1904` is set when the workbook counts from 1904.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_sheet_fill(sheet: *mut Sheet, kinds: *mut u8, values: *mut f64, formulas: *mut i32, len: usize) -> i32 {
    guard(|| {
        let s = unsafe { handle(sheet) }?;
        let range = s.range.borrow_dependent();
        let Some(a) = range.area() else {
            return Ok(());
        };
        let (w, h) = (usize::from(a.width()), a.height() as usize);
        if len < w * h || kinds.is_null() || values.is_null() {
            return Err(bad("arrays too small for the sheet"));
        }
        // SAFETY: .NET allocated `len` elements in each array, pinned for the call.
        let kinds = unsafe { std::slice::from_raw_parts_mut(kinds, w * h) };
        let values = unsafe { std::slice::from_raw_parts_mut(values, w * h) };
        let mut formula_out = (!formulas.is_null()).then(|| unsafe { std::slice::from_raw_parts_mut(formulas, w * h) });
        let strings = &mut s.strings;
        strings.clear();
        let mut i = 0;
        for r in a.first_row..=a.last_row {
            for c in a.first_col..=a.last_col {
                let v = range.get(r, c);
                let (k, n) = split(&v);
                kinds[i] = k;
                values[i] = match v {
                    Value::Text(t) => f64::from(match range.string_id(r, c) {
                        Some(id) => strings.add_shared(id, t),
                        None => strings.add(t),
                    }),
                    _ => n,
                };
                if let Some(fo) = formula_out.as_mut() {
                    fo[i] = match range.formula(r, c) {
                        Some(f) => {
                            let shown = excel::formula::to_display(f);
                            let shown = if shown.starts_with('=') { shown } else { format!("={shown}") };
                            strings.add(&shown) as i32
                        }
                        None => -1,
                    };
                }
                i += 1;
            }
        }
        Ok(())
    })
}

/// The text the last [`excel_sheet_fill`] collected.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_sheet_strings(sheet: *mut Sheet, out: *mut StringsOut) -> i32 {
    guard(|| {
        let s = unsafe { handle(sheet) }?;
        unsafe { put(out, s.strings.out()) }
    })
}

/// Each style's number format code used by the sheet's date cells is not needed: dates come out as
/// serials and .NET turns them into `DateTime`. This returns the workbook's 1904 flag for that.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_sheet_is_1904(sheet: *mut Sheet) -> i32 {
    // SAFETY: a sheet made by this library.
    unsafe { sheet.as_ref() }.map_or(0, |s| i32::from(s.book.is_1904()))
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_sheet_free(sheet: *mut Sheet) {
    unsafe { free(sheet) }
}

// ---------------------------------------------------------------------------------------------------
// Reading: row by row

self_cell::self_cell!(
    struct RowsCell {
        owner: Arc<excel::Workbook>,
        #[not_covariant]
        dependent: RowsOf,
    }
);

type RowsOf<'a> = excel::Rows<'a>;

/// A sheet read a batch of rows at a time.
pub struct RowReader {
    rows: RowsCell,
    // The current batch, read by .NET straight from these vectors.
    row_index: Vec<u32>,
    /// Where each row's cells end in the cell arrays.
    row_end: Vec<u32>,
    cols: Vec<u16>,
    kinds: Vec<u8>,
    values: Vec<f64>,
    strings: Strings,
    done: bool,
}

/// One batch of rows, pointing into the reader: valid until the next call on it.
#[repr(C)]
pub struct RowBatch {
    rows: usize,
    row_index: *const u32,
    row_end: *const u32,
    cells: usize,
    cols: *const u16,
    kinds: *const u8,
    values: *const f64,
    strings: StringsOut,
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_rows_open(book: *mut Book, name: *const u8, name_len: usize, out: *mut *mut RowReader) -> i32 {
    guard(|| {
        let b = Arc::clone(&unsafe { handle(book) }?.0);
        let name = unsafe { need_text(name, name_len, "sheet name") }?;
        let rows = RowsCell::try_new(b, |wb| wb.rows(name))?;
        let reader = RowReader {
            rows,
            row_index: Vec::new(),
            row_end: Vec::new(),
            cols: Vec::new(),
            kinds: Vec::new(),
            values: Vec::new(),
            strings: Strings::default(),
            done: false,
        };
        unsafe { put(out, Box::into_raw(Box::new(reader))) }
    })
}

/// Reads rows until about `max_cells` cells are collected (always at least one row) and describes
/// them in `out`. A batch of zero rows means the sheet is finished. Text is not shared between
/// cells here: each text cell has its own string, in cell order, and its value is the string's index.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_rows_next(reader: *mut RowReader, max_cells: usize, out: *mut RowBatch) -> i32 {
    guard(|| {
        let r = unsafe { handle(reader) }?;
        r.row_index.clear();
        r.row_end.clear();
        r.cols.clear();
        r.kinds.clear();
        r.values.clear();
        r.strings.clear();
        let RowReader { rows, row_index, row_end, cols, kinds, values, strings, done } = r;
        while !*done && kinds.len() < max_cells.max(1) {
            let more = rows.with_dependent_mut(|_, rows| -> R<bool> {
                let Some(row) = rows.next_row()? else {
                    return Ok(false);
                };
                row_index.push(row.index);
                for cell in row.cells() {
                    let (k, n) = split(&cell.value);
                    if k == kind::EMPTY {
                        continue; // a formatted empty cell: nothing to give
                    }
                    cols.push(cell.col);
                    kinds.push(k);
                    values.push(match cell.value {
                        Value::Text(t) => f64::from(strings.add(t)),
                        _ => n,
                    });
                }
                row_end.push(kinds.len() as u32);
                Ok(true)
            })?;
            if !more {
                *done = true;
            }
        }
        let batch = RowBatch {
            rows: r.row_index.len(),
            row_index: r.row_index.as_ptr(),
            row_end: r.row_end.as_ptr(),
            cells: r.kinds.len(),
            cols: r.cols.as_ptr(),
            kinds: r.kinds.as_ptr(),
            values: r.values.as_ptr(),
            strings: r.strings.out(),
        };
        unsafe { put(out, batch) }
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_rows_free(reader: *mut RowReader) {
    unsafe { free(reader) }
}

// ---------------------------------------------------------------------------------------------------
// Writing

/// A workbook being written.
pub struct Writer {
    book: write::Workbook,
    sheets: Vec<SheetId>,
    formats: Vec<FormatId>,
    /// Formats given to dates written without one: date, date and time, time.
    date_formats: [Option<FormatId>; 3],
    saved: bool,
}

impl Writer {
    fn sheet(&mut self, i: u32) -> R<&mut write::Worksheet> {
        let id = *self.sheets.get(i as usize).ok_or_else(|| bad("no such sheet in this writer"))?;
        Ok(self.book.sheet(id))
    }

    fn format(&self, i: u32) -> R<Option<FormatId>> {
        if i == u32::MAX {
            return Ok(None);
        }
        self.formats.get(i as usize).copied().map(Some).ok_or_else(|| bad("that format belongs to a different writer"))
    }

    fn date_format(&mut self, kind: u8) -> FormatId {
        let (slot, code) = match kind {
            kind::DATE_TIME => (1, "yyyy-mm-dd hh:mm:ss"),
            kind::TIME => (2, "hh:mm:ss"),
            _ => (0, "yyyy-mm-dd"),
        };
        *self.date_formats[slot].get_or_insert_with(|| self.book.add_format(write::Format::new().num_format(code)))
    }

    fn check_open(&self) -> R<()> {
        if self.saved {
            return Err(bad("this writer has already been saved; make a new one"));
        }
        Ok(())
    }
}

#[unsafe(no_mangle)]
pub extern "C" fn excel_writer_new() -> *mut Writer {
    Box::into_raw(Box::new(Writer {
        book: write::Workbook::new(),
        sheets: Vec::new(),
        formats: Vec::new(),
        date_formats: [None; 3],
        saved: false,
    }))
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_free(w: *mut Writer) {
    unsafe { free(w) }
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_add_sheet(w: *mut Writer, name: *const u8, name_len: usize, out: *mut u32) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let id = w.book.add_sheet(unsafe { need_text(name, name_len, "sheet name") }?)?;
        w.sheets.push(id);
        unsafe { put(out, (w.sheets.len() - 1) as u32) }
    })
}

/// A cell format as .NET describes it. Text fields are UTF-8 (null for none); colours are
/// `0xRRGGBB` or -1; choices are small numbers or -1 for none.
#[repr(C)]
pub struct FormatSpec {
    /// 1 bold, 2 italic, 4 underline, 8 strikeout, 16 wrap.
    flags: u32,
    font: *const u8,
    font_len: usize,
    font_size: f64,
    font_color: i32,
    fill: i32,
    num_format: *const u8,
    num_format_len: usize,
    /// left, center, right, fill, justify, center across.
    align: i32,
    /// top, center, bottom.
    valign: i32,
    indent: i32,
    /// thin, medium, thick, dashed, dotted, double, hair — for all four sides, then each side.
    border: i32,
    border_top: i32,
    border_bottom: i32,
    border_left: i32,
    border_right: i32,
    border_color: i32,
}

fn border_style(i: i32) -> R<Option<write::BorderStyle>> {
    Ok(Some(match i {
        -1 => return Ok(None),
        0 => write::BorderStyle::Thin,
        1 => write::BorderStyle::Medium,
        2 => write::BorderStyle::Thick,
        3 => write::BorderStyle::Dashed,
        4 => write::BorderStyle::Dotted,
        5 => write::BorderStyle::Double,
        6 => write::BorderStyle::Hair,
        _ => return Err(bad("unknown border style")),
    }))
}

fn color(c: i32) -> Option<write::Color> {
    (c >= 0).then(|| write::Color::rgb(c as u32))
}

unsafe fn build_format(s: &FormatSpec) -> R<write::Format> {
    let mut f = write::Format::new();
    if s.flags & 1 != 0 {
        f = f.bold();
    }
    if s.flags & 2 != 0 {
        f = f.italic();
    }
    if s.flags & 4 != 0 {
        f = f.underline();
    }
    if s.flags & 8 != 0 {
        f = f.strikeout();
    }
    if s.flags & 16 != 0 {
        f = f.wrap();
    }
    if let Some(name) = unsafe { text(s.font, s.font_len) }? {
        f = f.font(name);
    }
    if s.font_size.is_finite() && s.font_size > 0.0 {
        f = f.font_size(s.font_size);
    }
    if let Some(c) = color(s.font_color) {
        f = f.font_color(c);
    }
    if let Some(c) = color(s.fill) {
        f = f.fill(c);
    }
    if let Some(code) = unsafe { text(s.num_format, s.num_format_len) }? {
        f = f.num_format(code);
    }
    match s.align {
        -1 => {}
        0 => f = f.align(write::Align::Left),
        1 => f = f.align(write::Align::Center),
        2 => f = f.align(write::Align::Right),
        3 => f = f.align(write::Align::Fill),
        4 => f = f.align(write::Align::Justify),
        5 => f = f.align(write::Align::CenterAcross),
        _ => return Err(bad("unknown alignment")),
    }
    match s.valign {
        -1 => {}
        0 => f = f.valign(write::VAlign::Top),
        1 => f = f.valign(write::VAlign::Center),
        2 => f = f.valign(write::VAlign::Bottom),
        _ => return Err(bad("unknown vertical alignment")),
    }
    if s.indent >= 0 {
        f = f.indent(s.indent.min(255) as u8);
    }
    let bc = color(s.border_color);
    if let Some(b) = border_style(s.border)? {
        f = f.border(b, bc);
    }
    if let Some(b) = border_style(s.border_top)? {
        f = f.border_top(b, bc);
    }
    if let Some(b) = border_style(s.border_bottom)? {
        f = f.border_bottom(b, bc);
    }
    if let Some(b) = border_style(s.border_left)? {
        f = f.border_left(b, bc);
    }
    if let Some(b) = border_style(s.border_right)? {
        f = f.border_right(b, bc);
    }
    Ok(f)
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_add_format(w: *mut Writer, spec: *const FormatSpec, out: *mut u32) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        // SAFETY: a FormatSpec laid out by the C# side for this call.
        let spec = unsafe { spec.as_ref() }.ok_or_else(|| bad("format is missing"))?;
        let f = unsafe { build_format(spec) }?;
        let id = w.book.add_format(f);
        w.formats.push(id);
        unsafe { put(out, (w.formats.len() - 1) as u32) }
    })
}

/// Writes a batch of cells to a sheet. Every array has `count` entries except `text_ends`, which has
/// one per text cell, in order: the end of that cell's text in `text`. `formats` holds a format
/// number from [`excel_writer_add_format`] or `u32::MAX` for none.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_write_cells(
    w: *mut Writer,
    sheet: u32,
    count: usize,
    rows: *const u32,
    cols: *const u16,
    kinds: *const u8,
    values: *const f64,
    formats: *const u32,
    text: *const u8,
    text_len: usize,
    text_ends: *const u32,
    text_count: usize,
) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        if count == 0 {
            return Ok(());
        }
        if rows.is_null() || cols.is_null() || kinds.is_null() || values.is_null() || formats.is_null() {
            return Err(bad("cell arrays are missing"));
        }
        // SAFETY: .NET passes `count` entries in each array, pinned for the call.
        let (rows, cols, kinds, values, formats) = unsafe {
            (
                std::slice::from_raw_parts(rows, count),
                std::slice::from_raw_parts(cols, count),
                std::slice::from_raw_parts(kinds, count),
                std::slice::from_raw_parts(values, count),
                std::slice::from_raw_parts(formats, count),
            )
        };
        let all_text = unsafe { bytes(text, text_len) };
        let ends = if text_count == 0 { &[][..] } else { unsafe { std::slice::from_raw_parts(text_ends, text_count) } };
        // Formats are checked once per batch for the common case of one format (or none) throughout.
        let mut format_cache: (u32, Option<FormatId>) = (u32::MAX, None);
        let mut next_text = 0usize;
        let mut text_start = 0usize;
        let id = *w.sheets.get(sheet as usize).ok_or_else(|| bad("no such sheet in this writer"))?;
        for i in 0..count {
            let k = kinds[i];
            let mut format = if formats[i] == format_cache.0 {
                format_cache.1
            } else {
                let f = w.format(formats[i])?;
                format_cache = (formats[i], f);
                f
            };
            let value = match k {
                kind::EMPTY => write::CellValue::Blank,
                kind::NUMBER => write::CellValue::Number(values[i]),
                kind::BOOL => write::CellValue::Bool(values[i] != 0.0),
                kind::ERROR => write::CellValue::Error(cell_error(values[i])?),
                kind::DATE | kind::DATE_TIME | kind::TIME => {
                    if format.is_none() {
                        format = Some(w.date_format(k));
                    }
                    write::CellValue::Date(values[i])
                }
                kind::TEXT => {
                    let end = *ends.get(next_text).ok_or_else(|| bad("more text cells than text"))? as usize;
                    next_text += 1;
                    let slice = all_text.get(text_start..end).ok_or_else(|| bad("text out of range"))?;
                    text_start = end;
                    write::CellValue::Text(std::str::from_utf8(slice).map_err(|_| bad("text is not valid UTF-8"))?)
                }
                _ => return Err(bad("unknown cell kind")),
            };
            w.book.sheet(id).write(rows[i], cols[i], value, format)?;
        }
        Ok(())
    })
}

/// Writes a formula. `kind`/`value`/`text` give its cached result (kind 0 for none); `dynamic` = 1
/// writes it as a dynamic array that spills.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_formula(
    w: *mut Writer,
    sheet: u32,
    row: u32,
    col: u16,
    formula: *const u8,
    formula_len: usize,
    format: u32,
    dynamic: i32,
    kind: u8,
    value: f64,
    text_ptr: *const u8,
    text_len: usize,
) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let f = unsafe { need_text(formula, formula_len, "formula") }?;
        let format = w.format(format)?;
        let cached_text = unsafe { text(text_ptr, text_len) }?.unwrap_or("");
        let cached = match kind {
            kind::NUMBER => write::CellValue::Number(value),
            kind::TEXT => write::CellValue::Text(cached_text),
            kind::BOOL => write::CellValue::Bool(value != 0.0),
            kind::ERROR => write::CellValue::Error(cell_error(value)?),
            kind::DATE | kind::DATE_TIME | kind::TIME => write::CellValue::Date(value),
            _ => write::CellValue::Blank,
        };
        let sheet = w.sheet(sheet)?;
        if dynamic != 0 {
            sheet.dynamic_formula(row, col, f, format)?;
        } else {
            sheet.formula(row, col, f, format, cached)?;
        }
        Ok(())
    })
}

/// Sheet settings that take numbers only. `what` picks one:
/// 0 column width (`a`..=`b` columns, `x` width), 1 row height (`a` row, `x` points),
/// 2 freeze panes (`a` row, `b` col), 3 zoom (`a` percent), 4 tab colour (`a` = 0xRRGGBB),
/// 5 hide the sheet, 6 hide gridlines, 7 hide columns `a..=b`, 8 hide row `a`,
/// 9 column format (`a..=b` columns, `c` format), 10 make this the active sheet, 11 protect.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_sheet_set(w: *mut Writer, sheet: u32, what: i32, a: u32, b: u32, c: u32, x: f64) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let col = |v: u32| u16::try_from(v).map_err(|_| bad("column out of range"));
        match what {
            0 => {
                let (first, last) = (col(a)?, col(b)?);
                w.sheet(sheet)?.set_column_width(first, last, x);
            }
            1 => {
                w.sheet(sheet)?.set_row_height(a, x);
            }
            2 => {
                let c = col(b)?;
                w.sheet(sheet)?.freeze_panes(a, c);
            }
            3 => {
                w.sheet(sheet)?.set_zoom(u16::try_from(a).unwrap_or(400));
            }
            4 => {
                w.sheet(sheet)?.set_tab_color(write::Color::rgb(a));
            }
            5 => {
                w.sheet(sheet)?.hide();
            }
            6 => {
                w.sheet(sheet)?.hide_gridlines();
            }
            7 => {
                let (first, last) = (col(a)?, col(b)?);
                w.sheet(sheet)?.hide_columns(first, last);
            }
            8 => {
                w.sheet(sheet)?.hide_row(a);
            }
            9 => {
                let (first, last) = (col(a)?, col(b)?);
                let f = w.format(c)?.ok_or_else(|| bad("a column format is needed"))?;
                w.sheet(sheet)?.set_column_format(first, last, f);
            }
            10 => {
                let id = *w.sheets.get(sheet as usize).ok_or_else(|| bad("no such sheet in this writer"))?;
                w.book.set_active(id);
            }
            11 => {
                w.sheet(sheet)?.protect();
            }
            _ => return Err(bad("unknown sheet setting")),
        }
        Ok(())
    })
}

/// Sheet settings that take an area such as `"A1:C3"`: 0 merge, 1 autofilter.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_sheet_area(w: *mut Writer, sheet: u32, what: i32, area: *const u8, area_len: usize) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let a = Area::parse(unsafe { need_text(area, area_len, "area") }?)?;
        let s = w.sheet(sheet)?;
        match what {
            0 => {
                s.merge(a);
            }
            1 => {
                s.autofilter(a);
            }
            _ => return Err(bad("unknown area setting")),
        }
        Ok(())
    })
}

/// Adds a table. `columns` is `[u32 count]` then per column `[str heading][str formula or empty]
/// [u32 format or u32::MAX]`; `style` may be null; `filter` 0 hides the filter buttons.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_add_table(
    w: *mut Writer,
    sheet: u32,
    area: *const u8,
    area_len: usize,
    name: *const u8,
    name_len: usize,
    columns: *const u8,
    columns_len: usize,
    style: *const u8,
    style_len: usize,
    filter: i32,
) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let a = Area::parse(unsafe { need_text(area, area_len, "area") }?)?;
        let name = unsafe { need_text(name, name_len, "table name") }?;
        let mut d = Dec(unsafe { bytes(columns, columns_len) });
        let n = d.u32()?;
        let mut cols = Vec::with_capacity(n as usize);
        for _ in 0..n {
            let heading = d.str()?;
            let formula = d.str()?;
            let format = d.u32()?;
            let mut col = write::TableColumn::new(heading);
            if !formula.is_empty() {
                col = col.formula(formula);
            }
            if let Some(f) = w.format(format)? {
                col = col.format(f);
            }
            cols.push(col);
        }
        let mut table = write::Table::new(name, a, cols);
        if let Some(s) = unsafe { text(style, style_len) }? {
            table = table.style(s);
        }
        if filter == 0 {
            table = table.without_filter();
        }
        w.sheet(sheet)?.add_table(table)?;
        Ok(())
    })
}

/// Reads the records .NET encodes (the mirror of [`Enc`]).
struct Dec<'a>(&'a [u8]);

impl<'a> Dec<'a> {
    fn u32(&mut self) -> R<u32> {
        let (head, rest) = self.0.split_first_chunk::<4>().ok_or_else(|| bad("record cut short"))?;
        self.0 = rest;
        Ok(u32::from_le_bytes(*head))
    }
    fn f64(&mut self) -> R<f64> {
        let (head, rest) = self.0.split_first_chunk::<8>().ok_or_else(|| bad("record cut short"))?;
        self.0 = rest;
        Ok(f64::from_le_bytes(*head))
    }
    fn u8(&mut self) -> R<u8> {
        let (&b, rest) = self.0.split_first().ok_or_else(|| bad("record cut short"))?;
        self.0 = rest;
        Ok(b)
    }
    fn str(&mut self) -> R<&'a str> {
        let n = self.u32()? as usize;
        if self.0.len() < n {
            return Err(bad("record cut short"));
        }
        let (s, rest) = self.0.split_at(n);
        self.0 = rest;
        std::str::from_utf8(s).map_err(|_| bad("text is not valid UTF-8"))
    }
}

/// Workbook settings: 0 define a name (`a` = name, `b` = refers to), 1 title, 2 author, 3 company.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_book_set(w: *mut Writer, what: i32, a: *const u8, a_len: usize, b: *const u8, b_len: usize) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        w.check_open()?;
        let a = unsafe { need_text(a, a_len, "text") }?;
        match what {
            0 => {
                let b = unsafe { need_text(b, b_len, "what the name refers to") }?;
                w.book.define_name(a, b);
            }
            1 => {
                w.book.set_title(a);
            }
            2 => {
                w.book.set_author(a);
            }
            3 => {
                w.book.set_company(a);
            }
            _ => return Err(bad("unknown workbook setting")),
        }
        Ok(())
    })
}

fn file_format(i: i32) -> R<FileFormat> {
    Ok(match i {
        0 => FileFormat::Xlsx,
        1 => FileFormat::Xls,
        2 => FileFormat::Csv,
        4 => FileFormat::Ods,
        _ => return Err(bad("cannot write that format: use xlsx, xls, ods or csv")),
    })
}

fn finish(w: &mut Writer, format: i32, password: Option<&str>) -> R<Vec<u8>> {
    w.check_open()?;
    let format = file_format(format)?;
    let bytes = match (format, password) {
        (FileFormat::Xlsx, Some(p)) => w.book.to_bytes_with_password(p)?,
        (_, Some(_)) => return Err(bad("only .xlsx files can be saved with a password")),
        (f, None) => w.book.to_bytes_as(f)?,
    };
    w.saved = true;
    Ok(bytes)
}

/// Saves to a file (`path`) or, with a null path, into a blob (`out`). `format`: 0 xlsx, 1 xls,
/// 2 csv, 4 ods.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_writer_save(
    w: *mut Writer,
    path: *const u8,
    path_len: usize,
    format: i32,
    password: *const u8,
    password_len: usize,
    out: *mut *mut Blob,
) -> i32 {
    guard(|| {
        let w = unsafe { handle(w) }?;
        let password = unsafe { text(password, password_len) }?;
        let path = unsafe { text(path, path_len) }?;
        let bytes = finish(w, format, password)?;
        match path {
            Some(p) => std::fs::write(p, bytes)?,
            None => unsafe { put(out, Box::into_raw(Box::new(Blob(bytes)))) }?,
        }
        Ok(())
    })
}

// ---------------------------------------------------------------------------------------------------
// Editing in place

pub struct Editor(excel::Editor);

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_open(
    path: *const u8,
    path_len: usize,
    data: *const u8,
    data_len: usize,
    password: *const u8,
    password_len: usize,
    out: *mut *mut Editor,
) -> i32 {
    guard(|| {
        let path = unsafe { text(path, path_len) }?;
        let password = unsafe { text(password, password_len) }?;
        let data = unsafe { bytes(data, data_len) };
        let e = match (path, password) {
            (Some(p), Some(pw)) => excel::Editor::open_with_password(Path::new(p), pw)?,
            (Some(p), None) => excel::Editor::open(Path::new(p))?,
            (None, Some(pw)) => excel::Editor::from_bytes_with_password(data.to_vec(), pw)?,
            (None, None) => excel::Editor::from_bytes(data.to_vec())?,
        };
        unsafe { put(out, Box::into_raw(Box::new(Editor(e)))) }
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_free(e: *mut Editor) {
    unsafe { free(e) }
}

fn new_value(kind: u8, value: f64, text: &str) -> R<excel::NewValue> {
    use excel::NewValue;
    Ok(match kind {
        kind::EMPTY => NewValue::Blank,
        kind::NUMBER => NewValue::Number(value),
        kind::TEXT => NewValue::Text(text.to_string()),
        kind::BOOL => NewValue::Bool(value != 0.0),
        kind::DATE | kind::DATE_TIME | kind::TIME => NewValue::Date(value),
        // Kind 8 from .NET: a formula, its text in `text`.
        8 => NewValue::Formula(text.to_string()),
        _ => return Err(bad("the editor cannot write that kind of value")),
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_set_cell(
    e: *mut Editor,
    sheet: *const u8,
    sheet_len: usize,
    row: u32,
    col: u16,
    kind: u8,
    value: f64,
    text_ptr: *const u8,
    text_len: usize,
) -> i32 {
    guard(|| {
        let e = unsafe { handle(e) }?;
        let sheet = unsafe { need_text(sheet, sheet_len, "sheet name") }?;
        let t = unsafe { text(text_ptr, text_len) }?.unwrap_or("");
        e.0.set_cell(sheet, row, col, new_value(kind, value, t)?)?;
        Ok(())
    })
}

/// Appends rows to a table. `rows` is `[u32 row count]`, then per row `[u32 cell count]` and per
/// cell `[str heading][u8 kind][f64 value][str text]`.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_append(e: *mut Editor, table: *const u8, table_len: usize, rows: *const u8, rows_len: usize) -> i32 {
    guard(|| {
        let e = unsafe { handle(e) }?;
        let table = unsafe { need_text(table, table_len, "table name") }?;
        let mut d = Dec(unsafe { bytes(rows, rows_len) });
        for _ in 0..d.u32()? {
            let mut add = excel::TableAppend::new();
            for _ in 0..d.u32()? {
                let heading = d.str()?;
                let kind = d.u8()?;
                let value = d.f64()?;
                let text = d.str()?;
                add = add.set(heading, new_value(kind, value, text)?);
            }
            e.0.append(table, add)?;
        }
        Ok(())
    })
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_tables(e: *mut Editor, out: *mut *mut Blob) -> i32 {
    guard(|| {
        let e = unsafe { handle(e) }?;
        put_tables(&e.0.tables()?, out)
    })
}

/// 1 if the workbook was opened with a password (and will be locked with it again on saving).
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_has_password(e: *mut Editor) -> i32 {
    // SAFETY: an editor made by this library.
    unsafe { e.as_ref() }.map_or(0, |e| i32::from(e.0.has_password()))
}

#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_remove_password(e: *mut Editor) -> i32 {
    guard(|| {
        unsafe { handle(e) }?.0.remove_password();
        Ok(())
    })
}

/// Saves to a file, or with a null path into a blob. A `password` locks the saved file with it.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn excel_editor_save(
    e: *mut Editor,
    path: *const u8,
    path_len: usize,
    password: *const u8,
    password_len: usize,
    out: *mut *mut Blob,
) -> i32 {
    guard(|| {
        let e = unsafe { handle(e) }?;
        let path = unsafe { text(path, path_len) }?;
        let password = unsafe { text(password, password_len) }?;
        let bytes = match password {
            Some(p) => e.0.to_bytes_with_password(p)?,
            None => e.0.to_bytes()?,
        };
        match path {
            Some(p) => std::fs::write(p, bytes)?,
            None => unsafe { put(out, Box::into_raw(Box::new(Blob(bytes)))) }?,
        }
        Ok(())
    })
}

/// The library's version, for checking the native file matches the managed one.
#[unsafe(no_mangle)]
pub extern "C" fn excel_native_version() -> u32 {
    // 0.1.0 → 100: major * 10000 + minor * 100 + patch.
    let v = |s: &str| s.parse::<u32>().unwrap_or(0);
    v(env!("CARGO_PKG_VERSION_MAJOR")) * 10_000 + v(env!("CARGO_PKG_VERSION_MINOR")) * 100 + v(env!("CARGO_PKG_VERSION_PATCH"))
}
