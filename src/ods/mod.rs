//! OpenDocument spreadsheets (`.ods`, and the flat `.fods` XML form).
//!
//! Reading works like the XML Spreadsheet 2003 reader: the whole file is read when the workbook is
//! opened, into the same row buffers an `.xls` uses, and handed out through the same
//! [`Rows`](crate::Rows) and [`Range`](crate::Range). Writing is in [`write`].

pub(crate) mod formula;
pub(crate) mod numfmt;
pub(crate) mod write;

use std::collections::{HashMap, HashSet};
use std::io::Read;

use crate::cell::{Area, MAX_COL, MAX_ROW};
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::package::{DefinedName, SheetInfo, SheetKind, Visibility};
use crate::read::{RawCell, SharedStrings, Slot, Styles};
use crate::xls::{XlsBook, XlsRow, XlsSheets};
use crate::xml::{Event, Reader, Tag, local};
use crate::zip::Archive;

pub(crate) const MIMETYPE: &str = "application/vnd.oasis.opendocument.spreadsheet";

/// What opening an `.ods` gives the [`Workbook`](crate::Workbook).
pub(crate) struct OdsBook {
    pub book: XlsBook,
    pub names: Vec<DefinedName>,
}

/// Cells a file may repeat (`number-columns-repeated` and `number-rows-repeated` on cells that hold
/// something) beyond the ones it lists, in the whole workbook. A real sheet repeats a handful of
/// formatted cells; a crafted one can ask for billions.
const REPEAT_BUDGET: usize = 4_000_000;

/// The most text one cell may hold, in bytes (Excel's own limit is 32,767 characters).
const MAX_CELL_TEXT: usize = 1 << 20;

fn bad(why: impl std::fmt::Display) -> Error {
    Error::Unsupported(format!("not a readable OpenDocument spreadsheet: {why}"))
}

/// Looks at a zip package and says whether it is an `.ods`. An OpenDocument file of another kind (text,
/// presentation) is an error that says so; any other package is not one.
pub(crate) fn is_package(archive: &Archive) -> Result<bool> {
    let Some(entry) = archive.entry("mimetype") else { return Ok(false) };
    let bytes = archive.read_entry(entry)?;
    let kind = String::from_utf8_lossy(&bytes);
    let kind = kind.trim();
    if kind.starts_with(MIMETYPE) {
        return Ok(true);
    }
    if kind.starts_with("application/vnd.oasis.opendocument.") {
        return Err(Error::Unsupported(format!("this is an OpenDocument file, but not a spreadsheet ({kind})")));
    }
    Ok(false)
}

/// True when the bytes are a flat OpenDocument spreadsheet (`.fods`): one XML file.
pub(crate) fn is_flat(bytes: &[u8]) -> bool {
    let start = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    let start = &start[start.iter().position(|b| !b.is_ascii_whitespace()).unwrap_or(start.len())..];
    if !(start.starts_with(b"<?xml") || start.starts_with(b"<office:document")) {
        return false;
    }
    let head = &start[..start.len().min(8192)];
    memchr::memmem::find(head, b"<office:document").is_some() && memchr::memmem::find(head, MIMETYPE.as_bytes()).is_some()
}

/// Reads an `.ods` package.
pub(crate) fn read_package(archive: &Archive) -> Result<OdsBook> {
    let mut parser = Parser::new();
    // Named styles first, then the document, whose cells refer to them.
    if archive.contains("styles.xml") {
        parser.document(&archive.read_xml("styles.xml")?)?;
    }
    parser.content(archive)?;
    parser.finish()
}

/// Reads a flat `.fods` file.
pub(crate) fn read_flat(bytes: &[u8]) -> Result<OdsBook> {
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    let mut parser = Parser::new();
    parser.document(bytes)?;
    parser.finish()
}

/// The sheet being read.
struct SheetState {
    rows: Vec<XlsRow>,
    merges: Vec<Area>,
    /// The default cell style of the columns, by name, as runs: each run starts at its column and lasts
    /// until the next (files repeat one column definition thousands of times).
    columns: Vec<(u32, Option<String>)>,
    /// The column the next `table-column` starts at.
    next_col: u32,
    /// The row the next `table-row` starts at.
    row: u32,
}

/// The row being read.
struct RowState {
    repeat: u32,
    style: Option<String>,
    cells: Vec<RawCell>,
    col: u32,
}

/// Where reading a document has got to, kept between the pieces of a document read in pieces.
#[derive(Default)]
struct Place {
    style: Option<(String, String)>,
    data_style: Option<(String, numfmt::Builder)>,
    sheet: Option<SheetState>,
    row: Option<RowState>,
    in_p: u32,
}

/// Where the last `</table-row>` end tag (any prefix) in `buf` finishes, if there is one.
fn last_row_end(buf: &[u8]) -> Option<usize> {
    let mut end = buf.len();
    while let Some(at) = memchr::memmem::rfind(&buf[..end], b"table-row>") {
        // Back over a prefix such as `table:` to the `</` that must come before it.
        let mut k = at;
        if k > 0 && buf[k - 1] == b':' {
            k -= 1;
            while k > 0 && (buf[k - 1].is_ascii_alphanumeric() || matches!(buf[k - 1], b'_' | b'-' | b'.')) {
                k -= 1;
            }
        }
        if k >= 2 && &buf[k - 2..k] == b"</" {
            return Some(at + b"table-row>".len());
        }
        end = at;
    }
    None
}

/// The default style name of a column, from the sheet's runs of column definitions.
fn column_style(sheet: &SheetState, col: u32) -> Option<&str> {
    if col >= sheet.next_col {
        return None;
    }
    let i = sheet.columns.partition_point(|(first, _)| *first <= col);
    sheet.columns.get(i.checked_sub(1)?).and_then(|(_, s)| s.as_deref())
}

/// The cell being read. Attribute values are borrowed raw (still escaped) from the document, so a
/// cell costs no allocation until its text or formula is kept.
#[derive(Default)]
struct CellState<'a> {
    covered: bool,
    repeat: u32,
    value_type: Option<&'a [u8]>,
    value: Option<&'a [u8]>,
    date_value: Option<&'a [u8]>,
    time_value: Option<&'a [u8]>,
    boolean_value: Option<&'a [u8]>,
    string_value: Option<&'a [u8]>,
    error: bool,
    formula: Option<&'a [u8]>,
    style: Option<&'a [u8]>,
    span_cols: u32,
    span_rows: u32,
    text: String,
    paragraphs: u32,
    last_space: bool,
}

struct Parser {
    // Number formats and cell styles.
    data_styles: HashMap<String, String>,
    cell_styles: HashMap<String, (Option<String>, Option<String>)>,
    hidden_table_styles: HashSet<String>,
    xf_by_style: HashMap<String, u32>,
    xf_by_code: HashMap<String, u32>,
    custom: HashMap<u32, String>,
    xf_formats: Vec<u32>,
    // What the document holds.
    sheets: Vec<SheetInfo>,
    data: XlsSheets,
    names: Vec<DefinedName>,
    date1904: bool,
    budget: usize,
    /// The last cell style looked up, and what it gave.
    last_style: (String, u32),
}

fn attr(t: &Tag<'_>, name: &[u8]) -> Option<String> {
    t.attr_str(name).map(|s| s.into_owned())
}

fn count(t: &Tag<'_>, name: &[u8]) -> u32 {
    t.attr(name).map_or(1, count_of)
}

/// A repeat or span count: at least 1, and 1 when it is not a number.
fn count_of(raw: &[u8]) -> u32 {
    std::str::from_utf8(raw).ok().and_then(|v| v.trim().parse::<u64>().ok()).map_or(1, |n| n.clamp(1, 1 << 31) as u32)
}

/// Reads a `table-cell` in one pass over its attributes. Where an attribute appears twice (a
/// `calcext:` copy beside the `office:` one), the first is kept.
fn cell_state<'a>(t: &Tag<'a>, covered: bool) -> CellState<'a> {
    let mut c = CellState { covered, repeat: 1, span_cols: 1, span_rows: 1, last_space: true, ..CellState::default() };
    for (k, v) in t.attrs() {
        let slot = match local(k) {
            b"value-type" => {
                if v == b"error" && k.starts_with(b"calcext") {
                    c.error = true;
                }
                &mut c.value_type
            }
            b"value" => &mut c.value,
            b"date-value" => &mut c.date_value,
            b"time-value" => &mut c.time_value,
            b"boolean-value" => &mut c.boolean_value,
            b"string-value" => &mut c.string_value,
            b"formula" => &mut c.formula,
            b"style-name" => &mut c.style,
            b"number-columns-repeated" => {
                c.repeat = count_of(v);
                continue;
            }
            b"number-columns-spanned" => {
                c.span_cols = count_of(v);
                continue;
            }
            b"number-rows-spanned" => {
                c.span_rows = count_of(v);
                continue;
            }
            _ => continue,
        };
        slot.get_or_insert(v);
    }
    c
}

/// A duration such as `PT12H30M00S` or `P1DT6H`, as days.
fn parse_duration(text: &str) -> Option<f64> {
    let rest = text.trim().strip_prefix('P')?;
    let (date, time) = match rest.split_once('T') {
        Some((d, t)) => (d, t),
        None => (rest, ""),
    };
    let mut seconds = 0.0;
    let mut number = String::new();
    for c in date.chars() {
        match c {
            '0'..='9' | '.' => {
                number.push(c);
                continue;
            }
            'D' => seconds += number.parse::<f64>().ok()? * 86_400.0,
            _ => return None,
        }
        number.clear();
    }
    number.clear();
    for c in time.chars() {
        match c {
            '0'..='9' | '.' => number.push(c),
            'H' => seconds += number.parse::<f64>().ok()? * 3_600.0,
            'M' => seconds += number.parse::<f64>().ok()? * 60.0,
            'S' => seconds += number.parse::<f64>().ok()?,
            _ => return None,
        }
        if !c.is_ascii_digit() && c != '.' {
            number.clear();
        }
    }
    Some(seconds / 86_400.0)
}

impl Parser {
    fn new() -> Self {
        Parser {
            data_styles: HashMap::new(),
            cell_styles: HashMap::new(),
            hidden_table_styles: HashSet::new(),
            xf_by_style: HashMap::new(),
            xf_by_code: HashMap::new(),
            custom: HashMap::new(),
            xf_formats: vec![0],
            sheets: Vec::new(),
            data: XlsSheets::default(),
            names: Vec::new(),
            date1904: false,
            budget: REPEAT_BUDGET,
            last_style: (String::new(), 0),
        }
    }

    fn finish(self) -> Result<OdsBook> {
        if self.sheets.is_empty() {
            return Err(bad("it has no sheets"));
        }
        let styles = Styles::from_formats(&self.custom, self.xf_formats);
        Ok(OdsBook {
            book: XlsBook {
                sheets: self.sheets,
                data: self.data,
                strings: SharedStrings::default(),
                styles,
                date1904: self.date1904,
                names: Vec::new(),
            },
            names: self.names,
        })
    }

    /// The cell style (an index into the workbook's styles) for a number format code.
    fn xf_for_code(&mut self, code: &str) -> u32 {
        if code == "General" {
            return 0;
        }
        if let Some(&xf) = self.xf_by_code.get(code) {
            return xf;
        }
        let id = 164 + self.custom.len() as u32;
        self.custom.insert(id, code.to_string());
        self.xf_formats.push(id);
        let xf = self.xf_formats.len() as u32 - 1;
        self.xf_by_code.insert(code.to_string(), xf);
        xf
    }

    /// The cell style for a named ODS cell style: its number format, following parent styles.
    fn xf_of(&mut self, name: &str) -> u32 {
        if let Some(&xf) = self.xf_by_style.get(name) {
            return xf;
        }
        let mut data_style = None;
        let mut current = Some(name.to_string());
        for _ in 0..16 {
            let Some(n) = current else { break };
            let Some((parent, data)) = self.cell_styles.get(&n) else { break };
            if data.is_some() {
                data_style = data.clone();
                break;
            }
            current = parent.clone();
        }
        let code = data_style.and_then(|d| self.data_styles.get(&d).cloned()).unwrap_or_else(|| "General".into());
        let xf = self.xf_for_code(&code);
        self.xf_by_style.insert(name.to_string(), xf);
        xf
    }

    /// Reads one XML document: `styles.xml`, `content.xml` or a whole flat file.
    fn document(&mut self, bytes: &[u8]) -> Result<()> {
        self.feed(&mut Place::default(), bytes)
    }

    /// Reads `content.xml` from the package a piece at a time, so the whole inflated document (often
    /// ten or more times the file) is never in memory at once. Each piece ends just after a
    /// `</table:table-row>`: a `<` cannot appear unescaped in text or attribute values, so that can only
    /// be markup, and no cell is open there.
    fn content(&mut self, archive: &Archive) -> Result<()> {
        const PIECE: usize = 4 << 20;
        let mut src = archive.stream("content.xml")?;
        let mut buf: Vec<u8> = Vec::new();
        let mut place = Place::default();
        let mut first = true;
        // Read in small at first, doubling up to `PIECE`: a small document never pays for a big buffer.
        let mut piece = 64 << 10;
        loop {
            let old = buf.len();
            buf.resize(old + piece, 0);
            let mut got = 0;
            while old + got < buf.len() {
                let n = src.read(&mut buf[old + got..]).map_err(|e| Error::Zip(format!("content.xml could not be inflated: {e}")))?;
                if n == 0 {
                    break;
                }
                got += n;
            }
            buf.truncate(old + got);
            if first {
                first = false;
                if buf.starts_with(&[0xFF, 0xFE]) || buf.starts_with(&[0xFE, 0xFF]) {
                    // UTF-16, which no spreadsheet program writes: read it whole, converted.
                    drop(buf);
                    return self.document(&archive.read_xml("content.xml")?);
                }
                if buf.starts_with(b"\xEF\xBB\xBF") {
                    buf.drain(..3);
                }
            }
            let done = got == 0 || buf.len() < old + piece;
            piece = (piece * 2).min(PIECE);
            let cut = if done { buf.len() } else { last_row_end(&buf).unwrap_or(0) };
            if cut > 0 {
                self.feed(&mut place, &buf[..cut])?;
                buf.drain(..cut);
            }
            if done {
                return Ok(());
            }
        }
    }

    /// Reads a run of a document, carrying on from `place` (where the run before left off).
    fn feed<'a>(&mut self, place: &mut Place, bytes: &'a [u8]) -> Result<()> {
        let mut r = Reader::new(bytes);
        let Place { mut style, mut data_style, mut sheet, mut row, mut in_p } = std::mem::take(place);
        let mut cell: Option<CellState<'a>> = None;
        loop {
            let event = r.next();
            match event {
                Event::Eof => break,
                Event::Text(t) => {
                    if let (Some(c), true) = (cell.as_mut(), in_p > 0) {
                        let text = crate::xml::unescape(t);
                        // Most text has no run of spaces or line breaks to fold: take it whole.
                        let folds = text
                            .as_bytes()
                            .windows(2)
                            .any(|w| matches!(w[0], b' ' | b'\t' | b'\n' | b'\r') && matches!(w[1], b' ' | b'\t' | b'\n' | b'\r'))
                            || text.bytes().any(|b| matches!(b, b'\t' | b'\n' | b'\r'))
                            || (c.last_space && text.starts_with(' '));
                        if !folds {
                            c.text.push_str(&text);
                            if let Some(last) = text.bytes().last() {
                                c.last_space = last == b' ';
                            }
                        } else {
                            for ch in text.chars() {
                                if matches!(ch, ' ' | '\t' | '\n' | '\r') {
                                    if !c.last_space {
                                        c.text.push(' ');
                                        c.last_space = true;
                                    }
                                } else {
                                    c.text.push(ch);
                                    c.last_space = false;
                                }
                            }
                        }
                        if c.text.len() > MAX_CELL_TEXT {
                            return Err(bad("a cell holds more than 1 MB of text"));
                        }
                    }
                }
                Event::CData(_) => {}
                Event::Start(ref t) | Event::Empty(ref t) => {
                    let is_start = matches!(event, Event::Start(_));
                    let name = t.local_name();
                    // Inside a number format.
                    if let Some((_, builder)) = data_style.as_mut() {
                        match name {
                            b"text" if is_start => builder.text(&r.read_text()),
                            b"currency-symbol" if is_start => builder.currency_symbol(&r.read_text()),
                            n => builder.element(n, t),
                        }
                        continue;
                    }
                    match name {
                        b"style" => {
                            let name = attr(t, b"name").unwrap_or_default();
                            let family = attr(t, b"family").unwrap_or_default();
                            if family == "table-cell" {
                                self.cell_styles.insert(name.clone(), (attr(t, b"parent-style-name"), attr(t, b"data-style-name")));
                            }
                            if is_start {
                                style = Some((name, family));
                            }
                        }
                        b"table-properties" => {
                            if let Some((name, family)) = &style
                                && family == "table"
                                && t.attr(b"display") == Some(b"false")
                            {
                                self.hidden_table_styles.insert(name.clone());
                            }
                        }
                        b"number-style" | b"percentage-style" | b"currency-style" | b"date-style" | b"time-style" | b"boolean-style"
                        | b"text-style" => {
                            let id = attr(t, b"name").unwrap_or_default();
                            let elapsed = t.attr(b"truncate-on-overflow") == Some(b"false");
                            if is_start {
                                data_style = Some((id, numfmt::Builder::new(elapsed)));
                            } else if name == b"text-style" {
                                self.data_styles.insert(id, "@".into());
                            }
                        }
                        b"null-date" => {
                            if t.attr(b"date-value").is_some_and(|v| v.starts_with(b"1904")) {
                                self.date1904 = true;
                            }
                        }
                        b"table" => {
                            let i = self.sheets.len();
                            let name = attr(t, b"name").unwrap_or_else(|| format!("Sheet{}", i + 1));
                            let hidden = attr(t, b"style-name").is_some_and(|s| self.hidden_table_styles.contains(&s));
                            self.sheets.push(SheetInfo {
                                name,
                                visibility: if hidden { Visibility::Hidden } else { Visibility::Visible },
                                kind: SheetKind::Worksheet,
                                part: format!("xls:{i}"),
                            });
                            self.data.rows.push(Vec::new());
                            self.data.merges.push(Vec::new());
                            if is_start {
                                sheet = Some(SheetState { rows: Vec::new(), merges: Vec::new(), columns: Vec::new(), next_col: 0, row: 0 });
                            }
                        }
                        b"table-column" if sheet.is_some() => {
                            let n = count(t, b"number-columns-repeated") as usize;
                            let style = attr(t, b"default-cell-style-name");
                            if let Some(s) = sheet.as_mut()
                                && s.next_col <= u32::from(MAX_COL)
                                && n > 0
                            {
                                if s.columns.last().is_none_or(|(_, last)| *last != style) {
                                    s.columns.push((s.next_col, style));
                                }
                                s.next_col = s.next_col.saturating_add(n as u32);
                            }
                        }
                        b"table-row" if sheet.is_some() => {
                            let repeat = count(t, b"number-rows-repeated");
                            if is_start {
                                row = Some(RowState { repeat, style: attr(t, b"default-cell-style-name"), cells: Vec::new(), col: 0 });
                            } else if let Some(s) = sheet.as_mut() {
                                s.row = s.row.saturating_add(repeat);
                            }
                        }
                        b"table-cell" | b"covered-table-cell" if row.is_some() => {
                            let c = cell_state(t, name == b"covered-table-cell");
                            if is_start {
                                cell = Some(c);
                            } else if let (Some(s), Some(rw)) = (sheet.as_mut(), row.as_mut()) {
                                self.finish_cell(c, s, rw)?;
                            }
                        }
                        b"p" | b"h" if cell.is_some() => {
                            if is_start {
                                in_p += 1;
                            }
                            if let Some(c) = cell.as_mut() {
                                if c.paragraphs > 0 {
                                    c.text.push('\n');
                                }
                                c.paragraphs += 1;
                                c.last_space = true;
                            }
                        }
                        b"s" if cell.is_some() && in_p > 0 => {
                            if let Some(c) = cell.as_mut() {
                                let n = count(t, b"c") as usize;
                                if c.text.len() + n > MAX_CELL_TEXT {
                                    return Err(bad("a cell holds more than 1 MB of text"));
                                }
                                c.text.extend(std::iter::repeat_n(' ', n));
                                c.last_space = false;
                            }
                            if is_start {
                                r.skip_element();
                            }
                        }
                        b"tab" if cell.is_some() && in_p > 0 => {
                            if let Some(c) = cell.as_mut() {
                                c.text.push('\t');
                                c.last_space = false;
                            }
                        }
                        b"line-break" if cell.is_some() && in_p > 0 => {
                            if let Some(c) = cell.as_mut() {
                                c.text.push('\n');
                                c.last_space = true;
                            }
                        }
                        // Notes and drawings in a cell carry text of their own.
                        b"annotation" | b"frame" | b"shapes" if cell.is_some() && is_start => r.skip_element(),
                        b"named-range" => {
                            if let (Some(n), Some(address)) = (attr(t, b"name"), attr(t, b"cell-range-address")) {
                                let first = address.split(' ').next().unwrap_or("");
                                let formula = formula::reference_to_a1(first).unwrap_or(address.clone());
                                self.names.push(DefinedName { name: n, formula, sheet: self.local_sheet(&sheet), hidden: false });
                            }
                        }
                        b"named-expression" => {
                            if let (Some(n), Some(expr)) = (attr(t, b"name"), attr(t, b"expression")) {
                                let formula = formula::from_openformula(&expr);
                                self.names.push(DefinedName { name: n, formula, sheet: self.local_sheet(&sheet), hidden: false });
                            }
                        }
                        _ => {}
                    }
                }
                Event::End(n) => {
                    let name = local(n);
                    if data_style.is_some() {
                        if matches!(
                            name,
                            b"number-style"
                                | b"percentage-style"
                                | b"currency-style"
                                | b"date-style"
                                | b"time-style"
                                | b"boolean-style"
                                | b"text-style"
                        ) && let Some((id, builder)) = data_style.take()
                        {
                            let positive = builder.positive.clone();
                            let own = builder.finish();
                            let code = match positive.and_then(|p| self.data_styles.get(&p).cloned()) {
                                Some(pos) => format!("{pos};{own}"),
                                None => own,
                            };
                            self.data_styles.insert(id, code);
                        }
                        continue;
                    }
                    match name {
                        b"style" => style = None,
                        b"p" | b"h" => in_p = in_p.saturating_sub(1),
                        b"table-cell" | b"covered-table-cell" => {
                            if let (Some(c), Some(s), Some(rw)) = (cell.take(), sheet.as_mut(), row.as_mut()) {
                                self.finish_cell(c, s, rw)?;
                            }
                            in_p = 0;
                        }
                        b"table-row" => {
                            if let (Some(rw), Some(s)) = (row.take(), sheet.as_mut()) {
                                self.finish_row(rw, s)?;
                            }
                        }
                        b"table" => {
                            if let Some(s) = sheet.take() {
                                let i = self.sheets.len() - 1;
                                self.data.rows[i] = s.rows;
                                self.data.merges[i] = s.merges;
                            }
                        }
                        _ => {}
                    }
                }
            }
        }
        *place = Place { style, data_style, sheet, row, in_p };
        Ok(())
    }

    /// The sheet a defined name belongs to: the one being read, or none for a workbook-wide name.
    fn local_sheet(&self, sheet: &Option<SheetState>) -> Option<usize> {
        sheet.as_ref().map(|_| self.sheets.len() - 1)
    }

    fn finish_row(&mut self, row: RowState, sheet: &mut SheetState) -> Result<()> {
        let at = sheet.row;
        sheet.row = sheet.row.saturating_add(row.repeat);
        if row.cells.is_empty() || at > MAX_ROW {
            return Ok(());
        }
        let copies = row.repeat.min(MAX_ROW - at + 1) as usize;
        // A row copy costs its cells and its own bookkeeping.
        let extra = (row.cells.len() + 4).saturating_mul(copies - 1);
        self.budget = self.budget.checked_sub(extra).ok_or_else(|| bad("it repeats cells too many times to read"))?;
        for k in 0..copies as u32 {
            sheet.rows.push(XlsRow { index: at + k, cells: row.cells.clone() });
        }
        Ok(())
    }

    fn finish_cell(&mut self, c: CellState<'_>, sheet: &mut SheetState, row: &mut RowState) -> Result<()> {
        let col = row.col;
        row.col = row.col.saturating_add(c.repeat);
        if c.covered || col > u32::from(MAX_COL) || sheet.row > MAX_ROW {
            return Ok(());
        }
        let slot = self.slot_of(&c);
        let formula = c.formula.map(crate::xml::unescape).filter(|f| !f.is_empty()).map(|f| formula::from_openformula(&f));
        if c.span_cols > 1 || c.span_rows > 1 {
            let last_row = sheet.row.saturating_add(c.span_rows - 1).min(MAX_ROW);
            let last_col = col.saturating_add(c.span_cols - 1).min(u32::from(MAX_COL)) as u16;
            sheet.merges.push(Area::new(sheet.row, col as u16, last_row, last_col));
        }
        if slot == Slot::Empty && formula.is_none() {
            return Ok(());
        }
        let own = c.style.map(crate::xml::unescape);
        let style_name: Option<&str> = own.as_deref().or(row.style.as_deref()).or_else(|| column_style(sheet, col));
        let style = match style_name {
            None => 0,
            // Neighbouring cells nearly always share a style: skip the lookup when this one does.
            Some(n) if n == self.last_style.0 => self.last_style.1,
            Some(n) => {
                let xf = self.xf_of(n);
                self.last_style = (n.to_string(), xf);
                xf
            }
        };
        let slot = match slot {
            Slot::Inline(..) => {
                if self.data.text.len() + c.text.len() >= u32::MAX as usize {
                    return Err(bad("there is more text than can be read"));
                }
                let start = self.data.text.len() as u32;
                let given = c.string_value.filter(|_| c.text.is_empty()).map(crate::xml::unescape);
                let text = given.as_deref().unwrap_or(&c.text);
                self.data.text.push_str(text);
                Slot::Inline(start, text.len() as u32)
            }
            other => other,
        };
        let formula = formula.map(|f| {
            let start = self.data.formula_text.len() as u32;
            self.data.formula_text.push_str(&f);
            (start, f.len() as u32)
        });
        let repeat = (c.repeat as usize).min(usize::from(MAX_COL) + 1 - col as usize);
        self.budget = self.budget.checked_sub(repeat - 1).ok_or_else(|| bad("it repeats cells too many times to read"))?;
        for k in 0..repeat {
            row.cells.push(RawCell { col: col as u16 + k as u16, slot, style, formula });
        }
        Ok(())
    }

    /// What the cell holds. Text is marked `Inline` here and stored by the caller.
    fn slot_of<'a>(&self, c: &CellState<'a>) -> Slot {
        let str_of = |v: Option<&'a [u8]>| v.map(crate::xml::unescape);
        let number = |v: Option<&[u8]>| {
            v.and_then(|v| std::str::from_utf8(v).ok()).and_then(|v| v.trim().parse::<f64>().ok()).filter(|n| n.is_finite())
        };
        let text_slot = || if c.text.is_empty() && c.string_value.is_none_or(<[u8]>::is_empty) { Slot::Empty } else { Slot::Inline(0, 0) };
        let serial = |n: f64| if self.date1904 { n - 1462.0 } else { n };
        match c.value_type.map(|v| v.trim_ascii()) {
            _ if c.error => Slot::Error(CellError::from_file(c.text.trim())),
            Some(b"error") => {
                let given = str_of(c.string_value);
                Slot::Error(CellError::from_file(given.as_deref().filter(|s| !s.is_empty()).unwrap_or(c.text.trim())))
            }
            Some(b"float" | b"percentage" | b"currency") => number(c.value).map_or(Slot::Empty, Slot::Number),
            Some(b"date") => {
                str_of(c.date_value).and_then(|d| crate::date::parse_iso(d.trim())).map_or(Slot::Empty, |n| Slot::Date(serial(n)))
            }
            Some(b"time") => str_of(c.time_value).and_then(|t| parse_duration(&t)).map_or(Slot::Empty, Slot::Date),
            Some(b"boolean") => match str_of(c.boolean_value).as_deref().map(str::trim) {
                Some("true") => Slot::Bool(true),
                Some("false") => Slot::Bool(false),
                _ => Slot::Empty,
            },
            Some(b"string") | None => text_slot(),
            Some(_) => text_slot(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn durations() {
        assert_eq!(parse_duration("PT12H"), Some(0.5));
        assert_eq!(parse_duration("PT06H00M00S"), Some(0.25));
        assert_eq!(parse_duration("P1DT12H"), Some(1.5));
        assert_eq!(parse_duration("PT36H"), Some(1.5));
        assert_eq!(parse_duration("PT0H0M30.5S"), Some(30.5 / 86_400.0));
        assert_eq!(parse_duration("nope"), None);
    }
}
