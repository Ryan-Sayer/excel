//! Streaming a sheet row by row: the sheet part is inflated a window at a time and each complete
//! `<row>` is parsed as soon as it is whole, so memory stays flat however big the sheet is.

use std::collections::HashMap;
use std::io::Read;

use memchr::{memchr, memchr3, memmem};

use super::styles::Styles;
use super::{Value, Workbook};
use crate::cell::{parse_cell_bytes, parse_col_prefix};
use crate::cell_error::CellError;
use crate::error::{Result, xml_error};
use crate::xml::{Event, Reader, local, unescape, unescape_ooxml};
use crate::zip::PartReader;

const WINDOW: usize = 1 << 20;

/// A cell's value as held while its row is being read.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Slot {
    Empty,
    Number(f64),
    Date(f64),
    Bool(bool),
    Shared(u32),
    /// Text kept beside the row: (start, length).
    Inline(u32, u32),
    Error(CellError),
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct RawCell {
    pub col: u16,
    pub slot: Slot,
    pub style: u32,
    /// The formula, as (start, length) in the formula buffer.
    pub formula: Option<(u32, u32)>,
}

/// One row: its cells in column order. Borrowed from the [`Rows`] reader, so read what you need
/// before asking for the next row.
///
/// ```
/// # let bytes = {
/// #     let mut w = excel::write::Workbook::new();
/// #     let id = w.add_sheet("Data")?;
/// #     w.sheet(id).write(0, 0, "Pen", None)?.write(0, 2, 12.5, None)?;
/// #     w.to_bytes()?
/// # };
/// let book = excel::Workbook::from_bytes(bytes)?;
/// let mut rows = book.rows("Data")?;
/// let row = rows.next_row()?.expect("one row");
/// assert_eq!(row.index, 0);
/// assert_eq!(row.get(0), excel::Value::Text("Pen"));
/// assert_eq!(row.get(1), excel::Value::Empty); // the file has no cell here
/// assert!(row.cell(1).is_none());
/// assert_eq!(row.cells().count(), 2);
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Row<'r> {
    /// The zero-based row number: `0` is row 1 as Excel shows it. Rows with no cells are skipped, so
    /// the numbers can jump.
    pub index: u32,
    cells: &'r [RawCell],
    text: &'r str,
    formulas: &'r str,
    workbook: &'r Workbook,
}

/// A cell in a [`Row`], from [`Row::cells`] or [`Row::cell`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Cell<'r> {
    /// The zero-based column.
    pub col: u16,
    /// What the cell shows (for a formula, its last calculated result).
    pub value: Value<'r>,
    /// The cell's style number (`s` in the file); 0 is the default. [`Workbook::number_format`] turns it
    /// into a number format code.
    pub style: u32,
    /// The formula as stored (no `=`), when the reader was asked for formulas
    /// ([`Rows::with_formulas`]) and the cell has one. Undo the stored spelling with
    /// [`formula::to_display`](crate::formula::to_display).
    pub formula: Option<&'r str>,
}

impl<'r> Row<'r> {
    #[inline]
    fn cell_at(&self, c: &RawCell) -> Cell<'r> {
        Cell {
            col: c.col,
            value: self.workbook.value_of(c.slot, self.text),
            style: c.style,
            formula: c.formula.and_then(|(s, l)| self.formulas.get(s as usize..(s + l) as usize)),
        }
    }

    /// The cells the file lists (formatted empty cells included), in column order. A cell holding
    /// nothing but a format has `Value::Empty`.
    #[inline]
    pub fn cells(&self) -> impl Iterator<Item = Cell<'r>> + '_ {
        self.cells.iter().map(move |c| self.cell_at(c))
    }

    /// The value in a zero-based column, or `Value::Empty` where the file has no cell.
    pub fn get(&self, col: u16) -> Value<'r> {
        match self.cells.binary_search_by_key(&col, |c| c.col) {
            Ok(i) => self.workbook.value_of(self.cells[i].slot, self.text),
            Err(_) => Value::Empty,
        }
    }

    /// The whole cell (value, style and formula) in a zero-based column, if the file has one there.
    pub fn cell(&self, col: u16) -> Option<Cell<'r>> {
        let i = self.cells.binary_search_by_key(&col, |c| c.col).ok()?;
        Some(self.cell_at(&self.cells[i]))
    }

    /// The cells as the reader holds them, with the text kept beside the row (what `Slot::Inline`
    /// points into). For building a grid without turning every shared string into text.
    pub(crate) fn raw(&self) -> (&'r [RawCell], &'r str) {
        (self.cells, self.text)
    }

    /// True when the row has no cells. (A row that holds only formatted empty cells is not empty:
    /// it has cells, with `Value::Empty` in them.)
    pub fn is_empty(&self) -> bool {
        self.cells.is_empty()
    }
}

/// Parses rows into cells. Holds the buffers one row reuses; workers reading in parallel each have one.
pub(crate) struct RowParser<'s> {
    styles: &'s Styles,
    prefix: Vec<u8>,
    pub cells: Vec<RawCell>,
    pub text: String,
    pub formulas: String,
    want_formulas: bool,
    /// Shared formulas by their `si`: the master's text and cell.
    shared: HashMap<u32, (String, u32, u16)>,
    pub next_row: u32,
    /// Set when a row had no `r`: its number then depends on the rows before it.
    pub unnumbered: bool,
}

/// Where the tag starting at `from` (a `<`) ends: the index of its `>`, stepping over quoted values.
fn tag_end(b: &[u8], from: usize) -> Option<usize> {
    let mut i = from;
    loop {
        let j = i + memchr3(b'>', b'"', b'\'', &b[i..])?;
        if b[j] == b'>' {
            return Some(j);
        }
        i = j + 1 + memchr(b[j], &b[j + 1..])? + 1;
    }
}

fn parse_u32(v: &[u8]) -> Option<u32> {
    if v.is_empty() || v.len() > 10 {
        return None;
    }
    let mut n: u64 = 0;
    for &c in v {
        if !c.is_ascii_digit() {
            return None;
        }
        n = n * 10 + (c - b'0') as u64;
    }
    u32::try_from(n).ok()
}

impl<'s> RowParser<'s> {
    pub fn new(styles: &'s Styles, prefix: Vec<u8>, want_formulas: bool) -> Self {
        RowParser {
            styles,
            prefix,
            cells: Vec::new(),
            text: String::new(),
            formulas: String::new(),
            want_formulas,
            shared: HashMap::new(),
            next_row: 0,
            unnumbered: false,
        }
    }

    /// Does `b[at..]` open an element called `name` (after the namespace prefix)?
    fn opens(&self, b: &[u8], at: usize, name: &[u8]) -> bool {
        let p = &self.prefix;
        let rest = &b[at + 1..];
        rest.len() > p.len() + name.len()
            && rest.starts_with(p)
            && rest[p.len()..].starts_with(name)
            && matches!(rest[p.len() + name.len()], b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n')
    }

    /// Parses one `<row>…</row>` (or `<row/>`) into `cells`; returns the zero-based row number.
    pub fn parse_row(&mut self, b: &[u8]) -> Result<u32> {
        self.cells.clear();
        self.text.clear();
        self.formulas.clear();
        let bad = || xml_error("worksheet", "a row could not be read");
        let row_end = tag_end(b, 0).ok_or_else(bad)?;
        let row_tag = &b[..row_end];
        let index = match memmem::find(row_tag, b" r=\"") {
            Some(at) => {
                let s = at + 4;
                let e = s + memchr(b'"', &row_tag[s..]).ok_or_else(bad)?;
                parse_u32(&row_tag[s..e]).map_or(self.next_row, |r| r.saturating_sub(1))
            }
            None => {
                self.unnumbered = true;
                self.next_row
            }
        };
        self.next_row = index.saturating_add(1);
        if row_tag.last() == Some(&b'/') {
            return Ok(index);
        }
        let mut pos = row_end + 1;
        let mut next_col: u16 = 0;
        while let Some(off) = memchr(b'<', &b[pos..]) {
            let at = pos + off;
            if !self.opens(b, at, b"c") {
                if b.get(at + 1) == Some(&b'/') {
                    break; // </row>
                }
                // Something other than a cell inside the row (an extension): step over it.
                let mut r = Reader::new(&b[at..]);
                match r.next() {
                    Event::Start(_) => r.skip_element(),
                    Event::Eof => break,
                    _ => {}
                }
                pos = at + r.position().max(1);
                continue;
            }
            let gt = tag_end(b, at).ok_or_else(bad)?;
            let empty = b[gt - 1] == b'/';
            let attrs = &b[at + 2 + self.prefix.len()..if empty { gt - 1 } else { gt }];
            let (mut col, mut style, mut kind): (Option<u16>, u32, &[u8]) = (None, 0, b"n");
            for (k, v) in (crate::xml::Tag { name: b"c", attrs }).attrs() {
                match local(k) {
                    b"r" => col = parse_cell_bytes(v).map(|(_, c)| c).or_else(|| parse_col_prefix(v)),
                    b"s" => style = parse_u32(v).unwrap_or(0),
                    b"t" => kind = v,
                    _ => {}
                }
            }
            let col = col.unwrap_or(next_col);
            next_col = col.saturating_add(1);
            let mut value_raw: Option<&[u8]> = None;
            let mut inline: Option<String> = None;
            let mut formula: Option<String> = None;
            pos = gt + 1;
            if !empty {
                // The cell's children, until </c>.
                loop {
                    let Some(off) = memchr(b'<', &b[pos..]) else { return Err(bad()) };
                    let at = pos + off;
                    if b.get(at + 1) == Some(&b'/') {
                        pos = at + memchr(b'>', &b[at..]).ok_or_else(bad)? + 1; // </c>
                        break;
                    }
                    let gt = tag_end(b, at).ok_or_else(bad)?;
                    let self_closing = b[gt - 1] == b'/';
                    let name_start = at + 1 + self.prefix.len();
                    let name = &b[name_start
                        ..b[name_start..gt]
                            .iter()
                            .position(|c| matches!(c, b' ' | b'/' | b'>' | b'\t' | b'\r' | b'\n'))
                            .map_or(gt, |i| name_start + i)];
                    match name {
                        b"v" if !self_closing => {
                            let s = gt + 1;
                            let mut e = s + memchr(b'<', &b[s..]).ok_or_else(bad)?;
                            let mut v = &b[s..e];
                            if e == s && b[e..].starts_with(b"<![CDATA[") {
                                let from = e + 9;
                                let end = from + memmem::find(&b[from..], b"]]>").ok_or_else(bad)?;
                                v = &b[from..end];
                                e = end + 3;
                            }
                            value_raw = Some(v);
                            pos = e + memchr(b'>', &b[e..]).ok_or_else(bad)? + 1;
                        }
                        b"f" if !self.want_formulas => {
                            pos = if self_closing {
                                gt + 1
                            } else {
                                let close = [b"</".as_slice(), &self.prefix, b"f>"].concat();
                                gt + 1 + memmem::find(&b[gt + 1..], &close).ok_or_else(bad)? + close.len()
                            };
                        }
                        b"f" | b"is" => {
                            let mut r = Reader::new(&b[at..]);
                            let (Event::Start(t) | Event::Empty(t)) = r.next() else { return Err(bad()) };
                            if name == b"f" {
                                let text = if self_closing { None } else { Some(r.read_text()) };
                                formula = self.formula_of(&t, text, index, col);
                            } else if !self_closing {
                                let mut s = String::new();
                                read_inline(&mut r, &mut s);
                                inline = Some(s);
                            }
                            pos = at + r.position();
                        }
                        _ => {
                            let mut r = Reader::new(&b[at..]);
                            if let Event::Start(_) = r.next() {
                                r.skip_element();
                            }
                            pos = at + r.position().max(1);
                        }
                    }
                }
            }
            let slot =
                match kind {
                    b"s" => value_raw.and_then(|v| parse_u32(v.trim_ascii())).map_or(Slot::Empty, Slot::Shared),
                    b"str" => match value_raw {
                        Some(v) => self.keep_text(&unescape_ooxml(unescape(v))),
                        None => Slot::Empty,
                    },
                    b"inlineStr" => match (inline.take(), value_raw) {
                        (Some(s), _) => self.keep_text(&s),
                        // Some writers put the text in a `<v>` instead of an `<is>`.
                        (None, Some(v)) => self.keep_text(&unescape_ooxml(unescape(v))),
                        (None, None) => Slot::Empty,
                    },
                    b"b" => value_raw
                        .map_or(Slot::Empty, |v| Slot::Bool(v.trim_ascii() == b"1" || v.trim_ascii().eq_ignore_ascii_case(b"true"))),
                    b"e" => value_raw
                        .map_or(Slot::Empty, |v| Slot::Error(std::str::from_utf8(v).map_or(CellError::Value, CellError::from_file))),
                    b"d" => match value_raw.and_then(|v| crate::date::parse_iso(std::str::from_utf8(v).ok()?.trim())) {
                        Some(serial) => Slot::Date(serial),
                        None => Slot::Empty,
                    },
                    _ => match value_raw.and_then(|v| std::str::from_utf8(v.trim_ascii()).ok()?.parse::<f64>().ok()) {
                        Some(n) if self.styles.is_date(style) => Slot::Date(n),
                        Some(n) => Slot::Number(n),
                        None => Slot::Empty,
                    },
                };
            if slot == Slot::Empty && formula.is_none() && style == 0 {
                continue;
            }
            let formula = formula.map(|f| {
                let s = self.formulas.len() as u32;
                self.formulas.push_str(&f);
                (s, f.len() as u32)
            });
            self.cells.push(RawCell { col, slot, style, formula });
        }
        // Files written by hand sometimes list cells out of order; lookups need them sorted.
        if self.cells.windows(2).any(|w| w[0].col >= w[1].col) {
            self.cells.sort_by_key(|c| c.col);
            self.cells.dedup_by_key(|c| c.col);
        }
        Ok(index)
    }

    fn keep_text(&mut self, s: &str) -> Slot {
        let start = self.text.len() as u32;
        self.text.push_str(s);
        Slot::Inline(start, s.len() as u32)
    }

    fn formula_of(&mut self, tag: &crate::xml::Tag<'_>, text: Option<String>, row: u32, col: u16) -> Option<String> {
        let shared = tag.attr(b"t") == Some(b"shared");
        let si: Option<u32> = tag.attr(b"si").and_then(parse_u32);
        match (shared, si, text) {
            (true, Some(si), Some(text)) if !text.is_empty() => {
                self.shared.insert(si, (text.clone(), row, col));
                Some(text)
            }
            (true, Some(si), _) => {
                let (master, mrow, mcol) = self.shared.get(&si)?;
                Some(crate::formula::shift(master, row as i64 - *mrow as i64, col as i64 - *mcol as i64))
            }
            (_, _, text) => text.filter(|t| !t.is_empty()),
        }
    }
}

fn read_inline(r: &mut Reader<'_>, out: &mut String) {
    let mut in_t = false;
    loop {
        match r.next() {
            Event::Start(t) => match t.local_name() {
                b"t" => in_t = true,
                b"rPh" => r.skip_element(),
                _ => {}
            },
            Event::Text(t) if in_t => out.push_str(&unescape_ooxml(unescape(t))),
            Event::CData(t) if in_t => out.push_str(&String::from_utf8_lossy(t)),
            Event::End(name) => match local(name) {
                b"t" => in_t = false,
                b"is" => return,
                _ => {}
            },
            Event::Eof => return,
            _ => {}
        }
    }
}

enum Phase {
    Header,
    Rows,
    Done,
}

/// Reads a sheet one row at a time, using little memory whatever the sheet's size. Made by
/// [`Workbook::rows`].
///
/// This is a "lending" reader, so it is not an `Iterator`: each [`Row`] borrows from it. Loop with
/// `while let`:
///
/// ```
/// # let bytes = {
/// #     let mut w = excel::write::Workbook::new();
/// #     let id = w.add_sheet("Data")?;
/// #     w.sheet(id).write(0, 0, 1.0, None)?.write(1, 0, 2.0, None)?;
/// #     w.sheet(id).formula(2, 0, "=A1+A2", None, 3.0)?;
/// #     w.to_bytes()?
/// # };
/// let book = excel::Workbook::from_bytes(bytes)?;
/// let mut rows = book.rows("Data")?.with_formulas(true);
/// while let Some(row) = rows.next_row()? {
///     for cell in row.cells() {
///         if let Some(f) = cell.formula {
///             println!("row {}: ={f}", row.index + 1);
///         }
///     }
/// }
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Rows<'wb> {
    workbook: &'wb Workbook,
    part: String,
    /// The sheet XML; `None` for an `.xls` sheet, whose rows were read when the workbook was opened.
    source: Option<PartReader<'wb>>,
    /// For an `.xls` sheet: which sheet, the next of its rows, and the next of its formula cells.
    xls: Option<(usize, usize, usize)>,
    /// For an `.xlsb` sheet: the record reader that hands out its rows.
    xlsb: Option<Box<crate::xlsb::sheet::SheetReader<'wb>>>,
    buf: Vec<u8>,
    start: usize,
    eof: bool,
    phase: Phase,
    row_open: Vec<u8>,
    row_close: Vec<u8>,
    parser: RowParser<'wb>,
    dimension: Option<crate::cell::Area>,
}

impl<'wb> Rows<'wb> {
    pub(crate) fn new(workbook: &'wb Workbook, part: String, source: PartReader<'wb>) -> Self {
        Rows {
            workbook,
            part,
            source: Some(source),
            xls: None,
            xlsb: None,
            buf: Vec::with_capacity(WINDOW * 2),
            start: 0,
            eof: false,
            phase: Phase::Header,
            row_open: b"<row".to_vec(),
            row_close: b"</row>".to_vec(),
            parser: RowParser::new(&workbook.styles, Vec::new(), false),
            dimension: None,
        }
    }

    /// The rows of an `.xls` sheet, read when the workbook was opened.
    pub(crate) fn xls(workbook: &'wb Workbook, part: String, sheet: usize) -> Self {
        Rows {
            workbook,
            part,
            source: None,
            xls: Some((sheet, 0, 0)),
            xlsb: None,
            buf: Vec::new(),
            start: 0,
            eof: true,
            phase: Phase::Done,
            row_open: Vec::new(),
            row_close: Vec::new(),
            parser: RowParser::new(&workbook.styles, Vec::new(), false),
            dimension: None,
        }
    }

    /// The rows of an `.xlsb` sheet, read from its part as they are asked for.
    pub(crate) fn xlsb(workbook: &'wb Workbook, part: String, source: PartReader<'wb>) -> Self {
        Rows {
            workbook,
            part,
            source: None,
            xls: None,
            xlsb: Some(Box::new(crate::xlsb::sheet::SheetReader::new(source))),
            buf: Vec::new(),
            start: 0,
            eof: true,
            phase: Phase::Done,
            row_open: Vec::new(),
            row_close: Vec::new(),
            parser: RowParser::new(&workbook.styles, Vec::new(), false),
            dimension: None,
        }
    }

    pub(crate) fn workbook_ref(&self) -> &'wb Workbook {
        self.workbook
    }

    pub(crate) fn prefix(&self) -> &[u8] {
        &self.parser.prefix
    }

    /// Also read each cell's formula (off by default: values are faster on their own). Shared
    /// formulas come back spelled out for each cell, with their references moved to that cell. Formulas
    /// are as the file stores them; see [`formula::to_display`](crate::formula::to_display).
    pub fn with_formulas(mut self, yes: bool) -> Self {
        self.parser.want_formulas = yes;
        if let Some(x) = self.xlsb.as_mut() {
            x.sink.want_formulas = yes;
        }
        self
    }

    /// The used area the sheet declares (`<dimension>`), once the first row has been read. Files
    /// from some programs leave it out or get it wrong; treat it as a hint.
    pub fn dimension(&self) -> Option<crate::cell::Area> {
        self.dimension
    }

    /// Reads more of the part into the window, keeping the unread tail. False when nothing more came.
    fn fill(&mut self, want: usize) -> Result<bool> {
        if self.eof {
            return Ok(false);
        }
        if self.start > 0 {
            self.buf.drain(..self.start);
            self.start = 0;
        }
        let old = self.buf.len();
        // A row (or the run before `sheetData`) that never ends would otherwise grow the window forever.
        if old + want > crate::zip::MAX_PART {
            return Err(xml_error(&self.part, "a row is too big to read"));
        }
        self.buf.resize(old + want, 0);
        let mut got = 0;
        while got < want {
            let Some(source) = self.source.as_mut() else {
                self.eof = true;
                break;
            };
            let n = source.read(&mut self.buf[old + got..]).map_err(|e| xml_error(&self.part, e))?;
            if n == 0 {
                self.eof = true;
                break;
            }
            got += n;
        }
        self.buf.truncate(old + got);
        Ok(got > 0)
    }

    fn find_sheet_data(&mut self) -> Result<bool> {
        loop {
            let window = &self.buf[self.start..];
            if let Some(at) = memmem::find(window, b"sheetData") {
                let abs = self.start + at;
                // The prefix, if any: `<x:sheetData` gives `x:`.
                let lt = self.buf[..abs].iter().rposition(|&b| b == b'<').unwrap_or(abs);
                let prefix = self.buf[lt + 1..abs].to_vec();
                if let Some(d) = memmem::find(&self.buf[..lt], b"dimension") {
                    let mut r = Reader::new(&self.buf[d.saturating_sub(1 + prefix.len())..lt]);
                    if let Event::Empty(t) | Event::Start(t) = r.next() {
                        self.dimension = t.attr_str(b"ref").and_then(|v| crate::cell::Area::parse(&v).ok());
                    }
                }
                let Some(close) = memchr(b'>', &self.buf[abs..]) else {
                    if !self.fill(WINDOW)? {
                        return Ok(false);
                    }
                    continue;
                };
                let self_closing = self.buf[abs + close - 1] == b'/';
                self.start = abs + close + 1;
                self.row_open = [b"<".as_slice(), &prefix, b"row"].concat();
                self.row_close = [b"</".as_slice(), &prefix, b"row>"].concat();
                self.parser.prefix = prefix;
                return Ok(!self_closing);
            }
            // Keep a little of the tail in case the name straddles two windows.
            self.start = self.buf.len().saturating_sub(16).max(self.start);
            if !self.fill(WINDOW)? {
                return Ok(false);
            }
        }
    }

    fn ensure_rows_phase(&mut self) -> Result<bool> {
        if let Phase::Header = self.phase {
            self.phase = if self.find_sheet_data()? { Phase::Rows } else { Phase::Done };
        }
        Ok(matches!(self.phase, Phase::Rows))
    }

    /// The next row that has cells or attributes, or `None` at the end of the sheet. Rows with
    /// nothing in them are skipped, so check [`Row::index`] for the row number.
    ///
    /// # Errors
    ///
    /// [`Error::Xml`](crate::Error::Xml) if a row cannot be read, and
    /// [`Error::Zip`](crate::Error::Zip) if the sheet's compressed data is damaged. After an error,
    /// stop reading.
    pub fn next_row(&mut self) -> Result<Option<Row<'_>>> {
        if self.xlsb.is_some() {
            return self.next_row_xlsb();
        }
        if self.xls.is_some() {
            return self.next_row_xls();
        }
        if !self.ensure_rows_phase()? {
            return Ok(None);
        }
        let Some((begin, end)) = self.locate_row()? else {
            self.phase = Phase::Done;
            return Ok(None);
        };
        let buf = std::mem::take(&mut self.buf);
        let parsed = self.parser.parse_row(&buf[begin..end]);
        self.buf = buf;
        let index = parsed?;
        self.start = end;
        Ok(Some(Row {
            index,
            cells: &self.parser.cells,
            text: &self.parser.text,
            formulas: &self.parser.formulas,
            workbook: self.workbook,
        }))
    }

    /// The next row of a sheet read whole when the workbook was opened (`.xls`, `.ods`, CSV...). Kept
    /// out of line so the `.xlsx` path through [`next_row`](Rows::next_row) stays small.
    #[inline(never)]
    fn next_row_xls(&mut self) -> Result<Option<Row<'_>>> {
        let Some((sheet, next, next_formula)) = self.xls.as_mut() else { return Ok(None) };
        let workbook = self.workbook;
        let Some(data) = workbook.xls.as_ref() else { return Ok(None) };
        let Some(row) = data.rows.get(*sheet).and_then(|rows| rows.get(*next)) else { return Ok(None) };
        *next += 1;
        if !self.parser.want_formulas {
            return Ok(Some(Row { index: row.index, cells: &row.cells, text: &data.text, formulas: "", workbook }));
        }
        // An .ods keeps its formula text whole, with the cells already pointing into it.
        if data.formulas.get(*sheet).is_none_or(Vec::is_empty) {
            return Ok(Some(Row { index: row.index, cells: &row.cells, text: &data.text, formulas: &data.formula_text, workbook }));
        }
        // Formulas are put into text only now, for the row being handed out.
        self.parser.cells.clear();
        self.parser.cells.extend_from_slice(&row.cells);
        self.parser.formulas.clear();
        let list = data.formulas.get(*sheet).map_or(&[][..], Vec::as_slice);
        while list.get(*next_formula).is_some_and(|f| f.row < row.index) {
            *next_formula += 1;
        }
        while let Some(f) = list.get(*next_formula).filter(|f| f.row == row.index) {
            *next_formula += 1;
            let Ok(i) = self.parser.cells.binary_search_by_key(&f.col, |c| c.col) else { continue };
            let start = self.parser.formulas.len();
            if data.formula_text(*sheet, f, &mut self.parser.formulas) {
                self.parser.cells[i].formula = Some((start as u32, (self.parser.formulas.len() - start) as u32));
            }
        }
        Ok(Some(Row { index: row.index, cells: &self.parser.cells, text: &data.text, formulas: &self.parser.formulas, workbook }))
    }

    #[inline(never)]
    fn next_row_xlsb(&mut self) -> Result<Option<Row<'_>>> {
        let workbook = self.workbook;
        let (Some(x), Some(ctx)) = (self.xlsb.as_mut(), workbook.xlsb.as_ref()) else { return Ok(None) };
        let Some(index) = x.next_row(&workbook.styles, ctx)? else { return Ok(None) };
        self.dimension = x.dimension;
        Ok(Some(Row { index, cells: &x.sink.cells, text: &x.sink.text, formulas: &x.sink.formulas, workbook }))
    }

    /// The next run of whole rows, about `size` bytes of XML, for parsing elsewhere. `None` at the end.
    pub(crate) fn next_chunk(&mut self, size: usize) -> Result<Option<Vec<u8>>> {
        if !self.ensure_rows_phase()? {
            return Ok(None);
        }
        let end_tag = [b"</".as_slice(), &self.parser.prefix, b"sheetData"].concat();
        loop {
            let avail = self.buf.len() - self.start;
            if avail < size && !self.eof {
                self.fill(size - avail)?;
                continue;
            }
            let window = &self.buf[self.start..];
            if let Some(i) = memmem::find(window, &end_tag) {
                self.phase = Phase::Done;
                let chunk = window[..i].to_vec();
                self.start += i;
                return Ok((!chunk.iter().all(u8::is_ascii_whitespace)).then_some(chunk));
            }
            match memmem::rfind(window, &self.row_close) {
                Some(i) => {
                    let cut = i + self.row_close.len();
                    let chunk = window[..cut].to_vec();
                    self.start += cut;
                    return Ok(Some(chunk));
                }
                None if self.eof => {
                    self.phase = Phase::Done;
                    return Ok(None);
                }
                None => {
                    self.fill(WINDOW)?;
                }
            }
        }
    }

    /// Finds the next whole `<row>` in the window, reading more as needed.
    fn locate_row(&mut self) -> Result<Option<(usize, usize)>> {
        loop {
            let window = &self.buf[self.start..];
            let skip = window.iter().position(|b| !b.is_ascii_whitespace()).unwrap_or(window.len());
            let at = self.start + skip;
            let rest = &self.buf[at..];
            if rest.len() > self.row_open.len()
                && rest.starts_with(&self.row_open)
                && matches!(rest[self.row_open.len()], b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n')
            {
                if let Some(gt) = tag_end(rest, 0) {
                    if rest[gt - 1] == b'/' {
                        return Ok(Some((at, at + gt + 1)));
                    }
                    if let Some(close) = memmem::find(&rest[gt..], &self.row_close) {
                        return Ok(Some((at, at + gt + close + self.row_close.len())));
                    }
                }
            } else if rest.len() > self.row_open.len() {
                // Anything else at this point ends the rows (`</sheetData>`).
                return Ok(None);
            }
            if !self.fill(WINDOW)? {
                return Ok(None);
            }
        }
    }
}

/// Splits a chunk of rows into each `<row>` element.
pub(crate) fn split_rows<'a>(chunk: &'a [u8], prefix: &[u8]) -> impl Iterator<Item = &'a [u8]> + 'a {
    let open = [b"<".as_slice(), prefix, b"row"].concat();
    let close = [b"</".as_slice(), prefix, b"row>"].concat();
    let mut pos = 0;
    std::iter::from_fn(move || {
        loop {
            let at = pos + memmem::find(&chunk[pos..], &open)?;
            let after = chunk.get(at + open.len())?;
            if !matches!(after, b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n') {
                pos = at + open.len();
                continue;
            }
            let gt = tag_end(chunk, at)?;
            let end = if chunk[gt - 1] == b'/' { gt + 1 } else { gt + memmem::find(&chunk[gt..], &close)? + close.len() };
            pos = end;
            return Some(&chunk[at..end]);
        }
    })
}
