//! A sheet (or part of one) read into a grid. Values-only reads parse the sheet on every core: one
//! thread inflates and cuts the XML into runs of whole rows, the others parse them.

use std::sync::Mutex;
use std::sync::mpsc;

use super::rows::{RowParser, Rows, Slot, split_rows};
use super::{Value, Workbook};
use crate::cell::Area;
use crate::error::{Error, Result};

/// A rectangle of cells held in memory: about 20 bytes a cell (more with formulas), with text shared
/// with the workbook. Made by [`Workbook::range`], [`Workbook::range_with_formulas`],
/// [`Workbook::range_in`] and [`Workbook::table_range`].
///
/// Positions are **zero-based sheet coordinates**: [`get`](Range::get) takes the row and column as they
/// are on the sheet, whatever corner the range starts at, and [`at`](Range::at) counts from the range's
/// own top-left corner. A `Range` borrows from its [`Workbook`], so keep the workbook alive while you
/// use it. With the `serde` feature, [`deserialize`](Range::deserialize) turns its rows into your
/// own types.
///
/// ```
/// use excel::{Value, Workbook};
/// # let bytes = {
/// #     let mut w = excel::write::Workbook::new();
/// #     let id = w.add_sheet("Data")?;
/// #     w.sheet(id).write(2, 2, "Item", None)?.write(3, 2, "Pen", None)?;
/// #     w.to_bytes()?
/// # };
/// let book = Workbook::from_bytes(bytes)?;
/// let range = book.range("Data")?;
///
/// assert_eq!(range.area().unwrap().name(), "C3:C4"); // where the cells are
/// assert_eq!(range.get(3, 2), Value::Text("Pen")); // sheet coordinates
/// assert_eq!(range.at(1, 0), Value::Text("Pen")); // from the range's corner
/// assert_eq!(range.get(0, 0), Value::Empty); // outside the range
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Range<'wb> {
    workbook: &'wb Workbook,
    area: Option<Area>,
    slots: Vec<Slot>,
    styles: Vec<u32>,
    text: String,
    formulas: Option<Vec<Option<Box<str>>>>,
}

#[derive(Clone, Copy)]
struct Found {
    row: u32,
    col: u16,
    style: u32,
    slot: Slot,
}

/// What one run of rows gave.
#[derive(Default)]
struct Chunk {
    cells: Vec<Found>,
    formulas: Vec<Option<Box<str>>>,
    text: String,
    unnumbered: bool,
}

const CHUNK_BYTES: usize = 2 << 20;

/// The most cells a grid is made for up front from the area a sheet declares. A file that declares
/// more (or lies about its size) is read into a list first, as before, so a wrong declaration can't
/// ask for a huge grid.
const GRID_UP_FRONT: usize = 1 << 22;

/// A grid filled while reading, for a sheet whose area is known before its cells (a clip, or the
/// area an `.xlsb` or `.xlsx` declares). Saves building a list of every cell first.
struct Grid<'wb> {
    workbook: &'wb Workbook,
    area: Area,
    slots: Vec<Slot>,
    styles: Vec<u32>,
    text: String,
    /// The smallest area holding every cell put in so far.
    used: Option<Area>,
}

impl<'wb> Grid<'wb> {
    /// A grid over `area` holding the cells already listed in `chunk` (which it takes), or `None` when
    /// the area is too big to make up front or a listed cell falls outside it.
    fn from_chunk(workbook: &'wb Workbook, area: Area, chunk: &mut Chunk) -> Option<Self> {
        let n = area.height() as usize * area.width() as usize;
        if n > GRID_UP_FRONT || chunk.cells.iter().any(|f| !area.contains(f.row, f.col)) {
            return None;
        }
        let mut grid =
            Grid { workbook, area, slots: vec![Slot::Empty; n], styles: vec![0; n], text: std::mem::take(&mut chunk.text), used: None };
        for f in chunk.cells.drain(..) {
            grid.set(f.row, f.col, f.style, f.slot);
        }
        Some(grid)
    }

    fn set(&mut self, row: u32, col: u16, style: u32, slot: Slot) {
        let a = self.area;
        let i = (row - a.first_row) as usize * a.width() as usize + (col - a.first_col) as usize;
        self.slots[i] = slot;
        self.styles[i] = style;
        self.used = Some(match self.used {
            None => Area::new(row, col, row, col),
            Some(u) => Area::new(u.first_row.min(row), u.first_col.min(col), u.last_row.max(row), u.last_col.max(col)),
        });
    }

    /// Puts a cell in; false (and nothing changed) when it falls outside the grid.
    fn put(&mut self, row: u32, col: u16, style: u32, slot: Slot, row_text: &str) -> bool {
        if !self.area.contains(row, col) {
            return false;
        }
        let slot = keep(slot, row_text, &mut self.text);
        self.set(row, col, style, slot);
        true
    }

    /// Moves every cell back into a list, for when a cell turns up outside the grid.
    fn into_chunk(self, chunk: &mut Chunk) {
        let a = self.area;
        let w = a.width() as usize;
        chunk.text = self.text;
        for (i, slot) in self.slots.into_iter().enumerate() {
            if slot != Slot::Empty {
                let (row, col) = (a.first_row + (i / w) as u32, a.first_col + (i % w) as u16);
                chunk.cells.push(Found { row, col, style: self.styles[i], slot });
            }
        }
    }

    /// The range: over the clip when there is one, otherwise cut down to the cells found (a sheet may
    /// declare a bigger area than it fills).
    fn finish(self, clipped: bool) -> Range<'wb> {
        let target = if clipped { Some(self.area) } else { self.used };
        let (slots, styles) = match target {
            Some(t) if t == self.area => (self.slots, self.styles),
            None => (Vec::new(), Vec::new()),
            Some(t) => {
                let (w, tw) = (self.area.width() as usize, t.width() as usize);
                let mut slots = Vec::with_capacity(t.height() as usize * tw);
                let mut styles = Vec::with_capacity(t.height() as usize * tw);
                for r in t.first_row..=t.last_row {
                    let from = (r - self.area.first_row) as usize * w + (t.first_col - self.area.first_col) as usize;
                    slots.extend_from_slice(&self.slots[from..from + tw]);
                    styles.extend_from_slice(&self.styles[from..from + tw]);
                }
                (slots, styles)
            }
        };
        Range { workbook: self.workbook, area: target, slots, styles, text: self.text, formulas: None }
    }
}

fn keep(slot: Slot, row_text: &str, text: &mut String) -> Slot {
    match slot {
        Slot::Inline(s, l) => {
            let start = text.len() as u32;
            text.push_str(&row_text[s as usize..(s + l) as usize]);
            Slot::Inline(start, l)
        }
        other => other,
    }
}

impl<'wb> Range<'wb> {
    pub(crate) fn read(workbook: &'wb Workbook, part: &str, clip: Option<Area>, formulas: bool) -> Result<Self> {
        let rows = workbook.rows_of_part(part)?.with_formulas(formulas);
        if !formulas
            && workbook.xls.is_some()
            && let Some(sheet) = part.strip_prefix("xls:").and_then(|i| i.parse::<usize>().ok())
        {
            return Self::read_whole(workbook, sheet, clip);
        }
        // No more workers than the sheet has chunks: starting a thread costs more than parsing a small
        // sheet. A size the package misstates only changes how many threads are used.
        let size = workbook.archive.entry(part).map_or(u64::MAX, |e| e.size);
        let chunks = usize::try_from(size / CHUNK_BYTES as u64).unwrap_or(usize::MAX).saturating_add(1);
        let threads = std::thread::available_parallelism().map_or(1, |n| n.get()).min(16).min(chunks);
        if formulas || threads < 2 || workbook.is_xls() || workbook.xlsb.is_some() {
            return Self::read_serial(rows, clip, formulas);
        }
        match Self::read_parallel(rows, clip, threads)? {
            Some(range) => Ok(range),
            // Some row had no number, so rows must be counted in order.
            None => Self::read_serial(workbook.rows_of_part(part)?, clip, false),
        }
    }

    /// A sheet that was read whole when the workbook was opened (`.xls`, `.ods`, CSV): its cells are
    /// copied straight into the grid. Shared strings stay references into the workbook's table.
    fn read_whole(workbook: &'wb Workbook, sheet: usize, clip: Option<Area>) -> Result<Self> {
        let data = workbook.xls.as_ref().expect("checked by the caller");
        let rows = data.rows.get(sheet).map_or(&[][..], Vec::as_slice);
        // Rows are in order: skip straight to the clip's first row.
        let rows = match clip {
            Some(a) => {
                let from = rows.partition_point(|r| r.index < a.first_row);
                let to = rows.partition_point(|r| r.index <= a.last_row);
                &rows[from..to]
            }
            None => rows,
        };
        let wanted = |row: u32, c: &crate::read::rows::RawCell| c.slot != Slot::Empty && clip.is_none_or(|a| a.contains(row, c.col));
        // The area, and how much inline text the sheet holds.
        let mut bounds: Option<Area> = None;
        let mut inline = 0usize;
        let mut found = 0usize;
        for r in rows {
            for c in r.cells.iter().filter(|c| wanted(r.index, c)) {
                if let Slot::Inline(_, l) = c.slot {
                    inline += l as usize;
                }
                found += 1;
                bounds = Some(match bounds {
                    None => Area::new(r.index, c.col, r.index, c.col),
                    Some(a) => Area::new(a.first_row.min(r.index), a.first_col.min(c.col), a.last_row.max(r.index), a.last_col.max(c.col)),
                });
            }
        }
        let area = clip.or(bounds);
        let n = area.map_or(0, |a| a.height() as usize * a.width() as usize);
        if n > 1 << 26 && n / 64 > found {
            return Err(Error::Unsupported(format!(
                "the sheet's area ({} rows by {} columns) is too sparse to hold as a grid; read it with `rows` or `range_in` instead",
                area.map_or(0, |a| a.height()),
                area.map_or(0, |a| a.width())
            )));
        }
        // Most of the text is this sheet's (a CSV, a one-sheet file): one copy of all of it keeps every
        // offset as it is. Otherwise copy each cell's text.
        let whole_text = inline > data.text.len() / 2;
        let mut range = Range {
            workbook,
            area,
            slots: vec![Slot::Empty; n],
            styles: vec![0; n],
            text: if whole_text { data.text.clone() } else { String::with_capacity(inline) },
            formulas: None,
        };
        if bounds.is_none() {
            return Ok(range);
        }
        for r in rows {
            for c in r.cells.iter().filter(|c| wanted(r.index, c)) {
                let Some(i) = range.index(r.index, c.col) else { continue };
                range.slots[i] = if whole_text { c.slot } else { keep(c.slot, &data.text, &mut range.text) };
                range.styles[i] = c.style;
            }
        }
        Ok(range)
    }

    fn read_serial(mut rows: Rows<'wb>, clip: Option<Area>, formulas: bool) -> Result<Self> {
        let workbook = rows.workbook_ref();
        let mut chunk = Chunk::default();
        // Once the first row is read the area is known (the clip, or the area the sheet declares):
        // cells then go straight into the grid instead of a list first. Never with formulas.
        let mut decided = formulas;
        let mut grid: Option<Grid> = None;
        while let Some(row) = rows.next_row()? {
            if let Some(a) = clip {
                if row.index < a.first_row {
                    continue;
                }
                if row.index > a.last_row {
                    break;
                }
            }
            if !formulas {
                // Without formulas the cells go in as the reader holds them: shared strings stay
                // references into the workbook's table (no copy, and callers can tell repeats apart by
                // `string_id`), and only text kept beside the row is copied.
                let (cells, row_text) = row.raw();
                for c in cells {
                    if c.slot == Slot::Empty || clip.is_some_and(|a| !a.contains(row.index, c.col)) {
                        continue;
                    }
                    if let Some(g) = grid.as_mut() {
                        if g.put(row.index, c.col, c.style, c.slot, row_text) {
                            continue;
                        }
                        // The sheet declared too small an area: carry on with a list.
                        grid.take().expect("just used").into_chunk(&mut chunk);
                    }
                    let slot = keep(c.slot, row_text, &mut chunk.text);
                    chunk.cells.push(Found { row: row.index, col: c.col, style: c.style, slot });
                }
            } else {
                for cell in row.cells() {
                    if clip.is_some_and(|a| !a.contains(row.index, cell.col)) {
                        continue;
                    }
                    let slot = match cell.value {
                        Value::Empty if cell.formula.is_none() => continue,
                        Value::Empty => Slot::Empty,
                        Value::Number(n) => Slot::Number(n),
                        Value::Date(n) => Slot::Date(n),
                        Value::Bool(b) => Slot::Bool(b),
                        Value::Error(e) => Slot::Error(e),
                        Value::Text(t) => {
                            let start = chunk.text.len() as u32;
                            chunk.text.push_str(t);
                            Slot::Inline(start, t.len() as u32)
                        }
                    };
                    chunk.cells.push(Found { row: row.index, col: cell.col, style: cell.style, slot });
                    chunk.formulas.push(cell.formula.map(Box::from));
                }
            }
            if !decided {
                decided = true;
                grid = clip.or(rows.dimension()).and_then(|a| Grid::from_chunk(workbook, a, &mut chunk));
            }
        }
        if let Some(g) = grid {
            return Ok(g.finish(clip.is_some()));
        }
        Self::assemble(workbook, vec![chunk], clip)
    }

    fn read_parallel(mut rows: Rows<'wb>, clip: Option<Area>, threads: usize) -> Result<Option<Self>> {
        let workbook = rows.workbook_ref();
        // Find the rows first so the prefix is known before workers start.
        let first = rows.next_chunk(CHUNK_BYTES)?;
        let prefix = rows.prefix().to_vec();
        let styles = &workbook.styles;
        let (job_tx, job_rx) = mpsc::sync_channel::<(usize, Vec<u8>)>(threads * 2);
        let job_rx = Mutex::new(job_rx);
        let (done_tx, done_rx) = mpsc::channel::<(usize, Result<Chunk>)>();
        let produced: Result<()> = std::thread::scope(|s| {
            for _ in 0..threads - 1 {
                let done_tx = done_tx.clone();
                let job_rx = &job_rx;
                let prefix = &prefix;
                s.spawn(move || {
                    loop {
                        let job = job_rx.lock().expect("job queue").recv();
                        let Ok((seq, bytes)) = job else { return };
                        let _ = done_tx.send((seq, parse_chunk(styles, prefix, &bytes, clip)));
                    }
                });
            }
            drop(done_tx);
            let mut seq = 0;
            let mut next = first;
            let result = loop {
                let Some(bytes) = next else { break Ok(()) };
                if job_tx.send((seq, bytes)).is_err() {
                    break Ok(());
                }
                seq += 1;
                next = match rows.next_chunk(CHUNK_BYTES) {
                    Ok(n) => n,
                    Err(e) => break Err(e),
                };
            };
            drop(job_tx);
            result
        });
        produced?;
        let mut chunks: Vec<(usize, Result<Chunk>)> = done_rx.into_iter().collect();
        chunks.sort_by_key(|(seq, _)| *seq);
        let mut out = Vec::with_capacity(chunks.len());
        for (_, c) in chunks {
            let c = c?;
            if c.unnumbered {
                return Ok(None);
            }
            out.push(c);
        }
        Self::assemble(workbook, out, clip).map(Some)
    }

    fn assemble(workbook: &'wb Workbook, chunks: Vec<Chunk>, clip: Option<Area>) -> Result<Self> {
        let area = match clip {
            Some(a) => Some(a),
            None => {
                let mut it = chunks.iter().flat_map(|c| c.cells.iter());
                it.next().map(|f| {
                    let mut a = Area::new(f.row, f.col, f.row, f.col);
                    for f in chunks.iter().flat_map(|c| c.cells.iter()) {
                        a.first_row = a.first_row.min(f.row);
                        a.last_row = a.last_row.max(f.row);
                        a.first_col = a.first_col.min(f.col);
                        a.last_col = a.last_col.max(f.col);
                    }
                    a
                })
            }
        };
        let n = area.map_or(0, |a| a.height() as usize * a.width() as usize);
        // A grid holds every cell in its area, so a few cells far apart (a stray value in XFD1048576)
        // would ask for billions. Refuse that rather than abort; `rows` streams such a sheet fine.
        let found: usize = chunks.iter().map(|c| c.cells.len()).sum();
        if n > 1 << 26 && n / 64 > found {
            return Err(Error::Unsupported(format!(
                "the sheet's area ({} rows by {} columns) is too sparse to hold as a grid; read it with `rows` or `range_in` instead",
                area.map_or(0, |a| a.height()),
                area.map_or(0, |a| a.width())
            )));
        }
        let with_formulas = chunks.iter().any(|c| c.formulas.iter().any(Option::is_some));
        let total_text: usize = chunks.iter().map(|c| c.text.len()).sum();
        let mut range = Range {
            workbook,
            area,
            slots: vec![Slot::Empty; n],
            styles: vec![0; n],
            text: String::with_capacity(total_text),
            formulas: with_formulas.then(|| vec![None; n]),
        };
        for chunk in chunks {
            let base = range.text.len() as u32;
            range.text.push_str(&chunk.text);
            let mut formulas = chunk.formulas.into_iter();
            for f in chunk.cells {
                let formula = formulas.next().flatten();
                let Some(i) = range.index(f.row, f.col) else { continue };
                range.slots[i] = match f.slot {
                    Slot::Inline(s, l) => Slot::Inline(s + base, l),
                    other => other,
                };
                range.styles[i] = f.style;
                if let Some(fs) = range.formulas.as_mut() {
                    fs[i] = formula;
                }
            }
        }
        Ok(range)
    }

    /// Whether the workbook this range came from counts dates from 1904.
    pub(crate) fn date1904(&self) -> bool {
        self.workbook.is_1904()
    }

    fn index(&self, row: u32, col: u16) -> Option<usize> {
        let a = self.area?;
        a.contains(row, col).then(|| (row - a.first_row) as usize * a.width() as usize + (col - a.first_col) as usize)
    }

    /// The area covered, in sheet coordinates; `None` for an empty sheet. For a
    /// [`range`](Workbook::range) this is the smallest rectangle holding every cell with something in
    /// it; for [`range_in`](Workbook::range_in) it is exactly the area you asked for.
    pub fn area(&self) -> Option<Area> {
        self.area
    }

    /// The number of rows (0 for an empty range).
    pub fn height(&self) -> usize {
        self.area.map_or(0, |a| a.height() as usize)
    }

    /// The number of columns (0 for an empty range).
    pub fn width(&self) -> usize {
        self.area.map_or(0, |a| a.width() as usize)
    }

    /// True when the range has no area, because the sheet had nothing in it.
    pub fn is_empty(&self) -> bool {
        self.area.is_none()
    }

    /// The value at a sheet position (zero-based row and column); `Value::Empty` for an empty cell or
    /// a position outside the range.
    pub fn get(&self, row: u32, col: u16) -> Value<'_> {
        self.index(row, col).map_or(Value::Empty, |i| self.workbook.value_of(self.slots[i], &self.text))
    }

    /// The value at a position counted from the range's top-left corner: `at(0, 0)` is its first
    /// cell. `Value::Empty` outside the range.
    pub fn at(&self, row: usize, col: usize) -> Value<'_> {
        match self.area {
            Some(a) if row < a.height() as usize && col < a.width() as usize => {
                self.workbook.value_of(self.slots[row * a.width() as usize + col], &self.text)
            }
            _ => Value::Empty,
        }
    }

    /// The shared-string number of a text cell that uses the workbook's string table, or `None`.
    /// Cells with the same number hold the same text, so a caller can make that text once (the Python
    /// bindings make one Python string for all of them).
    #[doc(hidden)]
    pub fn string_id(&self, row: u32, col: u16) -> Option<u32> {
        match self.slots[self.index(row, col)?] {
            Slot::Shared(i) => Some(i),
            _ => None,
        }
    }

    /// The style number of the cell at a sheet position (0, the default style, if there is none).
    /// [`Workbook::number_format`] turns it into a number format code.
    pub fn style(&self, row: u32, col: u16) -> u32 {
        self.index(row, col).map_or(0, |i| self.styles[i])
    }

    /// The formula at a sheet position, as the file stores it (no `=`), if the cell has one and the
    /// range was read with [`Workbook::range_with_formulas`]. Always `None` otherwise.
    pub fn formula(&self, row: u32, col: u16) -> Option<&str> {
        let i = self.index(row, col)?;
        self.formulas.as_ref()?[i].as_deref()
    }

    /// Every cell with something in it, as `(row, col, value)` in sheet coordinates, row by row.
    /// Empty cells are left out.
    pub fn cells(&self) -> impl Iterator<Item = (u32, u16, Value<'_>)> + '_ {
        let a = self.area.unwrap_or(Area::new(0, 0, 0, 0));
        let w = self.width().max(1);
        self.slots
            .iter()
            .enumerate()
            .filter(|(_, s)| **s != Slot::Empty)
            .map(move |(i, s)| (a.first_row + (i / w) as u32, a.first_col + (i % w) as u16, self.workbook.value_of(*s, &self.text)))
    }

    /// Each row as a vector of values, top to bottom, every row as wide as the range. Allocates a
    /// vector for each row.
    pub fn rows(&self) -> impl Iterator<Item = Vec<Value<'_>>> + '_ {
        let w = self.width();
        (0..self.height()).map(move |r| (0..w).map(|c| self.at(r, c)).collect())
    }
}

fn parse_chunk(styles: &super::styles::Styles, prefix: &[u8], bytes: &[u8], clip: Option<Area>) -> Result<Chunk> {
    let mut parser = RowParser::new(styles, prefix.to_vec(), false);
    let mut chunk = Chunk::default();
    for row in split_rows(bytes, prefix) {
        let index = parser.parse_row(row)?;
        if parser.unnumbered {
            chunk.unnumbered = true;
            return Ok(chunk);
        }
        if clip.is_some_and(|a| index < a.first_row || index > a.last_row) {
            continue;
        }
        for c in &parser.cells {
            if c.slot == Slot::Empty || clip.is_some_and(|a| !a.contains(index, c.col)) {
                continue;
            }
            let slot = keep(c.slot, &parser.text, &mut chunk.text);
            chunk.cells.push(Found { row: index, col: c.col, style: c.style, slot });
        }
    }
    Ok(chunk)
}
