//! A sheet (or part of one) read into a grid. Values-only reads parse the sheet on every core: one
//! thread inflates and cuts the XML into runs of whole rows, the others parse them.

use std::sync::Mutex;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc;

use super::rows::{RowParser, Rows, Slot, last_row_number, split_rows};
use super::{Value, Workbook};
use crate::cell::Area;
use crate::cell_error::CellError;
use crate::error::{Error, Result};

/// The cells of a grid, row by row: a kind, 64 bits of value and a style number for each. A grid of
/// empty cells is all zeros, which the system hands out without the memory being touched.
#[derive(Default)]
struct Cells {
    kinds: Vec<u8>,
    bits: Vec<u64>,
    styles: Vec<u32>,
}

const EMPTY: u8 = 0;
const NUMBER: u8 = 1;
const DATE: u8 = 2;
const BOOL: u8 = 3;
const SHARED: u8 = 4;
/// Text beside the grid: the start in the high half of the bits, the length in the low half.
const INLINE: u8 = 5;
const ERROR: u8 = 6;

fn pack(slot: Slot) -> (u8, u64) {
    match slot {
        Slot::Empty => (EMPTY, 0),
        Slot::Number(n) => (NUMBER, n.to_bits()),
        Slot::Date(n) => (DATE, n.to_bits()),
        Slot::Bool(b) => (BOOL, b.into()),
        Slot::Shared(i) => (SHARED, i.into()),
        Slot::Inline(start, len) => (INLINE, u64::from(start) << 32 | u64::from(len)),
        Slot::Error(e) => (ERROR, e as u64),
    }
}

#[inline]
fn unpack(kind: u8, bits: u64) -> Slot {
    match kind {
        EMPTY => Slot::Empty,
        NUMBER => Slot::Number(f64::from_bits(bits)),
        DATE => Slot::Date(f64::from_bits(bits)),
        BOOL => Slot::Bool(bits != 0),
        SHARED => Slot::Shared(bits as u32),
        INLINE => Slot::Inline((bits >> 32) as u32, bits as u32),
        _ => Slot::Error(CellError::ALL[bits as usize]),
    }
}

impl Cells {
    fn new(n: usize) -> Self {
        Cells { kinds: vec![0; n], bits: vec![0; n], styles: vec![0; n] }
    }

    #[inline]
    fn slot(&self, i: usize) -> Slot {
        unpack(self.kinds[i], self.bits[i])
    }

    fn set(&mut self, i: usize, slot: Slot, style: u32) {
        (self.kinds[i], self.bits[i]) = pack(slot);
        self.styles[i] = style;
    }

    /// The part of a grid over `from` that `to` (inside it) covers.
    fn cut(&self, from: Area, to: Area) -> Self {
        fn copy<T: Copy>(all: &[T], from: Area, to: Area) -> Vec<T> {
            let (w, tw) = (from.width() as usize, to.width() as usize);
            let mut out = Vec::with_capacity(to.height() as usize * tw);
            for r in to.first_row..=to.last_row {
                let at = (r - from.first_row) as usize * w + (to.first_col - from.first_col) as usize;
                out.extend_from_slice(&all[at..at + tw]);
            }
            out
        }
        Cells { kinds: copy(&self.kinds, from, to), bits: copy(&self.bits, from, to), styles: copy(&self.styles, from, to) }
    }
}

/// The smallest area holding both.
fn join(a: Option<Area>, b: Option<Area>) -> Option<Area> {
    match (a, b) {
        (Some(a), Some(b)) => Some(Area::new(
            a.first_row.min(b.first_row),
            a.first_col.min(b.first_col),
            a.last_row.max(b.last_row),
            a.last_col.max(b.last_col),
        )),
        (a, b) => a.or(b),
    }
}

/// A rectangle of cells held in memory: about 13 bytes a cell (more with formulas), with text shared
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
    cells: Cells,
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

const CHUNK_BYTES: usize = 1 << 19;
/// The same for a sheet read into a list.
const LIST_CHUNK_BYTES: usize = 2 << 20;

/// The most cells a grid is made for up front from the area a sheet declares. A file that declares
/// more (or lies about its size) is read into a list first, as before, so a wrong declaration can't
/// ask for a huge grid.
const GRID_UP_FRONT: usize = 1 << 22;

/// A grid filled while reading, for a sheet whose area is known before its cells (a clip, or the
/// area an `.xlsb` or `.xlsx` declares). Saves building a list of every cell first.
struct Grid<'wb> {
    workbook: &'wb Workbook,
    area: Area,
    cells: Cells,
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
        let mut grid = Grid { workbook, area, cells: Cells::new(n), text: std::mem::take(&mut chunk.text), used: None };
        for f in chunk.cells.drain(..) {
            grid.set(f.row, f.col, f.style, f.slot);
        }
        Some(grid)
    }

    fn set(&mut self, row: u32, col: u16, style: u32, slot: Slot) {
        let a = self.area;
        let i = (row - a.first_row) as usize * a.width() as usize + (col - a.first_col) as usize;
        self.cells.set(i, slot, style);
        self.used = join(self.used, Some(Area::new(row, col, row, col)));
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
        for i in (0..self.cells.kinds.len()).filter(|&i| self.cells.kinds[i] != EMPTY) {
            let (row, col) = (a.first_row + (i / w) as u32, a.first_col + (i % w) as u16);
            chunk.cells.push(Found { row, col, style: self.cells.styles[i], slot: self.cells.slot(i) });
        }
    }

    /// The range: over the clip when there is one, otherwise cut down to the cells found (a sheet may
    /// declare a bigger area than it fills).
    fn finish(self, clipped: bool) -> Range<'wb> {
        let target = if clipped { Some(self.area) } else { self.used };
        let cells = match target {
            Some(t) if t == self.area => self.cells,
            None => Cells::default(),
            Some(t) => self.cells.cut(self.area, t),
        };
        Range { workbook: self.workbook, area: target, cells, text: self.text, formulas: None }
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
        if formulas || workbook.is_xls() || workbook.xlsb.is_some() {
            return Self::read_serial(rows, clip, formulas);
        }
        let entry = workbook.archive.entry(part);
        // What the part can hold: the size the package states, which deflate caps at 1,032 times the
        // compressed size. A size the package misstates only changes how the sheet is read.
        let size = entry.map_or(u64::MAX, |e| e.size.min(e.compressed.saturating_mul(1032)));
        let size = usize::try_from(size).unwrap_or(usize::MAX);
        // No more workers than the sheet has chunks: starting a thread costs more than parsing a small sheet.
        let cores = std::thread::available_parallelism().map_or(1, |n| n.get());
        let threads = cores.min(16).min(size / CHUNK_BYTES + 1);
        // A part that can be inflated in pieces is, unless it turns out it can't (or anything else is
        // wrong: the ordinary read then says what).
        if clip.is_none()
            && threads > 3
            && let Some(entry) = entry
            && let Some(pieces) = workbook.archive.pieces(entry)
            && let Ok(Some(range)) = Self::read_grid(workbook.rows_of_part(part)?, None, threads, size, Some((entry, &pieces)))
        {
            return Ok(range);
        }
        if let Ok(Some(range)) = Self::read_grid(rows, clip, threads, size, None) {
            return Ok(range);
        }
        // Something about the sheet is out of the ordinary, or damaged: read it with more care, and let
        // any error come from there.
        let threads = cores.min(16).min(entry.map_or(usize::MAX, |e| usize::try_from(e.size).unwrap_or(usize::MAX)) / LIST_CHUNK_BYTES + 1);
        if threads > 1
            && let Some(range) = Self::read_parallel(workbook.rows_of_part(part)?, clip, threads)?
        {
            return Ok(range);
        }
        // Some row had no number, so rows must be counted in order.
        Self::read_serial(workbook.rows_of_part(part)?, clip, false)
    }

    /// Reads a sheet straight into its grid, for a sheet that says what area it covers (or a clip). The
    /// calling thread inflates and cuts the XML into runs of whole rows; as each run says which rows it
    /// holds, the workers each fill a band of the grid that is theirs alone. With a clip, reading stops
    /// at the clip's last row, and workers are only started once a fair part of the sheet has been read.
    ///
    /// `None` when the sheet is not what it says (cells outside its area, rows out of order or without
    /// numbers, anything between rows): it must then be read another way.
    ///
    /// With `pieces` of the part, some of the workers inflate those, instead of the calling thread.
    fn read_grid(
        mut rows: Rows<'wb>,
        clip: Option<Area>,
        threads: usize,
        size: usize,
        pieces: Option<(&crate::zip::Entry, &[&[u8]])>,
    ) -> Result<Option<Self>> {
        let workbook = rows.workbook_ref();
        rows.start()?;
        let Some(area) = clip.or(rows.dimension()) else { return Ok(None) };
        let width = area.width() as usize;
        let n = area.height() as usize * width;
        // The smallest cell is `<c/>`: a sheet that declares far more cells than it has bytes for is
        // left to be read into a list, so a wrong area can't ask for a huge grid.
        if n > GRID_UP_FRONT.max((size / 4).min(1 << 26)) {
            return Ok(None);
        }
        let mut cells = Cells::new(n);
        let prefix = rows.prefix().to_vec();
        let filler = Filler { styles: &workbook.styles, prefix: &prefix, area, clipped: clip.is_some(), misfit: AtomicBool::new(false) };
        let (job_tx, job_rx) = mpsc::sync_channel::<(usize, Band<'_>)>(threads * 2);
        let job_rx = Mutex::new(job_rx);
        let (done_tx, done_rx) = mpsc::channel::<(usize, Result<Option<Filled>>)>();
        // Buffers go back and forth, so their memory is used again.
        let (spare_tx, spare_rx) = mpsc::channel::<Vec<u8>>();
        let inline_up_to = if threads < 2 {
            usize::MAX
        } else if clip.is_some() {
            CHUNK_BYTES
        } else {
            0
        };
        let mut done: Vec<(usize, Result<Option<Filled>>)> = Vec::new();
        let fits: Result<bool> = std::thread::scope(|s| {
            // The sender must go before the scope waits for the workers, however this ends.
            let job_tx = job_tx;
            let mut threads = threads;
            let mut rows = rows;
            if let Some((entry, pieces)) = pieces {
                let inflaters = (threads / 2).min(pieces.len());
                threads -= inflaters;
                let workers = (0..inflaters).map(|w| {
                    let (tx, rx) = mpsc::sync_channel(2);
                    s.spawn(move || {
                        for i in (w..pieces.len()).step_by(inflaters) {
                            if tx.send(crate::zip::inflate_piece(pieces[i], i + 1 == pieces.len())).is_err() {
                                return;
                            }
                        }
                    });
                    rx
                });
                let source = crate::zip::Joined::new(workers.collect(), entry, pieces.len());
                rows = workbook.rows_of_part(rows.part())?;
                rows.set_source(crate::zip::PartReader::Joined(Box::new(source)));
            }
            let mut own_parser = RowParser::new(&workbook.styles, prefix.clone(), false);
            let mut left = (&mut cells.kinds[..], &mut cells.bits[..], &mut cells.styles[..]);
            let mut next_row = area.first_row;
            // A small sheet comes in one run; the few bytes more let its end show without another read.
            let biggest = CHUNK_BYTES.min(size.saturating_add(64));
            let mut chunk_size = if clip.is_some() { biggest.min(1 << 16) } else { biggest };
            let (mut seen, mut spawned) = (0usize, false);
            for seq in 0.. {
                if filler.misfit.load(Ordering::Relaxed) {
                    return Ok(false);
                }
                let spare = spare_rx.try_recv().unwrap_or_default();
                let Some(xml) = rows.next_chunk(chunk_size, spare, false)? else { break };
                seen += xml.len();
                chunk_size = (chunk_size * 2).min(biggest);
                let Some(last) = last_row_number(&xml, &prefix) else { return Ok(false) };
                if last > area.last_row && clip.is_none() {
                    return Ok(false);
                }
                // The rows up to `last` that no earlier run has had.
                let height = (last.min(area.last_row) + 1).saturating_sub(next_row);
                let (kinds, bits, styles) = left;
                let (kinds, bits, styles) = (
                    kinds.split_at_mut(height as usize * width),
                    bits.split_at_mut(height as usize * width),
                    styles.split_at_mut(height as usize * width),
                );
                left = (kinds.1, bits.1, styles.1);
                let band = Band { xml, first_row: next_row, last, kinds: kinds.0, bits: bits.0, styles: styles.0 };
                next_row += height;
                if seen <= inline_up_to {
                    let (result, xml) = filler.fill(&mut own_parser, band);
                    done.push((seq, result));
                    let _ = spare_tx.send(xml);
                } else {
                    if !spawned {
                        spawned = true;
                        for _ in 0..threads - 1 {
                            let (done_tx, spare_tx, job_rx, filler) = (done_tx.clone(), spare_tx.clone(), &job_rx, &filler);
                            s.spawn(move || {
                                let mut parser = RowParser::new(filler.styles, filler.prefix.to_vec(), false);
                                loop {
                                    let job = job_rx.lock().expect("job queue").recv();
                                    let Ok((seq, band)) = job else { return };
                                    let (result, xml) = filler.fill(&mut parser, band);
                                    let _ = done_tx.send((seq, result));
                                    let _ = spare_tx.send(xml);
                                }
                            });
                        }
                    }
                    if job_tx.send((seq, band)).is_err() {
                        break;
                    }
                }
                if clip.is_some() && last >= area.last_row {
                    break;
                }
            }
            if pieces.is_some() {
                rows.drain()?; // to its checksum
            }
            Ok(true)
        });
        drop((done_tx, job_rx));
        if !fits? {
            return Ok(None);
        }
        done.extend(done_rx);
        done.sort_by_key(|(seq, _)| *seq);
        let mut used: Option<Area> = None;
        let mut text = String::new();
        for (_, result) in done {
            let Some(f) = result? else { return Ok(None) };
            used = join(used, f.used);
            if f.text.is_empty() {
                continue;
            }
            // The band's text joins the rest: move what points into it along.
            let base = (text.len() as u64) << 32;
            if base > 0 {
                let from = (f.first_row - area.first_row) as usize * width;
                for i in from..from + f.rows as usize * width {
                    if cells.kinds[i] == INLINE {
                        cells.bits[i] += base;
                    }
                }
                text.push_str(&f.text);
            } else {
                text = f.text;
            }
        }
        Ok(Some(Grid { workbook, area, cells, text, used }.finish(clip.is_some())))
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
            cells: Cells::new(n),
            text: if whole_text { data.text.clone() } else { String::with_capacity(inline) },
            formulas: None,
        };
        if bounds.is_none() {
            return Ok(range);
        }
        for r in rows {
            for c in r.cells.iter().filter(|c| wanted(r.index, c)) {
                let Some(i) = range.index(r.index, c.col) else { continue };
                let slot = if whole_text { c.slot } else { keep(c.slot, &data.text, &mut range.text) };
                range.cells.set(i, slot, c.style);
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
        let first = rows.next_chunk(LIST_CHUNK_BYTES, Vec::new(), true)?;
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
                next = match rows.next_chunk(LIST_CHUNK_BYTES, Vec::new(), true) {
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
            cells: Cells::new(n),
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
                let slot = match f.slot {
                    Slot::Inline(s, l) => Slot::Inline(s + base, l),
                    other => other,
                };
                range.cells.set(i, slot, f.style);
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
        self.index(row, col).map_or(Value::Empty, |i| self.workbook.value_of(self.cells.slot(i), &self.text))
    }

    /// The value at a position counted from the range's top-left corner: `at(0, 0)` is its first
    /// cell. `Value::Empty` outside the range.
    pub fn at(&self, row: usize, col: usize) -> Value<'_> {
        match self.area {
            Some(a) if row < a.height() as usize && col < a.width() as usize => {
                self.workbook.value_of(self.cells.slot(row * a.width() as usize + col), &self.text)
            }
            _ => Value::Empty,
        }
    }

    /// The shared-string number of a text cell that uses the workbook's string table, or `None`.
    /// Cells with the same number hold the same text, so a caller can make that text once (the Python
    /// bindings make one Python string for all of them).
    #[doc(hidden)]
    pub fn string_id(&self, row: u32, col: u16) -> Option<u32> {
        match self.cells.slot(self.index(row, col)?) {
            Slot::Shared(i) => Some(i),
            _ => None,
        }
    }

    /// The style number of the cell at a sheet position (0, the default style, if there is none).
    /// [`Workbook::number_format`] turns it into a number format code.
    pub fn style(&self, row: u32, col: u16) -> u32 {
        self.index(row, col).map_or(0, |i| self.cells.styles[i])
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
        self.cells.kinds.iter().enumerate().filter(|(_, kind)| **kind != EMPTY).map(move |(i, _)| {
            (a.first_row + (i / w) as u32, a.first_col + (i % w) as u16, self.workbook.value_of(self.cells.slot(i), &self.text))
        })
    }

    /// Each row as a vector of values, top to bottom, every row as wide as the range. Allocates a
    /// vector for each row.
    pub fn rows(&self) -> impl Iterator<Item = Vec<Value<'_>>> + '_ {
        let w = self.width();
        (0..self.height()).map(move |r| (0..w).map(|c| self.at(r, c)).collect())
    }
}

/// A run of rows to parse, and the part of the grid its rows go in: from `first_row`, as many rows as
/// the slices have room for. `last` is the number of the run's last row.
struct Band<'g> {
    xml: Vec<u8>,
    first_row: u32,
    last: u32,
    kinds: &'g mut [u8],
    bits: &'g mut [u64],
    styles: &'g mut [u32],
}

/// What a band held.
struct Filled {
    first_row: u32,
    rows: u32,
    used: Option<Area>,
    text: String,
}

/// What every worker filling bands of one grid shares.
struct Filler<'a> {
    styles: &'a super::styles::Styles,
    prefix: &'a [u8],
    area: Area,
    clipped: bool,
    /// Set once a band did not fit, so the rest of the sheet is not read for nothing.
    misfit: AtomicBool,
}

impl Filler<'_> {
    /// Parses a band into its part of the grid; `None` if a row or cell does not belong there. Gives the
    /// XML's buffer back to be used again.
    fn fill(&self, parser: &mut RowParser<'_>, mut band: Band<'_>) -> (Result<Option<Filled>>, Vec<u8>) {
        let xml = std::mem::take(&mut band.xml);
        let result = self.fill_from(parser, band, &xml);
        if matches!(result, Ok(None)) {
            self.misfit.store(true, Ordering::Relaxed);
        }
        (result, xml)
    }

    fn fill_from(&self, parser: &mut RowParser<'_>, band: Band<'_>, xml: &[u8]) -> Result<Option<Filled>> {
        let area = self.area;
        let width = area.width() as usize;
        let rows = (band.kinds.len() / width) as u32;
        let mut text = String::new();
        let mut used: Option<Area> = None;
        let mut parsed = 0;
        let mut before: Option<u32> = None;
        for row in split_rows(xml, self.prefix) {
            parsed += row.len();
            let index = parser.parse_row(row)?;
            if parser.unnumbered || index > band.last || before.is_some_and(|b| index <= b) {
                return Ok(None);
            }
            before = Some(index);
            if self.clipped && (index < area.first_row || index > area.last_row) {
                continue;
            }
            if index < band.first_row {
                return Ok(None);
            }
            let start = (index - band.first_row) as usize * width;
            let (Some(kinds), Some(bits), Some(styles)) = (
                band.kinds.get_mut(start..start + width),
                band.bits.get_mut(start..start + width),
                band.styles.get_mut(start..start + width),
            ) else {
                return Ok(None);
            };
            let mut cols: Option<(u16, u16)> = None;
            for c in parser.cells.iter().filter(|c| c.slot != Slot::Empty) {
                if c.col < area.first_col || c.col > area.last_col {
                    if self.clipped {
                        continue;
                    }
                    return Ok(None);
                }
                let i = usize::from(c.col - area.first_col);
                (kinds[i], bits[i]) = pack(keep(c.slot, &parser.text, &mut text));
                styles[i] = c.style;
                // Cells are in column order.
                cols = Some((cols.map_or(c.col, |(first, _)| first), c.col));
            }
            if let Some((first, last)) = cols {
                used = join(used, Some(Area::new(index, first, index, last)));
            }
        }
        // Rows are all there is, bar the odd line break.
        if parsed != xml.len() && between_rows(xml, self.prefix) {
            return Ok(None);
        }
        Ok(Some(Filled { first_row: band.first_row, rows, used, text }))
    }
}

/// True when a run of rows has anything but white space between its rows.
fn between_rows(xml: &[u8], prefix: &[u8]) -> bool {
    let base = xml.as_ptr() as usize;
    let mut at = 0;
    for row in split_rows(xml, prefix) {
        let start = row.as_ptr() as usize - base;
        if !xml[at..start].iter().all(u8::is_ascii_whitespace) {
            return true;
        }
        at = start + row.len();
    }
    !xml[at..].iter().all(u8::is_ascii_whitespace)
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::zip::{Item, NewPart, write_package};

    /// A workbook of one sheet with this XML for its `sheetData`, and the area it declares.
    fn book(dimension: &str, rows: &str) -> Workbook {
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let part = |name: &str, xml: String| Item::New(NewPart::whole(name, xml.into_bytes()));
        let bytes = write_package(
            vec![
                part(
                    "_rels/.rels",
                    format!("<Relationships><Relationship Id=\"a\" Type=\"{rel}/officeDocument\" Target=\"wb.xml\"/></Relationships>"),
                ),
                part("wb.xml", format!("<workbook xmlns:r=\"{rel}\"><sheets><sheet name=\"S\" r:id=\"a\"/></sheets></workbook>")),
                part(
                    "_rels/wb.xml.rels",
                    format!("<Relationships><Relationship Id=\"a\" Type=\"{rel}/worksheet\" Target=\"s.xml\"/></Relationships>"),
                ),
                part("s.xml", format!("<worksheet>{dimension}<sheetData>{rows}</sheetData></worksheet>")),
            ],
            6,
            None,
        );
        Workbook::from_bytes(bytes.unwrap()).unwrap()
    }

    fn numbered(rows: std::ops::Range<u32>) -> String {
        rows.map(|r| format!("<row r=\"{0}\"><c r=\"A{0}\"><v>{0}</v></c><c r=\"C{0}\" t=\"str\"><v>text {0}</v></c></row>", r + 1))
            .collect()
    }

    /// The grid holds what `rows` gives.
    fn check(book: &Workbook) {
        let range = book.range("S").unwrap();
        let mut rows = book.rows("S").unwrap();
        let mut cells = Vec::new();
        while let Some(row) = rows.next_row().unwrap() {
            cells.extend(row.cells().filter(|c| c.value != Value::Empty).map(|c| (row.index, c.col, format!("{:?}", c.value))));
        }
        assert_eq!(range.cells().map(|(r, c, v)| (r, c, format!("{v:?}"))).collect::<Vec<_>>(), cells);
    }

    #[test]
    fn sheets_that_declare_the_wrong_area_or_none() {
        // Big enough for several runs of rows, and for the workers to start.
        for n in [3, 60_000] {
            let rows = numbered(0..n);
            for dimension in ["", "<dimension ref=\"A1\"/>", "<dimension ref=\"A1:XFD1048576\"/>", "<dimension ref=\"A1:C99999\"/>"] {
                let b = book(dimension, &rows);
                check(&b);
                assert_eq!(b.range("S").unwrap().area(), Some(Area::new(0, 0, n - 1, 2)));
            }
        }
    }

    #[test]
    fn rows_without_numbers_and_rows_out_of_order() {
        let tail = "<row><c><v>7</v></c></row>";
        for n in [3, 60_000] {
            let b = book("<dimension ref=\"A1:C70000\"/>", &(numbered(0..n) + tail));
            check(&b);
            assert_eq!(b.range("S").unwrap().get(n, 0), Value::Number(7.0));
            let b = book("<dimension ref=\"A1:C70000\"/>", &(numbered(10..n + 10) + &numbered(0..5)));
            assert_eq!(b.range("S").unwrap().get(4, 0), Value::Number(5.0));
        }
    }

    #[test]
    fn a_block_is_read_without_the_rows_below_it() {
        // The last row is damaged: reading the block never gets there.
        let rows = numbered(0..60_000) + "<row r=\"60001\"><c><v>1</row>";
        let b = book("<dimension ref=\"A1:C60001\"/>", &rows);
        let range = b.range_in("S", Area::new(1, 1, 2, 4)).unwrap();
        assert_eq!(range.area(), Some(Area::new(1, 1, 2, 4)));
        assert_eq!(range.cells().collect::<Vec<_>>(), [(1, 2, Value::Text("text 2")), (2, 2, Value::Text("text 3"))]);
        assert!(b.range("S").is_err());
    }

    #[test]
    fn a_sheet_inflated_in_pieces() {
        let b = book("<dimension ref=\"A1:C60000\"/>", &numbered(0..60_000));
        let entry = b.archive.entry("s.xml").unwrap();
        // `write_package` compresses a big part in pieces of 1 MB.
        assert!(b.archive.pieces(entry).unwrap().len() > 2);
        check(&b);
    }
}
