# Performance and memory

This chapter explains how the crate reads, writes and edits, so you can choose the right call and
predict how much memory a job needs. It makes no promises about speed: how fast it goes depends on
your machine and your files. To measure your own, see [Measuring](#measuring).

## Reading

### What opening does

[`Workbook::open`](crate::Workbook::open), [`from_bytes`](crate::Workbook::from_bytes) and
[`from_reader`](crate::Workbook::from_reader) read the **whole file into memory**, then read the
package's index, the shared strings table and the styles. No sheet is read yet. The file stays in
memory for as long as the `Workbook` does, because sheets are inflated from it on demand.

So the memory a `Workbook` holds is about the size of the file, plus the shared strings and styles.
Open a file **once** and read as many sheets as you like from it.

### `rows`: one row at a time, flat memory

[`Workbook::rows`](crate::Workbook::rows) inflates the sheet's XML about a megabyte at a time and
parses each complete `<row>` as soon as it is whole. The buffers a row uses are reused for the
next one, so memory stays flat however big the sheet is. It runs on the thread that calls it.

Use it when:

- the sheet is too big to hold as a grid;
- you only need one pass (totals, counts, "find the first row where...");
- you want to stop early;
- you stream rows into something else (a database, a file).

A [`Row`](crate::Row) borrows from the reader, so read what you need before asking for the next row.
Text comes out as `&str` borrowed from the reader's buffers or from the shared strings: nothing is
copied unless you copy it.

### `range`: the whole sheet, on every core

[`Workbook::range`](crate::Workbook::range) reads a whole sheet into a grid. For a values-only
read of an `.xlsx` it uses every core (up to 16): one thread inflates the XML and cuts it into runs of
whole rows of about 512 KiB, and the other threads parse those runs at the same time, each straight into
its own part of the grid. You get the same grid as a single-threaded read would give. A sheet this crate
wrote can also be inflated by several threads at once, because the writer compresses it in pieces that
can be read apart; most other programs compress a sheet in one go. A small sheet is read on the calling
thread alone.

The reader falls back to a single thread when:

- you ask for formulas ([`range_with_formulas`](crate::Workbook::range_with_formulas));
- the machine has one core;
- the file is an `.xls` or XML Spreadsheet 2003 file (those are read whole when opened);
- some row in the sheet has no row number, so rows must be counted in order.

The grid is **about 13 bytes for every cell in the used area**, empty or not (9 for the value and
4 for the style), plus the text of cells that hold their own text. With formulas it is 16 bytes more
for each cell. Text that comes from the shared strings table is not copied: it points into it.

`range` is the quickest way to read a sheet that fits in memory and gives random access by
`(row, col)`. Because the grid holds the whole used area, a sheet that is mostly empty but reaches
far away is expensive.

### The sparse-sheet guard

A sheet with a stray value in `A1` and another in `XFD1048576` has an area of 17 billion cells. A grid
for that would need hundreds of gigabytes, so `range` refuses: when the area is over 67 million cells
(2^26) and fewer than one in 64 cells holds anything, it returns
[`Error::Unsupported`](crate::Error::Unsupported) naming the area, instead of trying and aborting.
`rows` reads such a sheet without trouble, and so does [`range_in`](crate::Workbook::range_in) on the
part that matters.

### `range_in`: only the part you want

[`Workbook::range_in`](crate::Workbook::range_in) holds only the cells inside the area you give, so
its memory is the size of that area, not the sheet. Reading stops at the area's last row, so a block near
the top of a huge sheet costs little; for one further down, the rows above it are still read to get
there. What is below the block is not looked at, so damage there goes unnoticed.

### Choosing

| You have | Use |
| --- | --- |
| A sheet that fits in memory, and you want to look cells up | `range` |
| A sheet too big to hold, one pass over its rows | `rows` |
| A huge sheet where you need a block of it | `range_in` |
| A sheet whose used area is far larger than its data | `rows`, or `range_in` |
| Structs from a sheet that fits | [`Range::deserialize`](crate::Range::deserialize) |
| Structs from a huge sheet | `rows` with [`Row::deserialize`](crate::Row::deserialize) |
| Formulas for a sheet that fits | `range_with_formulas` |
| Formulas while streaming | `rows(...)?.with_formulas(true)` |
| Many sheets | One `Workbook`, a call for each sheet |

Formulas cost extra, so leave them off unless you need them: they are read on one thread, and every
cell with a formula carries its text.

### Tips for reading

- Borrow instead of copying: use `&str` in serde structs and match `Value::Text(&str)`.
- Keep the `Workbook` alive and open the file once.
- Check `Row::is_empty` and use `row.index`: rows with no cells are skipped by `next_row`.
- For huge files over a network, stream the bytes to disk or memory first; the crate needs the whole
  file before it reads any of it.

## Writing

[`write::Workbook`](crate::write::Workbook) keeps every cell you write in memory until you save, then
builds the file. Sheets are turned into XML in chunks of 40,000 cells, and **the chunks are built and
compressed on every core**. The file is built in memory and handed to `save` or `to_bytes` whole.

So memory is about the size of your cells plus the size of the finished file. A sheet with millions of
cells needs hundreds of megabytes; there is no streaming writer yet.

- Text is stored once for each sheet however many cells repeat it, and once in the file's shared string
  table across sheets.
- Cells can be written in any order. They are sorted when the file is built, so there is nothing to
  gain by sorting them yourself.
- Formats are kept once each: `add_format` of the same format returns the same id.
- A run of identical formulas down a column is stored once
  ([`set_shared_formulas`](crate::write::Workbook::set_shared_formulas), on by default), which makes
  the file smaller and quicker for Excel to open.
- [`set_compression`](crate::write::Workbook::set_compression) trades size for time: level 1 is the
  fastest, 9 the smallest, 6 (the default) is what Excel uses.
- A picture used twice is stored once.

## Editing

[`Editor`](crate::Editor) reads the whole file into memory, like the reader. It then:

- inflates **only the sheets it changes** (and the table definitions it changes), and changes only
  the rows that need it;
- copies every other part **without decompressing it**;
- writes the new package, compressing the parts it rewrote.

So the time is mostly the size of the file plus the size of the sheets you touched, and the memory is
the file plus those sheets' XML. Appending a row to a table in a huge workbook costs far less than
re-saving it from Excel, because the other sheets are not read at all.

Everything is held in memory, and [`save`](crate::Editor::save) builds the whole new file before it
writes, so it needs room for the old and the new file at once.

## Measuring

Two examples time the crate on a made-up workbook, or on your own files:

- `examples/bench_read.rs` times `Workbook::rows` and `Workbook::range` on every sheet of the files you
  give it (and can run the same read with another reader beside it, if you want to compare on your own
  data).
- `examples/bench_write.rs` times building and saving a 300,000-row, 8-column workbook in memory.

Run them in release mode, because debug builds are far slower:

```sh
cargo run --release --example bench_read -- my-big-file.xlsx
cargo run --release --example bench_write
```

They print the median of several runs. Numbers from one machine say little about another, so measure on
the files and hardware you care about.
