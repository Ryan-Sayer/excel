# Changelog

All notable changes to this crate are written here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the crate follows
[Semantic Versioning](https://semver.org/spec/v2.0.0.html) (before 1.0, a change that breaks the API
bumps the minor number).

## [Unreleased]

## [0.4.6] - 2026-12-24

### Changed

- **Reading `.xlsx`:** a sheet is parsed straight into its grid, a big shared string table is read by
  several threads, and a sheet compressed in pieces (as this crate writes them) is inflated by several
  threads. Small workbooks take smaller buffers and fewer threads. What is read is the same.
- **`Range`** takes about 13 bytes a cell instead of 20.
- **`range_in`** stops at the last row of the area on big sheets too, as it did on small ones, so damage
  further down a sheet no longer makes it fail.
- **Writer and editor:** less work for each part and each untouched row. Files come out byte for byte as
  before.

### Fixed

- **Editor:** appending to a table now takes over blank rows saved under it (a row with only a height, or
  cells with a style and no value, as Excel leaves them) instead of refusing. A value or formula under
  the table still stops the append.
- **Editor and writer:** the last step before a sheet's rows are written checks that row numbers only
  increase and that each cell sits in its row, in column order, once. A sheet that fails (an input with
  repeated or backwards rows, for example) is an error and no file is written. Files that were already
  fine come out byte for byte as before.

## [0.4.5] - 2026-12-13

### Added

- **Data bars and colour scales:** `Worksheet::data_bars` puts a bar in each cell as long as its value
  is against the range's smallest and largest; `Worksheet::colour_scale` fills each cell with a colour
  for its value, from two or three colours.
- **Sparklines:** `Worksheet::add_sparklines` with `Sparklines` (line, column or win/loss), small charts
  inside one cell each, with their own colours for negative, high, low, first and last points, and
  a scale that can start at zero.
- `.xls` and `.ods` refuse a workbook that has either, naming it.
- `Format::unlocked`: a cell that stays open to typing on a protected sheet (a box to fill in or a
  dropdown to choose from).

## [0.4.4] - 2026-12-11

### Changed

- **The writer uses less memory:** each cell is held in 24 bytes instead of 40 until the workbook is
  written, each distinct text is kept once (it was kept twice), compressed pieces give back the room
  they didn't use, and the shared string table is sized up front. On a made-up 1M-cell sheet the heap
  peak while saving fell from 81 MB to 55 MB, and writing got a little faster. The files written are
  byte for byte the same as before.

## [0.4.3] - 2026-12-11

### Changed

- **Reading a whole sheet on one thread** (`.xlsb`, small `.xlsx` sheets, `range_in`) fills the grid
  directly when the area is known after the first row (the clip, or the area the sheet declares),
  instead of listing every cell first, and keeps shared strings as references into the workbook's
  table instead of copying their text. A wrong declared area is still only a hint.
- **Faster `.xlsx` writing, smaller files:** a cell that follows straight on from the one before it
  is written without its `r` address (it is optional, and readers count on from the last cell), so
  sheet XML is about a third smaller and compresses much better. Numbers are written without an
  allocation each, and text is looked up with a faster hash (`foldhash`). Cells after a gap, and the
  first cell of a row that doesn't start in column A, still carry their address.

## [0.4.2] - 2026-12-11

### Added

- **Reading data validations:** `Workbook::data_validations(sheet)` gives each rule's kind, operator,
  cells (`sqref`), formulas, error style and messages, prompt and blank setting, as a new
  `Validation`, from `.xlsx` and `.xlsm` files (rules in Excel's `x14` extension included). Python:
  `book.data_validations(sheet)`.
- **Editor: new tables** with `Editor::add_table(sheet, NewTable::new(name, area))`: column names
  from the header row (or given), a free table id, and the table part, relationship, content type and
  `tableParts` entry Excel needs. Clashing names and areas are refused. A new table can be appended to.
- **Editor: defined names** with `Editor::define_name(name, refers_to, sheet)` and
  `Editor::remove_name(name, sheet)`, kept in Excel's order; `Editor::defined_names()` lists them.
- **Editor: data validations** with `Editor::add_data_validation(sheet, rule)`, taking the writer's
  `DataValidation`, placed in schema order and counted.
- `write::DataValidation::allow_blank(bool)`, for rules that refuse empty cells.
- Python: `Editor.add_table()`, `define_name()`, `remove_name()`, `add_data_validation()` and
  `defined_names`.

## [0.4.1] - 2026-12-10

### Fixed

- **.xlsb:** reading a big sheet no longer panics when a record's header lands across the edge of the
  read window.
- **.xls written over about 3.5 MB** are now compound files of version 3 with DIFAT sectors, as Excel
  writes them, so every reader opens them (version 4 files were refused by some).

### Changed

- **.xls reading** streams cells straight into rows and copies a record only when it continues into
  another, so whole sheets read with far less copying.
- **.ods reading** inflates `content.xml` a piece at a time instead of whole, reads each cell's attributes
  in one pass and unescapes text only when it is used: less memory and less work per cell.

## [0.4.0] - 2026-12-10

### Added

- **Borders one edge at a time:** `Format::border_top`, `border_left` and `border_right`, beside
  `border_bottom`. A one-edge border wins over `border` on its edge. Written to `.xlsx`, `.xls` and `.ods`.
- **Printing:** `Worksheet::set_landscape`, `set_portrait`, `set_paper` (`Paper::A4`, `Letter`, …),
  `fit_to_pages`, `set_margins`, `center_horizontally`, `center_vertically`, `set_header` and
  `set_footer` (Excel's `&P`/`&N` codes).
- **`Worksheet::protect`**: locks a sheet against typing, with no password; filters and sorting still work.
- **`Workbook::set_made_at`**: the moment the file says it was made, so writing the same workbook twice
  gives the same bytes.

## [0.3.0] - 2026-12-05

### Added

- **`FileFormat`** says what kind of file a workbook is: `Workbook::format()` tells you what a file was
  read as (worked out from its contents), and `write::Workbook::save_as` / `to_bytes_as` choose what
  to write.
- **`.xlsb` (Excel binary workbook) reading**, through the same `open`, `rows`, `range` and
  `range_with_formulas`: values, dates, number formats, merged cells, defined names, the 1904 date
  system and formula text. Rows stream like an `.xlsx`. Password-protected `.xlsb` files open with
  their password. Tables are not read, and `Editor` refuses `.xlsb`.
- **OpenDocument (`.ods`) reading and writing.** Reading (packaged `.ods` and flat `.fods`) gives
  values, dates, formulas as Excel shows them, number formats, merged cells, hidden sheets and named
  ranges. `save_as(path, FileFormat::Ods)` writes values, formulas, number formats, fonts, fills,
  borders, alignment, merges, sizes, hidden rows, columns and sheets, names and freeze panes; what an
  `.ods` cannot hold (tables, charts, pictures, validation, conditional formatting, notes, links) is
  refused by name rather than dropped.
- **`.xls` writing.** `save_as(path, FileFormat::Xls)` writes an Excel 97–2003 workbook: values, dates,
  number formats, fonts, fills, borders, alignment, merges, sizes, hidden rows, columns and sheets,
  frozen panes, zoom, tab colours, defined names, document properties, and formulas with their
  results (about 250 functions, plus `IFERROR`, `SUMIFS`, `COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS` and the
  Analysis ToolPak ones). Functions `.xls` doesn't have (`XLOOKUP`, `FILTER`, `LET`...), dynamic arrays,
  table references and the features the format can't hold are refused by name; so is anything past
  65,536 rows or 256 columns. Checked in Excel.
- **Formula text and defined names from `.xls`.** `range_with_formulas` and `Rows::with_formulas` now
  give an `.xls` cell's formula as text, the same way as for an `.xlsx`, and `defined_names` lists its
  names. The text is only built when formulas are asked for.
- **Excel 5.0 and 95 `.xls` files** (BIFF5) are read: values, dates, number formats, names and formula
  text, with text decoded by the file's code page (Windows-1252, 1250, 1251). Excel 2.x–4.0 files are
  still refused.
- **Saving with a password.** `write::Workbook::save_with_password` / `to_bytes_with_password`,
  `Editor::save_with_password` / `to_bytes_with_password`, and `excel::encrypt` for any `.xlsx` or
  `.xlsm`. Agile encryption (AES-256, SHA-512), as Excel 2010 and later write it, with the integrity
  check Excel verifies.
- `Editor::has_password` and `Editor::remove_password`.
- **CSV and TSV.** `Workbook::from_csv` and `Workbook::open_csv` read delimited text into a one-sheet
  workbook (`FileFormat::Csv`), with `CsvOptions`: delimiter (found automatically from `,` `;` tab
  and `|`, or fixed), quote, type inference (numbers, booleans, ISO dates; IDs with leading zeros and
  long digit strings stay text), decimal comma, and encoding (UTF-8 with or without a mark, UTF-16,
  Windows-1252 fallback). `Workbook::open` and `from_bytes` now read clearly delimited text and UTF-16
  text with a byte order mark as CSV instead of refusing it; HTML and unclear text are still refused.
  More than 1,048,576 rows or 16,384 columns is `Error::Invalid`.
- `Range::to_csv` and `Range::write_csv`, with `CsvWriteOptions`: delimiter, quote, quoting style,
  line ending, UTF-8 byte order mark (`CsvWriteOptions::for_excel`), date format, decimal comma and an
  opt-in guard against CSV formula injection. Works for ranges read from every input format.
- `write::Workbook::to_bytes_as(FileFormat::Csv)` for a one-sheet workbook, and
  `sheet_to_csv_bytes` and `save_sheet_csv` to pick a sheet and the options.
- A guide chapter, "CSV and TSV".

### Changed

- **An `Editor` opened with a password now saves with it.** `save` and `to_bytes` lock the edited
  workbook again with the password it was opened with, so editing never unlocks a file by accident.
  Call `Editor::remove_password` first to save it unlocked (the old behaviour).
- calamine is no longer a dev-dependency. The tools and tests that check this crate against it moved
  to `compare/`, an unpublished crate in the same repository.

## [0.2.1] - 2026-12-03

### Security

- A part read whole (shared strings, styles, the workbook, tables, a sheet the editor rewrites) may
  inflate to at most 1 GiB. Before, a small crafted `.xlsx` (a ZIP bomb) could ask for many
  gigabytes and take the process down.
- Reading a sheet row by row refuses a row, or the text after the cells, that grows past 1 GiB.
- A crafted `.xls` header could make the reader ask for gigabytes up front for a tiny stream, which
  aborts the process; the allocation is now bounded by the data actually in the file.

## [0.2.0] - 2026-12-03

Everything since 0.1.1.

### Breaking changes

- **Cell errors are a type.** `Value::Error` and `write::CellValue::Error` now hold a `CellError`
  instead of text, so you match `CellError::NotAvailable` rather than compare `"#N/A"`. It covers
  every error Excel writes (`#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`,
  `#GETTING_DATA`, `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#CONNECT!`, `#BUSY!`, `#UNKNOWN!`,
  `#EXTERNAL!` and `#PYTHON!`). `as_str()`, `Display` and `FromStr` give the text back. An error
  spelling the crate does not know still reads as `#VALUE!`.
- `SheetInfo` has a new public field, `kind`, and `Error` has a new variant, `Deserialize`
  (`Error` is `#[non_exhaustive]`, so a `match` with a `_` arm is unaffected).

### Added

- **Password-protected workbooks** (the `encryption` feature, on by default): `Workbook::open_with_password`,
  `Workbook::from_bytes_with_password`, `Editor::open_with_password` (saves without the password)
  and `excel::decrypt`. Reads Agile and Standard encrypted `.xlsx`/`.xlsm` and RC4 / RC4 CryptoAPI
  `.xls`; Excel's default `VelvetSweatshop` password is tried automatically. New
  `Error::WrongPassword`.

#### Reading

- **Sheet kinds.** `SheetInfo::kind` says whether a tab is a worksheet, a chart sheet, a dialog sheet,
  an Excel 4 macro sheet or a VBA module (`SheetKind`), and `SheetInfo::is_worksheet()` tests for
  cells. Asking for the rows or range of any other kind is an `Error::Unsupported`.
- **Merged cells.** `Workbook::merged_cells(sheet)` for `.xlsx` and `.xls`. It reads only what comes
  after the cell data, so it keeps little in memory and is never part of `rows()` or `range()`.
- **Partial reads.** `Workbook::range_in(sheet, area)` reads only the cells inside an `Area`, skipping
  other rows as it goes, and gives a grid covering exactly that area.
- **Any reader.** `Workbook::from_reader` opens a workbook from anything that implements `Read`.
- **`Range::cells()`** lists every cell with something in it as `(row, col, value)`.
- **Rows into your own types with serde** (the `serde` feature): `Range::deserialize` takes the heading
  row as field names, and `&str` fields borrow from the workbook instead of copying.
  `Row::headings` and `Row::deserialize` do the same while streaming a sheet too big for memory.
  `Error::Deserialize` names the row (as Excel numbers it) and the column.
- **chrono dates** (the `chrono` feature): `Value::as_datetime`, `as_date`, `as_time` and
  `as_duration`, and `date::to_chrono` and `date::to_chrono_duration`.
- **XML Spreadsheet 2003.** The plain-XML format that bank, payroll and accounting exports often save
  with an `.xls` name now reads through the same `open`, `rows` and `range` as an `.xls`: values,
  dates, number formats, merged cells and hidden sheets. Formulas (stored in R1C1 form) and defined
  names are not read.
- **A text file with an Excel name** (CSV, tab-separated, HTML) now gives an `Error::Unsupported` that
  says it is plain text, instead of "no end of central directory".

#### Writing

- **Hyperlinks** (`Worksheet::hyperlink`, `Hyperlink`): web, email, file, or a place in the workbook,
  with display text and a tip. Without a format a link looks like a link.
- **Notes** (`Worksheet::note`, `Note`), with an author and a size.
- **Autofilter** on a plain range (`Worksheet::autofilter`). Excel's hidden `_xlnm._FilterDatabase` name
  is written for it.
- **Rich text** (`Worksheet::write_rich`): pieces of one cell in different fonts.
- **Pictures** (`Image`, `Worksheet::insert_image`): PNG, JPEG and GIF, sized from the file header,
  with scale, size, offset and alt text. Identical pictures are stored once.
- **Charts** (`Chart`, `ChartKind`, `Series`, `Grouping`, `Legend`, `Worksheet::insert_chart`):
  column, bar, line, pie, doughnut, scatter and area; plain, stacked or percent stacked; with titles,
  axis titles, legend position, series names and colours, size, offset and alt text.
- Each sheet now keeps one list of relationships that tables, links, notes and drawings all add to.

#### Documentation and tooling

- **A guide in the crate docs** (`excel::guide`), with a chapter for each job, and every public item
  documented with examples that run as documentation tests.
- A fuller README, and `examples/README.md` listing every example.
- **Fuzzing.** `fuzz/` has four cargo-fuzz targets (`open`, `sheet_parts`, `edit`, `formula`) seeded
  from made-up workbooks, and `.github/workflows/fuzz.yml` runs each on demand and every Sunday.
- `examples/survey.rs` reads every workbook under a folder with this crate and calamine, compares
  every cell and tries an edit round trip in memory.
- Examples `bench_read`, `bench_write`, `write_features`, `write_drawings` and `write_edge_cases`.
- CI checks every feature.

### Fixed

#### Reading (from bug reports against calamine; `tests/from_calamine.rs`)

- The 1904 date flag was lost when an extension repeated the `workbookPr` element.
- A sheet with a few cells very far apart (a stray value in `XFD1048576`) made `range` ask for billions
  of cells and abort. It now refuses with an error that points to `rows` and `range_in`.
- Text in `<v>` of an inline string, and CDATA inside `<v>`, are read.
- Relationship targets with backslashes and part names with a leading slash resolve.
- UTF-16 XML parts are read.
- Huge date serials are clamped, and crafted references no longer overflow.
- `range_in` refuses a back-to-front `Area` with a clear error, and `Area::height`/`width` no longer
  panic on one.
- A long number format used by thousands of styles is stored once.
- Cell records inside an `.xls` chart are no longer read as cells.
- A time just under a whole second reads as the second it displays.
- Number formats that only look like dates no longer make numbers into dates.
- Strict Open XML workbooks, a workbook part not called `workbook.xml`, and a minimal package with the
  workbook at the root open.

#### Writing (from bug reports against rust_xlsxwriter; `tests/from_xlsxwriter.rs`)

- U+FFFE, U+FFFF and control characters in text and attributes are escaped, so the XML stays legal.
- Table headings holding tabs, returns or `_x000D_` text match their header cells.
- A table that is only a heading row, a table name that reads as a cell or R1C1 reference, a table
  name used twice in a workbook, an empty heading, and a table area that is back to front are refused.
- NaN and infinity as a formula's cached result are refused.
- Limits count UTF-16 code units, so emoji count twice: text in cells, notes, rich text and sheet
  names.
- Sheet names that need quotes in chart ranges are quoted; a name local to a sheet uses the right
  zero-based sheet number.
- Overlapping merges, and merges over tables, are refused. So are data validation lists and messages
  over Excel's limits, formulas over 8,192 characters, font names over 31 characters, number formats
  over 255, and a workbook with every sheet hidden.
- Column widths and formats no longer spread to neighbouring columns or past the last column; row
  heights and formats on rows with no cells are kept; font sizes that are not numbers are ignored.
- Newer functions typed in lower case still get their `_xlfn.` prefix.
- Note shape numbers no longer collide across sheets or past 1,024 notes on a sheet; more than 65,530
  links on a sheet are refused; truncated or looping pictures are errors, not panics or hangs.
- Writing a workbook twice is an error, where it used to give empty sheets without a word.
- `write::Workbook::save` writes to a temporary file and swaps it in, as the editor does, so a crash
  halfway never leaves half a workbook.
- One escaping module now serves the writer and the editor.

#### Editing (from bug reports against umya-spreadsheet; `tests/from_umya_spreadsheet.rs`)

- The editor refuses NaN and infinity, text over 32,767 characters (counted in UTF-16, as Excel
  does), formulas over 8,192 characters, and cells outside the sheet.
- `Editor::set_cell` matches sheet names ignoring case, as Excel does, and refuses chart sheets.
- `NewValue` converts from `i32` and `u32`.
- New cells keep the namespace prefix of a sheet that uses one (`x:`).
- New cells take the style of their row or column, as typing in Excel does.

#### Found by fuzzing (`tests/fuzz_regressions.rs`)

- `formula::to_file` sliced backwards on a formula cut off right after `[@`, and stepped past the end
  on a structured reference ending in its `'` escape.
- The editor underflowed on a row numbered `r="0"`, a huge row number overflowed the next one, and
  the editor sliced an empty string when `workbook.xml`'s `<calcPr` had no closing `>`. It now also
  turns on `fullCalcOnLoad` that was written with single quotes.

### Changed

- `[package.metadata.docs.rs]` passes `--cfg docsrs`, so docs.rs labels items that need a feature.

## [0.1.1] - 2026-12-03

### Changed

- The README and docs no longer compare speed with other crates.
- Crates are published to crates.io from the release workflow, and the README has crates.io and
  docs.rs badges.

## [0.1.0] - 2026-12-03

First release, published as `excel`.

### Added

- **Read** `.xlsx` and `.xlsm`: values, dates (with the 1904 system), formulas (shared formulas spelled
  out for each cell), tables, defined names. `Workbook::rows` streams a sheet in constant memory;
  `Workbook::range` reads a whole sheet into a grid on every core.
- **Read Excel 97–2003 `.xls`** (BIFF8) through the same `Workbook`, `rows` and `range`: values, dates,
  sheet names. A password-protected `.xls` is `Error::Encrypted`, and Excel 5.0/95 files are refused
  by name. Checked against calamine on 271 real workbooks (937,569 cells).
- **Write** new workbooks: formats, tables with calculated columns, dynamic-array formulas,
  conditional formatting and data validation, frozen panes, column widths and row heights, defined
  names, hidden sheets. Sheets are built and compressed on every core. Formulas are written the way
  Excel shows them; the `_xlfn.`, `[#This Row]`, `ANCHORARRAY`, `_xleta.` and `_xlpm.` spellings the file
  format needs are added for you.
- **Edit** an existing workbook in place: append rows to a table (copying column styles and formulas
  from the rows above, growing the table and conditional formats) or set cells, rewriting only the
  rows that change and copying every other part exactly. Saving is atomic.
- `formula::to_file`, `to_display`, `shift`, `has_relative_reference` and `can_share`; the `date`
  module; the `cell` module and `Area`; `is_open_in_excel`.
- Dual licence, MIT or Apache-2.0.

[Unreleased]: https://github.com/Ryan-Sayer/excel/compare/v0.4.6...HEAD
[0.4.6]: https://github.com/Ryan-Sayer/excel/compare/v0.4.5...v0.4.6
[0.4.5]: https://github.com/Ryan-Sayer/excel/compare/v0.4.4...v0.4.5
[0.4.4]: https://github.com/Ryan-Sayer/excel/compare/v0.4.3...v0.4.4
[0.4.3]: https://github.com/Ryan-Sayer/excel/compare/v0.4.2...v0.4.3
[0.4.2]: https://github.com/Ryan-Sayer/excel/compare/v0.4.1...v0.4.2
[0.4.1]: https://github.com/Ryan-Sayer/excel/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/Ryan-Sayer/excel/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/Ryan-Sayer/excel/compare/v0.2.1...v0.3.0
[0.2.1]: https://github.com/Ryan-Sayer/excel/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/Ryan-Sayer/excel/compare/v0.1.1...v0.2.0
[0.1.1]: https://github.com/Ryan-Sayer/excel/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/Ryan-Sayer/excel/releases/tag/v0.1.0
