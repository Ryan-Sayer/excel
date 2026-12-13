# excel

[![crates.io](https://img.shields.io/crates/v/excel.svg)](https://crates.io/crates/excel) [![docs.rs](https://img.shields.io/docsrs/excel)](https://docs.rs/excel)

Read, write and edit Excel workbooks in Rust. Pure Rust, no Office needed.

I built this because I needed to build and update a big workbook from Rust instead of a Python
script. In Rust there's calamine for reading and rust_xlsxwriter for writing, but nothing could
open a workbook someone actually uses, add a few rows, and save it without
breaking something. So this does all three in one crate: read, write, and edit in place.

```sh
cargo add excel
```

It needs Rust 1.88 or newer.

## A quick tour

Write a workbook, read it back, and add a row to its table:

```rust
use excel::write::{Format, Table, TableColumn, Workbook};
use excel::{Area, Editor, TableAppend};

// Write a new workbook
let mut book = Workbook::new();
let money = book.add_format(Format::new().num_format("#,##0.00"));
let data = book.add_sheet("Data")?;
let sheet = book.sheet(data);
sheet.add_table(Table::new("Sales", Area::new(0, 0, 1, 2), vec![
    TableColumn::new("Customer"),
    TableColumn::new("Amount").format(money),
    TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
]))?;
sheet.write(1, 0, "Example", None)?.write(1, 1, 710.49, Some(money))?;
sheet.formula(3, 1, "=SUM(Sales[Amount])", Some(money), 710.49)?;
book.save("sales.xlsx")?;

// Read it back
let book = excel::Workbook::open("sales.xlsx")?;
let range = book.range("Data")?;
assert_eq!(range.get(1, 1).as_f64(), Some(710.49));

// Add a row to the table. It picks up the column formats and the VAT formula from the rows above.
let mut editor = Editor::open("sales.xlsx")?;
editor.append("Sales", TableAppend::new().set("Customer", "Another").set("Amount", 120.0))?;
editor.save("sales.xlsx")?;
# Ok::<(), excel::Error>(())
```

Rows and columns count from zero, so `(1, 1)` is `B2`.

With the `serde` feature (`cargo add excel -F serde`), turn rows into your own structs:

```rust
#[derive(serde::Deserialize)]
struct Sale<'a> {
    #[serde(rename = "Customer")]
    customer: &'a str,
    #[serde(rename = "Amount")]
    amount: f64,
}

let book = excel::Workbook::open("sales.xlsx")?;
let range = book.range("Data")?;
for sale in range.deserialize::<Sale>() {
    let sale = sale?;
    println!("{} owes {}", sale.customer, sale.amount);
}
# Ok::<(), excel::Error>(())
```

To read a sheet too big for memory, stream it one row at a time:

```rust
let book = excel::Workbook::open("ledger.xlsx")?;
let mut rows = book.rows("Data")?;
while let Some(row) = rows.next_row()? {
    println!("row {}: {:?}", row.index + 1, row.get(0));
}
# Ok::<(), excel::Error>(())
```

## Documentation

- **[docs.rs/excel](https://docs.rs/excel)** has every type and function, with examples.
- **[The guide](https://docs.rs/excel/latest/excel/guide/index.html)** is a short book with a chapter for
  each job: getting started, reading, rows into structs, chrono dates, writing, editing, old and odd
  files, errors, limits, performance and memory, and how the crate is tested.
- [`examples/`](examples) has runnable programs, with a [README](examples/README.md) listing them.
- [`CHANGELOG.md`](CHANGELOG.md) says what changed in each version.

## From Python

[`python/`](python) builds `excel-rs`, a Python package over this crate: reading every format here,
password-protected workbooks, writing with formats, formulas and tables, and pandas and polars
helpers. See its [README](python/README.md).

## From .NET

[`dotnet/`](dotnet) builds `ExcelRs`, a NuGet package over this crate for .NET 8 and later: reading
every format here into typed cells or a `DataTable`, row-by-row reading, writing with formats,
formulas and tables, editing in place, and password-protected workbooks. See its
[README](dotnet/README.md).

## What it does

| Format | Read | Write | Edit in place |
| --- | --- | --- | --- |
| `.xlsx`, `.xlsm` | Yes | Yes | Yes |
| `.xlsb` | Yes | No | No |
| `.xls` (Excel 97–2003) | Yes, and Excel 5.0/95 | Yes | No |
| XML Spreadsheet 2003 | Yes | No | No |
| `.ods` (OpenDocument) | Yes, and flat `.fods` | Yes | No |
| CSV, TSV | Yes | Yes | No |
| Password-protected | `.xlsx`, `.xlsm`, `.xlsb`, `.xls` | `.xlsx`, `.xlsm` | Yes, keeping the password |

The kind of file is worked out from its contents, never its name, and every format is read through the
same `open`, `rows` and `range`.

- **Read** `.xlsx` and `.xlsm`: values, dates, formulas (shared formulas spelled out per cell), tables,
  named ranges, merged cells and sheet kinds. `Workbook::rows` streams a sheet without loading it all
  into memory, `Workbook::range` loads a whole sheet into a grid using every core, and
  `Workbook::range_in` loads just the part you ask for. Open from a path, bytes or any `Read`.
- **Rows into your own structs** with the `serde` feature: `range.deserialize::<Sale>()` matches
  fields to the heading row, and `&str` fields borrow straight from the workbook instead of copying.
  `Row::deserialize` does the same while streaming a sheet too big for memory.
- **Cell errors are a type**, `CellError`, so you match `CellError::NotAvailable` instead of
  comparing `"#N/A"` strings. The `chrono` feature turns dates into chrono types.
- **Read `.xlsb` files** (Excel binary workbooks) through the same `open`, `rows` and `range`: values,
  dates, number formats, merged cells, defined names, sheet kinds and formulas as text. `rows` streams a
  sheet straight from the file, so a big `.xlsb` does not have to fit in memory. Checked cell by cell
  against the `.xlsx` Excel saved it from.
- **Read old `.xls` files** (Excel 5.0 to 2003) through the same `open`, `rows` and `range`. You get
  values, dates, merged cells, sheet names, defined names and formula text (checked cell by cell
  against files Excel saved; Excel 5.0/95 files are read except for a few kinds of reference). Values
  checked against calamine on 271 real workbooks (937,569 cells), and every value matched.
- **Read "XML Spreadsheet 2003" files**, the plain-XML format many bank, payroll and accounting
  exports still save with an `.xls` name (calamine can't open these). Same `open`, `rows` and
  `range`: values, dates, number formats, merged cells and hidden sheets.
- **Read and write OpenDocument `.ods`** (LibreOffice, Google Sheets exports). Reading gives values,
  dates, formulas as Excel shows them, number formats, merged cells, hidden sheets and named ranges.
  `save_as(path, FileFormat::Ods)` writes values, formulas, formats, merges, sizes, names and frozen
  panes; what an `.ods` can't hold is refused with an error that names it.
- **Read and write CSV and TSV.** Text with a clear delimiter opens like any workbook (a CSV saved with
  an Excel name too), or `Workbook::from_csv` gives you the delimiter, encoding (UTF-8, UTF-16,
  Windows-1252), decimal comma and type inference. `Range::to_csv` writes any range, from any input
  format, with Excel's byte order mark, quoting and a CSV-injection guard when you ask. See the guide's
  CSV chapter.
- **Open password-protected workbooks** (the `encryption` feature, on by default):
  `Workbook::open_with_password(path, "secret")` reads `.xlsx`, `.xlsm`, `.xlsb` and `.xls` files locked by
  Excel 2007 and later, and Excel 97 to 2003 (RC4). A file Excel opens without asking (its built-in
  `VelvetSweatshop` password) opens with plain `open`. `excel::decrypt` gives you the unlocked file.
  `Editor::open_with_password` edits one, and plain `save` locks it again with the same password
  (`remove_password` first to save it unlocked).
  Leave the feature off (`default-features = false`) to drop the crypto crates.
- **Save with a password**: `Workbook::save_with_password(path, "secret")` (and `to_bytes_with_password`,
  `Editor::save_with_password`, `excel::encrypt`) writes an `.xlsx` or `.xlsm` that Excel 2010 and later
  ask a password for (Agile encryption, AES-256). This is file encryption, the open password; it is not
  sheet or workbook protection.
- **Write** new workbooks: formats, tables with calculated columns, dynamic-array formulas,
  conditional formatting, data bars, colour scales, sparklines, data validation, frozen panes and column widths, hyperlinks (web, email,
  file, or a place in the workbook), notes, filters on a plain range, rich text with several fonts in
  one cell, pictures (PNG, JPEG, GIF, sized from the file header) and charts (column, bar, line, pie,
  doughnut, scatter and area; plain, stacked or percent stacked). Big sheets are built and compressed
  on every core.
- **Write old `.xls` files** (Excel 97 to 2003) with `save_as(path, FileFormat::Xls)`: values, dates,
  formats, formulas, merged cells, names, frozen panes and hidden sheets. Anything the old format can't
  hold (tables, conditional formatting, pictures and so on) is refused with an error that names it.
  The guide's writing chapter has the limits.
- **Edit** existing workbooks: `Editor` adds rows to a table or sets cells, and only rewrites the rows
  that changed. Everything else in the file (styles, pivot tables, macros, whatever Excel put there)
  is copied over byte for byte, so nothing gets lost.
- **Formulas the way you type them.** Excel's file format secretly wants `_xlfn.XLOOKUP`,
  `Table[[#This Row],[Col]]`, `_xlfn.ANCHORARRAY(A6)` and friends. You write `=XLOOKUP(...)` and
  `[@Col]` like normal and it sorts that out, and `formula::to_display` turns them back when reading.
- `excel::is_open_in_excel(path)` tells you if someone has the file open, so you don't write over it
  while they're working in it.

## Things it's careful about

- Excel won't open a file (and sometimes crashes) if a shared formula contains a table reference, so
  those are always written cell by cell.
- An edit never writes over cells you didn't ask it to change. If adding a row would land on data
  sitting below the table, it refuses instead.
- Saving writes to a new file next to the old one and then swaps it in, so a crash halfway doesn't
  leave you with half a workbook.
- Edited workbooks tell Excel to recalculate when they open, because new formula cells don't have a
  cached result yet.
- The writer checks Excel's rules (sheet names, 32,767 characters of text, 8,192 characters of formula,
  table names, link limits and the rest) before it writes, so you get an error instead of a file Excel
  has to repair. The guide's limits chapter lists them.

## What it doesn't do (yet)

- Editing `.xlsb`, `.xls` or `.ods`
- Writing a password-protected `.xls`, and the oldest `.xls` lock (XOR obfuscation)
- Totals rows when adding to a table
- More than one sheet in a CSV (a CSV is one sheet; pick which with `sheet_to_csv_bytes`)
- Tables from `.xls` and `.xlsb` files
- Tables, charts, pictures, validation, conditional formatting, notes and hyperlinks in a written `.ods`
  or `.xls`
- It doesn't calculate formulas. A cell shows the result stored in the file, and Excel recalculates
  when it opens a file the writer or the editor made.

## Feature flags

Both are off by default.

| Feature | What it adds |
| --- | --- |
| `serde` | `Range::deserialize` and `Row::deserialize`: rows into your own types. |
| `chrono` | `Value::as_datetime`, `as_date`, `as_time`, `as_duration` and `date::to_chrono`. |

## How it's tested

Besides its own tests, the crate has tests built from bug reports against other spreadsheet
libraries (calamine, rust_xlsxwriter and umya-spreadsheet), each on a small made-up file. The reader,
the editor and the formula translator are fuzzed every week, and what the fuzzer finds becomes a
regression test. Examples write workbooks for opening in real Excel to check there's no repair
prompt. All test data is made up. The guide's last chapter has the details.

## About the name

Yes, it's just called `excel`. It made the most sense. Excel is Microsoft's trademark, and this crate
has nothing to do with Microsoft. It just reads and writes their files.

## Licence

MIT or Apache-2.0, whichever you prefer.
