# Getting started

`excel` reads, writes and edits Excel workbooks. It is written in Rust from top to bottom: it needs
no Office, no COM, no Python and no C library, so it builds and runs the same on Windows, macOS and
Linux.

## Install

```sh
cargo add excel
```

The crate needs Rust 1.88 or newer and uses the 2024 edition.

## Feature flags

`encryption` is on by default; `serde` and `chrono` are off.

| Feature | What it adds | Chapter |
| --- | --- | --- |
| `encryption` (default) | `open_with_password`, `save_with_password`, `excel::decrypt` and `excel::encrypt`: password-protected workbooks. Turn it off with `default-features = false` to leave the crypto crates out. | [Password-protected workbooks](crate::guide::passwords) |
| `serde` | `Range::deserialize` and `Row::deserialize`: rows into your own types. | [serde chapter](crate::guide::serde) |
| `chrono` | `Value::as_datetime`, `as_date`, `as_time`, `as_duration`, and `date::to_chrono`. | [chrono dates](crate::guide::chrono_dates) |

```sh
cargo add excel -F serde,chrono
```

Items that need a feature are marked with the feature's name on docs.rs.

## The three main types

There are two types called `Workbook` in this crate, one for reading and one for writing. They live
in different places so you can tell them apart:

| Type | Does | Use it when |
| --- | --- | --- |
| [`Workbook`](crate::Workbook) (in the crate root) | Reads `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, XML Spreadsheet 2003 and CSV files. | You want the values, formulas, tables or names in a file. |
| [`Workbook`](crate::write::Workbook) in `excel::write` | Builds a new `.xlsx` from nothing. | You are making a report, an export or a template. |
| [`Editor`](crate::Editor) | Changes an existing `.xlsx`: append table rows, set cells. | The workbook is someone's real file, with formatting, pivot tables or macros you must not lose. |

If you use both the reader and the writer in one file, rename one on import:

```rust
use excel::Workbook;
use excel::write::Workbook as Writer;
```

A rule of thumb:

- **Reading** never changes the file.
- **Writing** starts from an empty workbook. It cannot open an existing file and add to it.
- **Editing** keeps everything it does not change exactly as it was. Use it, not the writer, when you
  must update a file somebody else made.

## A first program

This writes a small workbook, reads it back, then edits it. It builds everything in memory so it
runs anywhere. Swap `to_bytes` for `save("file.xlsx")` and `from_bytes` for `open("file.xlsx")` to
use files.

```rust
use excel::write::{Format, Table, TableColumn, Workbook as Writer};
use excel::{Area, Editor, TableAppend, Workbook};

// Write.
let mut book = Writer::new();
let money = book.add_format(Format::new().num_format("#,##0.00"));
let id = book.add_sheet("Sales")?;
let sheet = book.sheet(id);
sheet.add_table(Table::new(
    "Sales",
    Area::new(0, 0, 2, 2),
    vec![
        TableColumn::new("Customer"),
        TableColumn::new("Amount").format(money),
        TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
    ],
))?;
sheet.write(1, 0, "Example Traders", None)?.write(1, 1, 200.0, Some(money))?;
sheet.write(2, 0, "Sample Stores", None)?.write(2, 1, 50.0, Some(money))?;
let bytes = book.to_bytes()?;

// Read.
let book = Workbook::from_bytes(bytes.clone())?;
let range = book.range("Sales")?;
assert_eq!(range.get(1, 0).as_str(), Some("Example Traders"));
assert_eq!(range.get(2, 1).as_f64(), Some(50.0));

// Edit: the new row picks up the Amount format and the VAT formula from the rows above.
let mut editor = Editor::from_bytes(bytes)?;
editor.append("Sales", TableAppend::new().set("Customer", "Another Client").set("Amount", 120.0))?;
let edited = editor.to_bytes()?;
assert_eq!(Workbook::from_bytes(edited)?.table("Sales")?.area, Area::new(0, 0, 3, 2));
# Ok::<(), excel::Error>(())
```

## Counting from zero

Rows and columns are **zero-based** everywhere in this crate: `(0, 0)` is cell `A1`. Excel shows row
1 for the first row, so row numbers in error messages (the serde errors, for one) are the ones Excel
shows.

[`Area`](crate::Area) is a rectangle of cells, written by its corners: `Area::new(first_row,
first_col, last_row, last_col)`. Both ends are included. It also reads and writes `A1:C9`:

```rust
use excel::Area;

let area = Area::parse("B2:D10")?;
assert_eq!(area, Area::new(1, 1, 9, 3));
assert_eq!(area.name(), "B2:D10");
assert!(area.contains(4, 2));

assert_eq!(excel::cell::col_name(27), "AB");
assert_eq!(excel::cell::cell_name(0, 0), "A1");
assert_eq!(excel::cell::parse_cell("$C$3")?, (2, 2));
# Ok::<(), excel::Error>(())
```

## Results and errors

Almost everything that can fail returns [`Result`](crate::Result), whose error is
[`Error`](crate::Error). The [errors chapter](crate::guide::errors) lists each kind and what to do
about it. In these examples a trailing `# Ok::<(), excel::Error>(())` line, which the docs hide,
lets `?` work.

## Where to go next

- To read a workbook: [Reading](crate::guide::reading).
- To load rows into your own structs: [serde chapter](crate::guide::serde).
- To build a report: [Writing](crate::guide::writing).
- To update a file in place: [Editing](crate::guide::editing).
- If a file will not open: [Old and odd files](crate::guide::old_and_odd_files) and [Errors](crate::guide::errors).
