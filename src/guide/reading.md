# Reading

[`Workbook`](crate::Workbook) opens a file and gives you its sheets, values, formulas, tables, names
and merged cells. It never changes the file.

The examples below build a workbook in memory with the [writer](crate::guide::writing) and read it back,
so every one of them runs. In your own code you will open a file instead.

## Opening a workbook

There are three ways in. All of them read the whole file into memory first, which is what makes
reading fast (see [Performance and memory](crate::guide::performance)).

| Method | Use it for |
| --- | --- |
| [`Workbook::open(path)`](crate::Workbook::open) | A file on disk. |
| [`Workbook::from_bytes(bytes)`](crate::Workbook::from_bytes) | Bytes you already have: a download, a database column, an email attachment. |
| [`Workbook::from_reader(reader)`](crate::Workbook::from_reader) | Anything that implements `std::io::Read`: an upload, a network stream, a file you opened yourself. |

```rust
use excel::Workbook;
# let bytes = {
#     let mut w = excel::write::Workbook::new();
#     let id = w.add_sheet("Data")?;
#     w.sheet(id).write(0, 0, "Hello", None)?;
#     w.to_bytes()?
# };

// From a file:  let book = Workbook::open("report.xlsx")?;
// From bytes:   let book = Workbook::from_bytes(bytes)?;
// From a reader:
let book = Workbook::from_reader(std::io::Cursor::new(bytes))?;
assert_eq!(book.sheet_names(), ["Data"]);
# Ok::<(), excel::Error>(())
```

The file's kind is worked out from its contents, never from its name. A `.xls` file saved by an old
Excel, a "XML Spreadsheet 2003" file and a modern `.xlsx` all open the same way. If the file is
something else, you get an [`Error`](crate::Error) that says what; see
[Old and odd files](crate::guide::old_and_odd_files) and [Errors](crate::guide::errors).

Opening is quick: it reads the package index, the shared strings and the styles, but no sheet. A
sheet is read when you ask for it.

## Sheets and sheet kinds

[`Workbook::sheets`](crate::Workbook::sheets) lists every tab in tab order as
[`SheetInfo`](crate::SheetInfo): its name, whether it shows, and what kind of sheet it is.
[`Workbook::sheet_names`](crate::Workbook::sheet_names) is the same list, names only.

```rust
use excel::{SheetKind, Visibility, Workbook};
# let bytes = {
#     let mut w = excel::write::Workbook::new();
#     w.add_sheet("Data")?;
#     let lookups = w.add_sheet("Lookups")?;
#     w.sheet(lookups).hide();
#     w.to_bytes()?
# };
let book = Workbook::from_bytes(bytes)?;

for sheet in book.sheets() {
    println!("{:10} {:?} {:?}", sheet.name, sheet.visibility, sheet.kind);
}
assert_eq!(book.sheets()[0].visibility, Visibility::Visible);
assert_eq!(book.sheets()[1].visibility, Visibility::Hidden);
assert_eq!(book.sheets()[1].kind, SheetKind::Worksheet);
assert!(book.sheets()[1].is_worksheet());
# Ok::<(), excel::Error>(())
```

A tab is not always a grid of cells. [`SheetKind`](crate::SheetKind) says which sort it is:

| Kind | What it is | Has cells? |
| --- | --- | --- |
| `Worksheet` | A normal sheet. | Yes |
| `Chart` | A chart on a tab of its own. | No |
| `Dialog` | An Excel 5 dialog sheet. | No |
| `Macro` | An Excel 4 macro sheet. | No |
| `Module` | A VBA module (only listed in `.xls` files). | No |

Asking for the rows or range of a sheet that is not a worksheet gives
[`Error::Unsupported`](crate::Error::Unsupported). Check [`SheetInfo::is_worksheet`](crate::SheetInfo::is_worksheet)
first if you loop over every tab. `SheetKind` is `#[non_exhaustive]`: keep a `_` arm when you match.

[`Visibility`](crate::Visibility) is `Visible`, `Hidden` (the person can use Unhide) or `VeryHidden`
(only VBA can show it again). Hidden sheets are still read like any other.

Sheet names are matched exactly first and then ignoring case, as Excel does. A name that is not
there gives [`Error::NoSuchSheet`](crate::Error::NoSuchSheet).

## `range`, `rows` and `range_in`

There are three ways to get at a worksheet's cells. They give the same values; they differ in how
much memory they use and how they are shaped.

| | Shape | Memory | Best for |
| --- | --- | --- | --- |
| [`rows`](crate::Workbook::rows) | A stream of [`Row`](crate::Row)s, one at a time | Flat, however big the sheet | Huge sheets, one pass, "find the first match", totals |
| [`range`](crate::Workbook::range) | A [`Range`](crate::Range): the whole sheet as a grid | About 20 bytes for each cell in the used area | Sheets that fit in memory, random access, looking up `(row, col)` |
| [`range_in`](crate::Workbook::range_in) | A `Range` of just the area you name | Only that area | Part of a big sheet |

### Streaming with `rows`

[`Workbook::rows`](crate::Workbook::rows) returns a [`Rows`](crate::Rows). Call
[`next_row`](crate::Rows::next_row) until it gives `None`. Each [`Row`](crate::Row) borrows from the
reader, so read what you need before asking for the next one.

```rust
use excel::Workbook;
# let bytes = {
#     let mut w = excel::write::Workbook::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(0, 0, "Item", None)?.write(0, 1, "Price", None)?;
#     s.write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
#     s.write(2, 0, "Ruler", None)?.write(2, 1, 8.0, None)?;
#     w.to_bytes()?
# };
let book = Workbook::from_bytes(bytes)?;

let mut total = 0.0;
let mut rows = book.rows("Data")?;
while let Some(row) = rows.next_row()? {
    if row.index == 0 {
        continue; // the heading row
    }
    total += row.get(1).as_f64().unwrap_or(0.0);
}
assert_eq!(total, 20.5);
# Ok::<(), excel::Error>(())
```

A [`Row`](crate::Row) has:

- `index`: the zero-based row number.
- [`get(col)`](crate::Row::get): the value in a column, or `Value::Empty`.
- [`cell(col)`](crate::Row::cell): the whole [`Cell`](crate::Cell) (value, style and formula), if the
  file has one there.
- [`cells()`](crate::Row::cells): every cell the file lists in column order. This includes cells
  that hold nothing but a format.
- [`is_empty()`](crate::Row::is_empty): true when the row has no cells.

`next_row` skips rows that have no cells and no attributes, so row numbers can jump. Always use
`row.index`, not a counter you keep yourself.

[`Rows::dimension`](crate::Rows::dimension) gives the used area the sheet *says* it has, once the
first row has been read. Some programs leave it out or get it wrong, so treat it as a hint.

### The whole sheet with `range`

[`Workbook::range`](crate::Workbook::range) reads the sheet into a [`Range`](crate::Range): a
rectangle covering every cell that holds something. It reads with every core, so it is the quick
way to read a sheet that fits in memory.

```rust
use excel::{Value, Workbook};
# let bytes = {
#     let mut w = excel::write::Workbook::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     // The data starts at C3, not A1.
#     s.write(2, 2, "Item", None)?.write(2, 3, "Price", None)?;
#     s.write(3, 2, "Pen", None)?.write(3, 3, 12.5, None)?;
#     w.to_bytes()?
# };
let book = Workbook::from_bytes(bytes)?;
let range = book.range("Data")?;

// The area is in sheet coordinates: C3:D4.
let area = range.area().expect("the sheet is not empty");
assert_eq!(area.name(), "C3:D4");
assert_eq!((range.height(), range.width()), (2, 2));

// `get` takes sheet coordinates; `at` counts from the range's top left corner.
assert_eq!(range.get(3, 2), Value::Text("Pen"));
assert_eq!(range.at(1, 0), Value::Text("Pen"));
assert_eq!(range.get(0, 0), Value::Empty); // outside the range

// Every cell with something in it, as (row, column, value).
assert_eq!(range.cells().count(), 4);
// Each row as a vector of values.
let first: Vec<_> = range.rows().next().unwrap();
assert_eq!(first, [Value::Text("Item"), Value::Text("Price")]);
# Ok::<(), excel::Error>(())
```

A `Range` borrows from the workbook, so keep the `Workbook` alive while you use it. An empty sheet
gives a range whose [`area`](crate::Range::area) is `None`.

[`Workbook::range_with_formulas`](crate::Workbook::range_with_formulas) is the same, with each
cell's formula too; see [Formulas](#formulas).

#### The sparse-sheet guard

A grid holds every cell in its area, empty or not. A sheet with a stray value in `A1` and another in
`XFD1048576` would need billions of cells. When the area is over 67 million cells and fewer than one
in 64 of them holds anything, `range` returns [`Error::Unsupported`](crate::Error::Unsupported)
rather than try. Use `rows`, or `range_in` on the part you want.

### Part of a sheet with `range_in`

[`Workbook::range_in`](crate::Workbook::range_in) reads only the cells inside an
[`Area`](crate::Area). The grid covers exactly that area, even where the sheet is empty, and rows
outside it are skipped as they are read. Positions are still in sheet coordinates.

```rust
use excel::{Area, Value, Workbook};
# let bytes = {
#     let mut w = excel::write::Workbook::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     for r in 0..10u32 { s.write(r, 0, f64::from(r), None)?.write(r, 1, f64::from(r) * 10.0, None)?; }
#     w.to_bytes()?
# };
let book = Workbook::from_bytes(bytes)?;
let part = book.range_in("Data", Area::parse("A3:B5")?)?;
assert_eq!((part.height(), part.width()), (3, 2));
assert_eq!(part.get(2, 1), Value::Number(20.0));
assert_eq!(part.get(0, 0), Value::Empty); // outside the area
# Ok::<(), excel::Error>(())
```

## Values

Every cell value is a [`Value`](crate::Value):

| Variant | Holds |
| --- | --- |
| `Empty` | Nothing. |
| `Number(f64)` | A number. |
| `Date(f64)` | A number the cell's format shows as a date or time: the serial number. |
| `Text(&str)` | Text, borrowed from the workbook. |
| `Bool(bool)` | TRUE or FALSE. |
| `Error(CellError)` | An error such as `#N/A`. |

`Value` is `Copy`. Text is borrowed, so a `Value` cannot outlive the range or row it came from.

For a formula cell the value is the **last calculated result** stored in the file, not a fresh
calculation. This crate does not calculate formulas. A file that never had a calculation (such as
one written here with no cached result) reads back `Empty` for its formula cells.

Match on it, or use the helpers:

```rust
use excel::Value;

fn describe(v: Value<'_>) -> String {
    match v {
        Value::Empty => "nothing".into(),
        Value::Number(n) => format!("the number {n}"),
        Value::Date(n) => format!("a date, serial {n}"),
        Value::Text(t) => format!("the text {t:?}"),
        Value::Bool(b) => format!("{b}"),
        Value::Error(e) => format!("the error {e}"),
    }
}
assert_eq!(describe(Value::Number(2.5)), "the number 2.5");

let v = Value::Text("12");
assert_eq!(v.as_str(), Some("12"));
assert_eq!(v.as_f64(), None); // text is not coerced
assert!(Value::Text("").is_empty()); // empty text counts as empty
assert_eq!(Value::Number(1e20).to_text(), "1E20");
assert_eq!(Value::Bool(true).to_text(), "TRUE");
```

- [`as_str`](crate::Value::as_str) is `Some` only for text.
- [`as_f64`](crate::Value::as_f64) is `Some` for numbers and dates.
- [`is_empty`](crate::Value::is_empty) is true for `Empty` and for empty text.
- [`to_text`](crate::Value::to_text) is the value as plain text: numbers in their shortest form,
  dates as `YYYY-MM-DD` (with the time when there is one), booleans as `TRUE` or `FALSE`. It is not
  what Excel *shows*: it does not apply the cell's number format.

## Dates and the 1904 system

Excel stores a date as a number: the days since 30 December 1899, with the time of day as the
fraction. The reader gives you `Value::Date(serial)` for a number whose cell format is a date or
time format (and for cells stored as ISO 8601 text, which some programs write). You can turn the
serial into a calendar date with the [`date`](crate::date) module:

```rust
use excel::write::{CellValue, Format, Workbook as Writer};
use excel::{Value, Workbook};

let mut w = Writer::new();
let day = w.add_format(Format::new().num_format("yyyy-mm-dd hh:mm"));
let id = w.add_sheet("Dates")?;
let serial = excel::date::serial_time(2026, 11, 1, 8, 30, 0.0);
w.sheet(id).write(0, 0, CellValue::Date(serial), Some(day))?;
let book = Workbook::from_bytes(w.to_bytes()?)?;

let range = book.range("Dates")?;
let Value::Date(n) = range.get(0, 0) else { panic!("not a date") };
let d = excel::date::from_serial(n, book.is_1904());
assert_eq!((d.year, d.month, d.day, d.hour, d.minute), (2026, 11, 1, 8, 30));
assert_eq!(d.ymd(), "2026-11-01");
assert_eq!(range.get(0, 0).to_text(), "2026-11-01 08:30:00");
# Ok::<(), excel::Error>(())
```

Some old workbooks, mostly from Excel for Mac, count from **1 January 1904** instead.
[`Workbook::is_1904`](crate::Workbook::is_1904) tells you which system a workbook uses, and the
serial `0.0` means a different day in each:

```rust
assert_eq!(excel::date::from_serial(0.0, true).ymd(), "1904-01-01");
assert_eq!(excel::date::from_serial(1.0, false).ymd(), "1900-01-01");
```

Always pass `book.is_1904()` to [`date::from_serial`](crate::date::from_serial). Two things to know:

- [`Value::to_text`](crate::Value::to_text) reads serials as the 1900 system, because a `Value` does
  not know which workbook it came from. For a 1904 workbook, convert with `date::from_serial(n, true)`.
- Excel counts a 29 February 1900 that never existed. The conversions copy that, so serials from
  1 March 1900 on match what Excel shows. Serials 1 to 60 are the two months before it.

## Number formats and styles

A cell's **style** is a number: the index into the workbook's list of cell formats. The reader keeps
it beside each cell ([`Cell::style`](crate::Cell::style), [`Range::style`](crate::Range::style)).
[`Workbook::number_format`](crate::Workbook::number_format) turns it into the number format code
such as `0.00%` or `dd mmm yyyy`, which tells you how the cell is meant to look:

```rust
use excel::write::{Format, Workbook as Writer};
use excel::Workbook;

let mut w = Writer::new();
let pct = w.add_format(Format::new().num_format("0.0%"));
let id = w.add_sheet("Rates")?;
w.sheet(id).write(0, 0, 0.155, Some(pct))?.write(1, 0, 0.155, None)?;
let book = Workbook::from_bytes(w.to_bytes()?)?;

let range = book.range("Rates")?;
assert_eq!(book.number_format(range.style(0, 0)), "0.0%");
assert_eq!(book.number_format(range.style(1, 0)), "General");
# Ok::<(), excel::Error>(())
```

The reader uses the number formats only to decide whether a number is a date: a code with a day,
month, year, hour or second part (outside quotes and colour brackets) makes a number a
`Value::Date`. It does not format numbers for you. To show a value the way Excel does you need your
own formatting; `number_format` gives you the code to base it on. Styles are indexes into *this*
workbook, so they mean nothing in another one.

## Formulas

By default the reader skips formulas, which is faster. Ask for them with
[`range_with_formulas`](crate::Workbook::range_with_formulas) (a grid) or
[`Rows::with_formulas`](crate::Rows::with_formulas) (streaming).

Formulas come back **as the file stores them**, without the leading `=`. The file format spells
newer functions with a prefix (`_xlfn.XLOOKUP`) and table references in a long form
(`Sales[[#This Row],[Amount]]`). [`formula::to_display`](crate::formula::to_display) turns a stored
formula back into what you would see in Excel's formula bar:

```rust
use excel::write::Workbook as Writer;
use excel::{formula, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Data")?;
let s = w.sheet(id);
s.write(0, 0, 10.0, None)?.write(1, 0, 20.0, None)?;
s.formula(2, 0, "=SUM(A1:A2)", None, 30.0)?;
s.formula(3, 0, "=XLOOKUP(10,A1:A2,A1:A2)", None, 10.0)?;
let book = Workbook::from_bytes(w.to_bytes()?)?;

let range = book.range_with_formulas("Data")?;
assert_eq!(range.get(2, 0).as_f64(), Some(30.0)); // the stored result
assert_eq!(range.formula(2, 0), Some("SUM(A1:A2)"));
assert_eq!(range.formula(3, 0), Some("_xlfn.XLOOKUP(10,A1:A2,A1:A2)"));
assert_eq!(formula::to_display("_xlfn.XLOOKUP(10,A1:A2,A1:A2)"), "=XLOOKUP(10,A1:A2,A1:A2)");
assert_eq!(range.formula(0, 0), None); // not a formula

// Streaming gives the same: each Cell has a `formula`.
let mut rows = book.rows("Data")?.with_formulas(true);
let mut found = 0;
while let Some(row) = rows.next_row()? {
    for cell in row.cells() {
        if let Some(f) = cell.formula {
            found += 1;
            println!("row {} col {}: ={}", row.index + 1, cell.col, f);
        }
    }
}
assert_eq!(found, 2);
# Ok::<(), excel::Error>(())
```

**Shared formulas** are an Excel space-saver: a run of similar formulas is stored once and the other
cells say "same as that one". The reader spells each cell's formula out, with its references moved
to that cell, so you never see the sharing. (The crate's [`formula::shift`](crate::formula::shift)
does the moving, as Excel does when you copy a formula.)

Array and dynamic-array formulas come back as the formula text of their top-left cell.
`.xls` files give formula text too (Excel 97–2003 and 5.0/95), where it can be worked out with certainty; XML Spreadsheet 2003 files do not. See [Old and odd files](crate::guide::old_and_odd_files).

## Tables

A **table** is Excel's Insert, Table: a named block with a heading row, banded rows and its own
formulas. [`Workbook::tables`](crate::Workbook::tables) lists them,
[`Workbook::table`](crate::Workbook::table) finds one by name (ignoring case, as Excel does), and
[`Workbook::table_range`](crate::Workbook::table_range) gives the table and its cells together, as a
`Range` covering exactly the table.

```rust
use excel::write::{Table, TableColumn, Workbook as Writer};
use excel::{Area, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Data")?;
let s = w.sheet(id);
s.add_table(Table::new(
    "Sales",
    Area::new(0, 0, 2, 2),
    vec![TableColumn::new("Customer"), TableColumn::new("Amount"), TableColumn::new("VAT").formula("=[@Amount]*0.15")],
))?;
s.write(1, 0, "Example", None)?.write(1, 1, 100.0, None)?;
s.write(2, 0, "Sample", None)?.write(2, 1, 40.0, None)?;
let book = Workbook::from_bytes(w.to_bytes()?)?;

let table = book.table("sales")?; // any case
assert_eq!(table.name, "Sales");
assert_eq!(table.sheet, "Data");
assert_eq!(table.area, Area::new(0, 0, 2, 2)); // header included
assert_eq!((table.header_rows, table.totals_rows), (1, 0));
assert_eq!(table.data_area(), Some(Area::new(1, 0, 2, 2))); // without header and totals
assert_eq!(table.column("AMOUNT"), Some(1)); // sheet column of a heading
// A calculated column keeps its formula as stored.
assert_eq!(table.columns[2].formula.as_deref(), Some("Sales[[#This Row],[Amount]]*0.15"));

let (table, range) = book.table_range("Sales")?;
assert_eq!(range.area(), Some(table.area));
assert_eq!(range.get(0, 1), excel::Value::Text("Amount"));
# Ok::<(), excel::Error>(())
```

[`Table`](crate::Table) has: `name`, `sheet`, `area` (everything the table covers, header and totals
rows included), `header_rows` and `totals_rows` (0 or 1), and `columns` (a
[`TableColumn`](crate::TableColumn) with a `name` and an optional calculated-column `formula`).
[`data_area`](crate::Table::data_area) is `None` when the table has no data rows.

A table that is not there gives [`Error::NoSuchTable`](crate::Error::NoSuchTable). Tables in `.xls`
and XML Spreadsheet 2003 files are not read: `tables()` is empty for them.

To read a table into structs, see [serde chapter](crate::guide::serde): `range.deserialize::<T>()` on a table's
range uses the headings.

## Defined names

[`Workbook::defined_names`](crate::Workbook::defined_names) lists the names in Formulas, Name
Manager: each [`DefinedName`](crate::DefinedName) has a `name`, what it refers to as `formula` (no
leading `=`), `sheet` (the index of the sheet it belongs to, or `None` for a workbook-wide name) and
`hidden` (Excel's own names, such as `_xlnm._FilterDatabase`, are hidden).

```rust
use excel::write::Workbook as Writer;
use excel::Workbook;

let mut w = Writer::new();
let data = w.add_sheet("Data")?;
w.add_sheet("Notes")?;
w.define_name("Rates", "=Data!$A$2:$A$9");
w.define_sheet_name(data, "Local", "=Data!$B$1");
let book = Workbook::from_bytes(w.to_bytes()?)?;

let names = book.defined_names();
let rates = names.iter().find(|n| n.name == "Rates").unwrap();
assert_eq!(rates.formula, "Data!$A$2:$A$9");
assert_eq!(rates.sheet, None); // the whole workbook
let local = names.iter().find(|n| n.name == "Local").unwrap();
assert_eq!(local.sheet, Some(0)); // local to the first sheet
assert!(!local.hidden);
# Ok::<(), excel::Error>(())
```

Excel lists names in alphabetical order, as the writer does, so look a name up rather than rely on
its position. A sheet with a filter on a plain range also has a hidden `_xlnm._FilterDatabase` name.

Names in `.xls` files are read; XML Spreadsheet 2003 files have none, and Excel 5.0/95 files give names with definitions where they use plain references.

## Merged cells

[`Workbook::merged_cells`](crate::Workbook::merged_cells) lists a sheet's merged areas, in the order
the file lists them. In a merged area only the **top-left cell** holds a value; the others are empty.

```rust
use excel::write::Workbook as Writer;
use excel::{Area, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Report")?;
w.sheet(id).write(0, 0, "Quarterly report", None)?.merge(Area::parse("A1:D1")?);
let book = Workbook::from_bytes(w.to_bytes()?)?;

let merged = book.merged_cells("Report")?;
assert_eq!(merged, [Area::new(0, 0, 0, 3)]);
assert!(merged[0].contains(0, 2));
# Ok::<(), excel::Error>(())
```

Merged areas sit after the cell data in the sheet's XML. The crate reads that tail on its own, so
call `merged_cells` once for each sheet, not once for each cell. It works for `.xls` and XML
Spreadsheet 2003 files too.

## Data validations

[`Workbook::data_validations`](crate::Workbook::data_validations) lists a sheet's data validation
rules (Data › Data Validation): dropdown lists and limits on what may be typed, each a
[`Validation`](crate::Validation) with its kind, the cells it covers (`sqref`), its formulas as
stored, its error style and messages, and whether blanks are allowed.

```rust
use excel::write::{DataValidation, Workbook as Writer};
use excel::{Area, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Ledger")?;
w.define_name("InsurerList", "=Lists!$A$2:$A$9");
w.sheet(id).data_validation(DataValidation::list_from(Area::parse("D2:D500")?, "=InsurerList").warning());
let book = Workbook::from_bytes(w.to_bytes()?)?;

let rules = book.data_validations("Ledger")?;
assert_eq!((rules[0].kind.as_str(), rules[0].sqref.as_str()), ("list", "D2:D500"));
assert_eq!(rules[0].formula1.as_deref(), Some("InsurerList")); // as stored: no `=`
assert_eq!(rules[0].error_style, "warning");
# Ok::<(), excel::Error>(())
```

Like merged areas, the rules are read from the part of the sheet after the cells, so the cells are
not parsed. Rules Excel keeps in an extension (some lists whose source is on another sheet) are
included. Only `.xlsx` and `.xlsm` files are read: for `.xlsb`, `.xls`, XML Spreadsheet 2003 and
`.ods` it is [`Error::Unsupported`](crate::Error::Unsupported) rather than an empty list that would
look like no rules. A CSV file has none.

## Error values

A formula can end in an error, and a cell can simply hold one. These are not Rust errors; they are
[`Value::Error`](crate::Value::Error) holding a [`CellError`](crate::CellError), so you match on a
variant rather than compare strings like `"#N/A"`.

```rust
use excel::write::{CellValue, Workbook as Writer};
use excel::{CellError, Value, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Data")?;
w.sheet(id).write(0, 0, CellValue::Error(CellError::NotAvailable), None)?;
w.sheet(id).formula(1, 0, "=1/0", None, CellValue::Error(CellError::Div0))?;
let book = Workbook::from_bytes(w.to_bytes()?)?;

let range = book.range("Data")?;
assert_eq!(range.get(0, 0), Value::Error(CellError::NotAvailable));
match range.get(1, 0) {
    Value::Error(CellError::Div0) => println!("division by zero"),
    Value::Error(other) => println!("some other error: {other}"),
    _ => {}
}
assert_eq!(CellError::NotAvailable.as_str(), "#N/A");
assert_eq!("#REF!".parse(), Ok(CellError::Ref));
assert_eq!(CellError::parse("not an error"), None);
# Ok::<(), excel::Error>(())
```

[`CellError`](crate::CellError) has a variant for every error Excel writes, from `#NULL!` to the
newer `#SPILL!`, `#CALC!`, `#BUSY!` and `#PYTHON!`. [`CellError::ALL`](crate::CellError::ALL) lists
them. An error spelling the crate does not know reads as `#VALUE!`. It implements `Display`
(`#N/A`), `FromStr` and [`as_str`](crate::CellError::as_str).
