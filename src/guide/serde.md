# Rows into structs with serde

With the `serde` feature on, you can turn the rows of a sheet straight into your own types:

```sh
cargo add excel -F serde
cargo add serde -F derive
```

The first row is the **headings**. Each later row becomes one value, with struct fields matched to
the headings by name.

```rust
# #[cfg(feature = "serde")] {
use excel::write::{Workbook as Writer};
use excel::Workbook;
use serde::Deserialize;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Sales")?;
#     let s = w.sheet(id);
#     for (c, h) in ["Customer", "Amount", "Note"].iter().enumerate() { s.write(0, c as u16, *h, None)?; }
#     s.write(1, 0, "Example Traders", None)?.write(1, 1, 710.49, None)?.write(1, 2, "first order", None)?;
#     s.write(2, 0, "Sample Stores", None)?.write(2, 1, 120.0, None)?;
#     w.to_bytes()?
# };

#[derive(Debug, Deserialize)]
struct Sale<'a> {
    #[serde(rename = "Customer")]
    customer: &'a str, // borrowed from the workbook: no copy
    #[serde(rename = "Amount")]
    amount: f64,
    #[serde(rename = "Note")]
    note: Option<String>, // an empty cell is None
}

let book = Workbook::from_bytes(bytes)?;
let range = book.range("Sales")?;
let sales: Vec<Sale> = range.deserialize().collect::<excel::Result<_>>()?;

assert_eq!(sales.len(), 2);
assert_eq!(sales[0].customer, "Example Traders");
assert_eq!(sales[0].amount, 710.49);
assert_eq!(sales[0].note.as_deref(), Some("first order"));
assert_eq!(sales[1].note, None);
# }
# Ok::<(), excel::Error>(())
```

[`Range::deserialize`](crate::Range::deserialize) gives an iterator of `Result<T>`, one per row. Collect
into `excel::Result<Vec<T>>` to stop at the first bad row, or loop and decide what to do with each
error.

## How headings match

- Headings are **trimmed**, so `" Amount "` matches a field named `Amount`.
- Matching is by exact name and is case-sensitive, so use `#[serde(rename = "...")]` for headings
  that are not valid Rust names (`"Amount Ex VAT"`), or `#[serde(rename_all = "...")]` for a whole
  struct.
- A column with **no heading** cannot be named, so it is passed over.
- A column with **no matching field** is ignored, so you only declare the columns you want. This is
  also how you skip a column that holds errors (see below).
- A field with **no matching column** is "missing", as in any serde format: `Option<T>` fields become
  `None`, and other fields need `#[serde(default)]` or the row fails with serde's
  `missing field` message.

```rust
# #[cfg(feature = "serde")] {
use excel::write::Workbook as Writer;
use excel::Workbook;
use serde::Deserialize;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(0, 0, " Name ", None)?.write(0, 1, "Amount Ex VAT", None)?.write(0, 2, "Ignored", None)?;
#     s.write(1, 0, "Pen", None)?.write(1, 1, 10.0, None)?.write(1, 2, "x", None)?;
#     w.to_bytes()?
# };

#[derive(Deserialize)]
struct Line {
    #[serde(rename = "Name")]
    name: String,
    #[serde(rename = "Amount Ex VAT")]
    amount: f64,
    #[serde(rename = "Discount", default)] // no such column
    discount: f64,
}

let book = Workbook::from_bytes(bytes)?;
let range = book.range("Data")?;
let line = range.deserialize::<Line>().next().unwrap()?;
assert_eq!((line.name.as_str(), line.amount, line.discount), ("Pen", 10.0, 0.0));
# }
# Ok::<(), excel::Error>(())
```

## Which rows are read

- The **first row of the range** is the headings. If you used [`range_in`](crate::Workbook::range_in),
  that is the first row of the area you asked for, so include the heading row in it.
- Rows with **nothing in them** are skipped, so a blank line in the middle of the data is no problem.
- A table's range ([`Workbook::table_range`](crate::Workbook::table_range)) starts with the table's
  heading row, so `range.deserialize` works on it as it is.

## Borrowing text

A field of type `&str` (or `&'a str` in a struct with a lifetime) points straight into the
workbook's own text. No string is copied, which saves time and memory on big sheets. The cost is the
usual one: the values cannot outlive the [`Range`](crate::Range) (which cannot outlive the
[`Workbook`](crate::Workbook)). If that is awkward, use `String`, or
[`Cow<'a, str>`](std::borrow::Cow) with `#[serde(borrow)]`.

A borrowed `&str` works for text cells. For a number or date cell the text has to be made on the
spot, which cannot be borrowed, so deserialising a number into `&str` fails with serde's
`invalid type` message. Use `String` for columns that may hold anything.

## How cells turn into values

| Field type | What it takes |
| --- | --- |
| Any integer | A number with no fraction, or text that reads as one (`" 12 "` is fine). A fraction fails: `710.49 is not a whole number`. Too big for the type fails too. |
| `f32`, `f64` | A number or a date's serial number, or text that reads as a number. |
| `bool` | TRUE or FALSE, the numbers `1` and `0`, or the text `true` or `false` (any case). |
| `String` | Anything, written as [`Value::to_text`](crate::Value::to_text) writes it: a number in its shortest form, a date as `YYYY-MM-DD`, an empty cell as `""`. |
| `&str` | Text cells only (see above). |
| `char` | A cell whose text is exactly one character. |
| `Option<T>` | `None` for an empty cell or text that is only spaces; otherwise `Some` of what `T` takes. |
| A unit-variant `enum` | Text naming the variant (trimmed). |
| Newtype structs | Whatever the inner type takes. |

Dates arrive as their **serial number**, so a date column is an `f64` (or any number type). Convert
it with [`date::from_serial`](crate::date::from_serial), or with the `chrono` feature see
[chrono dates](crate::guide::chrono_dates).

## Tuples and `Vec`s: columns in order

Tuples, tuple structs and `Vec`s take the cells **by position**, ignoring the headings. The first row
is still skipped as headings.

```rust
# #[cfg(feature = "serde")] {
use excel::write::Workbook as Writer;
use excel::Workbook;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(0, 0, "Item", None)?.write(0, 1, "Qty", None)?;
#     s.write(1, 0, "Pen", None)?.write(1, 1, 3.0, None)?;
#     s.write(2, 0, "Ruler", None)?.write(2, 1, 12.0, None)?;
#     w.to_bytes()?
# };
let book = Workbook::from_bytes(bytes)?;
let range = book.range("Data")?;

let rows: Vec<(String, u32)> = range.deserialize().collect::<excel::Result<_>>()?;
assert_eq!(rows, [("Pen".to_string(), 3), ("Ruler".to_string(), 12)]);

// A Vec takes every column, as text here.
let all: Vec<Vec<String>> = range.deserialize().collect::<excel::Result<_>>()?;
assert_eq!(all[1], ["Ruler", "12"]);
# }
# Ok::<(), excel::Error>(())
```

## Streaming big sheets

`Range::deserialize` needs the whole sheet in memory. For a sheet that is too big, stream it with
[`Workbook::rows`](crate::Workbook::rows): read the heading row with
[`Row::headings`](crate::Row::headings), then pass those headings to
[`Row::deserialize`](crate::Row::deserialize) for each row after it.

```rust
# #[cfg(feature = "serde")] {
use excel::write::Workbook as Writer;
use excel::Workbook;
use serde::Deserialize;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(0, 0, "Item", None)?.write(0, 1, "Qty", None)?;
#     s.write(1, 0, "Pen", None)?.write(1, 1, 3.0, None)?;
#     s.write(2, 0, "Ruler", None)?.write(2, 1, 12.0, None)?;
#     w.to_bytes()?
# };

#[derive(Deserialize)]
struct Line<'a> {
    #[serde(rename = "Item")]
    item: &'a str, // borrowed from the row
    #[serde(rename = "Qty")]
    qty: u32,
}

let book = Workbook::from_bytes(bytes)?;
let mut rows = book.rows("Data")?;
let headings = rows.next_row()?.expect("a heading row").headings();

let mut total = 0;
while let Some(row) = rows.next_row()? {
    let line: Line = row.deserialize(&headings)?;
    total += line.qty;
    assert!(!line.item.is_empty());
}
assert_eq!(total, 15);
# }
# Ok::<(), excel::Error>(())
```

Differences from the `Range` version, all because the stream holds one row at a time:

- `&str` fields borrow from the **row**, so use them before you ask for the next row.
- Rows with nothing in them are **not** skipped here. A row that holds only formatting arrives as a
  row of empty cells: `Option` fields become `None` and other fields fail. Check
  [`Row::is_empty`](crate::Row::is_empty) first, and skip rows whose cells are all empty, if the sheet
  has blank lines inside the data.
- [`Row::headings`](crate::Row::headings) gives one entry per column from column A, trimmed, with `""`
  for empty cells. Read it from the heading row of *this* sheet and reuse it.
- Rows are numbered as the sheet numbers them, so errors name the right row.

## Error messages

A row that cannot be turned into your type gives
[`Error::Deserialize`](crate::Error::Deserialize), with the row number **as Excel shows it** (the
first row is 1) and a message that names the column and the problem:

```rust
# #[cfg(feature = "serde")] {
use excel::write::Workbook as Writer;
use excel::{Error, Workbook};
use serde::Deserialize;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(0, 0, "Qty", None)?;
#     s.write(1, 0, 3.0, None)?;
#     s.write(2, 0, 2.5, None)?;
#     w.to_bytes()?
# };

#[derive(Debug, Deserialize)]
struct Line {
    #[serde(rename = "Qty")]
    qty: u32,
}

let book = Workbook::from_bytes(bytes)?;
let range = book.range("Data")?;
let results: Vec<_> = range.deserialize::<Line>().collect();
assert!(results[0].is_ok());
let err = results[1].as_ref().unwrap_err();
assert_eq!(err.to_string(), "row 3: column \"Qty\": 2.5 is not a whole number");
assert!(matches!(err, Error::Deserialize { row: 3, .. }));
# }
# Ok::<(), excel::Error>(())
```

Typical messages:

- `column "Qty": 2.5 is not a whole number`
- `column "Qty": "abc" is not a number`
- `column "Qty": the cell is empty, not a number`
- `column "Qty": the cell holds #N/A, not a number`
- `column "Qty": 300 doesn't fit in u8`

## Cells that hold errors

A cell that holds an Excel error (`#N/A`, `#DIV/0!` and so on) cannot become a value of your type,
so a row that reads one into a field fails with a message like the last one above. A column you do
not declare in your struct is ignored, so errors there do no harm. To read a column that may hold
errors, use [`Range::get`](crate::Range::get) and match on
[`Value::Error`](crate::Value::Error) yourself, or declare the field as
[`serde::de::IgnoredAny`](https://docs.rs/serde/latest/serde/de/struct.IgnoredAny.html) if you only
need the row to pass.

## Reading a table

```rust
# #[cfg(feature = "serde")] {
use excel::write::{Table, TableColumn, Workbook as Writer};
use excel::{Area, Workbook};
use serde::Deserialize;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     let s = w.sheet(id);
#     s.write(3, 1, 1.0, None)?; // something else on the sheet
#     s.add_table(Table::new("Stock", Area::new(5, 2, 7, 3), vec![TableColumn::new("Code"), TableColumn::new("On hand")]))?;
#     s.write(6, 2, "A1", None)?.write(6, 3, 5.0, None)?;
#     s.write(7, 2, "B2", None)?.write(7, 3, 9.0, None)?;
#     w.to_bytes()?
# };

#[derive(Deserialize)]
struct Stock {
    #[serde(rename = "Code")]
    code: String,
    #[serde(rename = "On hand")]
    on_hand: u32,
}

let book = Workbook::from_bytes(bytes)?;
let (_table, range) = book.table_range("Stock")?;
let stock: Vec<Stock> = range.deserialize().collect::<excel::Result<_>>()?;
assert_eq!(stock.len(), 2);
assert_eq!((stock[1].code.as_str(), stock[1].on_hand), ("B2", 9));
# }
# Ok::<(), excel::Error>(())
```
