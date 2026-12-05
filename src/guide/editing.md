# Editing

[`Editor`](crate::Editor) changes a workbook that already exists: add rows to a table, set cells.
It is for the file somebody built and keeps using, full of formatting, pivot tables, macros and
formulas, where "open it, change it, save it" must not lose anything.

```rust
use excel::{Area, Editor, NewValue, TableAppend, Workbook};
use excel::write::{Format, Table, TableColumn, Workbook as Writer};
# let bytes = {
#     let mut w = Writer::new();
#     let money = w.add_format(Format::new().num_format("#,##0.00"));
#     let id = w.add_sheet("Ledger")?;
#     let s = w.sheet(id);
#     s.add_table(Table::new("Ledger", Area::new(0, 0, 2, 2), vec![
#         TableColumn::new("Client"),
#         TableColumn::new("Amount").format(money),
#         TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
#     ]))?;
#     s.write(1, 0, "Example Traders", None)?.write(1, 1, 200.0, Some(money))?;
#     s.write(2, 0, "Sample Stores", None)?.write(2, 1, 50.0, Some(money))?;
#     w.to_bytes()?
# };

let mut editor = Editor::from_bytes(bytes)?; // or Editor::open("ledger.xlsx")?
editor.append("Ledger", TableAppend::new().set("Client", "Another Client").set("Amount", 120.0))?;
editor.set_cell("Ledger", 0, 4, "Checked")?;          // E1
editor.set_cell("Ledger", 5, 1, NewValue::Formula("=SUM(Ledger[Amount])".into()))?; // B6
let edited = editor.to_bytes()?; // or editor.save("ledger.xlsx")?

let book = Workbook::from_bytes(edited)?;
assert_eq!(book.table("Ledger")?.area, Area::new(0, 0, 3, 2));
let range = book.range_with_formulas("Ledger")?;
assert_eq!(range.get(3, 1).as_f64(), Some(120.0));
// The new row picked up the column's format and the VAT formula from the rows above it.
assert_eq!(range.style(3, 1), range.style(2, 1));
assert_eq!(range.formula(3, 2), Some("Ledger[[#This Row],[Amount]]*0.15"));
# Ok::<(), excel::Error>(())
```

## What it guarantees

- **Only what changes is rewritten.** A table append rewrites the table's definition and the rows it
  adds to. A `set_cell` rewrites that one row. Within a sheet, every other row is copied as it was.
- **Everything else is copied exactly.** Styles, pivot tables and their caches, macros, images, charts,
  comments, defined names, and extensions this crate knows nothing about are copied without being
  read, **still compressed**. This is why a file with features the crate cannot read can still be
  edited without damage.
- **It refuses rather than overwrites.** If an edit would land on data it was not asked to change, or
  needs something it cannot do safely, you get an [`Error`](crate::Error) and the file is untouched.
  It never silently destroys cells.
- **Saving is safe.** [`save`](crate::Editor::save) writes to a temporary file next to the target and
  then swaps it in, so a crash half way never leaves half a workbook.
- **Nothing changes until you save.** Edits are collected, and
  [`to_bytes`](crate::Editor::to_bytes) and [`save`](crate::Editor::save) apply them to the original
  bytes. Neither changes the `Editor`, so you may call them more than once.

What the crate does *not* promise is that the bytes of the **zip file** are identical: it writes a
new package with the same parts in the same order, and compresses the parts it rewrote itself.

## Opening

[`Editor::open`](crate::Editor::open) and [`Editor::from_bytes`](crate::Editor::from_bytes) work on
`.xlsx` and `.xlsm` files. They fail with:

- [`Error::Unsupported`](crate::Error::Unsupported) for an `.xls` file (Excel 97–2003): it can be
  read but not edited. Save it as `.xlsx` in Excel first.
- [`Error::Unsupported`](crate::Error::Unsupported) for an `.xlsb` file too: save it as `.xlsx` first.
- [`Error::Encrypted`](crate::Error::Encrypted) for a password-protected workbook opened without its
  password; use [`Editor::open_with_password`](crate::Editor::open_with_password). Plain `save` locks it
  again with the same password; `remove_password` saves it unlocked. See [Password-protected workbooks](crate::guide::passwords).
- [`Error::Zip`](crate::Error::Zip) and friends for a file that is not a workbook.

[`Editor::tables`](crate::Editor::tables) lists the tables as they are before any edit.

## Appending to a table

[`append(table, row)`](crate::Editor::append) adds a row to the bottom of a table. The row is a
[`TableAppend`](crate::TableAppend): column headings and the values to put under them.

```rust
use excel::{Editor, NewValue, TableAppend};
# use excel::{Area, write::{Table, TableColumn, Workbook as Writer}};
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Ledger")?;
#     let s = w.sheet(id);
#     s.add_table(Table::new("Ledger", Area::new(0, 0, 1, 2), vec![TableColumn::new("Date"), TableColumn::new("Client"), TableColumn::new("Amount")]))?;
#     s.write(1, 1, "Example", None)?.write(1, 2, 1.0, None)?;
#     w.to_bytes()?
# };

let mut editor = Editor::from_bytes(bytes)?;
editor.append(
    "Ledger", // not case sensitive
    TableAppend::new()
        .set("Date", NewValue::Date(excel::date::serial(2026, 12, 1)))
        .set("Client", "Sample Stores")
        .set("Amount", 99.5),
)?;
// Rows are added in the order you give them.
editor.append("Ledger", TableAppend::new().set("Client", "Another Client"))?;

// A column that does not exist is refused straight away.
assert!(matches!(
    editor.append("Ledger", TableAppend::new().set("Nope", 1.0)),
    Err(excel::Error::NoSuchColumn { .. })
));
let bytes = editor.to_bytes()?;
# assert_eq!(excel::Workbook::from_bytes(bytes)?.table("Ledger")?.area, Area::new(0, 0, 3, 2));
# Ok::<(), excel::Error>(())
```

What an appended row looks like:

- **Values you give** go in the column you name. Headings match ignoring case; setting a column twice
  keeps the last value.
- **Columns you leave out** take the column's calculated-column formula if it has one (with relative
  references moved to the new row, so `[@Amount]*0.15` stays right), and are left empty otherwise.
- **A formula you give** ([`NewValue::Formula`](crate::NewValue::Formula)) is translated as the writer translates formulas, with
  `[@Column]` resolved against this table. The cell shows its result once Excel recalculates.
- **Styles are inherited.** Each new cell takes the style of the cells above it in its column: the number
  format, font, fill and so on, including a different style for formula cells. The crate looks back
  through up to 200 rows to find each column's usual style.
- **The table grows**: its range and its filter range are extended to cover the new rows.
- **Conditional formats and data validations that covered the whole table** are stretched to the new
  last row. (Only ones that ran exactly to the table's old last row.)
- **Dynamic-array formulas** copy the "dynamic" marker from the cells above.

An append is refused ([`Error::Unsupported`](crate::Error::Unsupported) or
[`Error::Invalid`](crate::Error::Invalid)) when:

- the table has a **totals row** (adding rows above one is not supported yet);
- there are **cells below the table**, in the table's columns, where the new rows would go: the
  editor never writes over data that is in the way;
- the table already reaches the **last row** of the sheet;
- a value is NaN or infinite, or text is over 32,767 characters;
- the table or a column does not exist ([`Error::NoSuchTable`](crate::Error::NoSuchTable),
  [`Error::NoSuchColumn`](crate::Error::NoSuchColumn)).

## Setting cells

[`set_cell(sheet, row, col, value)`](crate::Editor::set_cell) sets one cell, with a zero-based row and
column. The `value` is anything that converts to a [`NewValue`](crate::NewValue):

| `NewValue` | Made from | Writes |
| --- | --- | --- |
| `Number(f64)` | `f64`, `i64` | A number. |
| `Text(String)` | `&str`, `String` | Text, stored in the cell itself (the shared string table is not touched). |
| `Date(f64)` | `NewValue::Date(serial)` | A number; the cell's existing format decides how it looks. |
| `Bool(bool)` | `bool` | TRUE or FALSE. |
| `Formula(String)` | `NewValue::Formula("=SUM(A1:A3)".into())` | A formula as typed in Excel, translated for the file. |
| `Blank` | `NewValue::Blank`, `None` | Nothing; the cell keeps its format. |

`Option<T>` converts too: `None` is `Blank`.

```rust
use excel::{Editor, NewValue};
# use excel::write::Workbook as Writer;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     w.sheet(id).write(0, 0, "old", None)?;
#     w.to_bytes()?
# };
let mut editor = Editor::from_bytes(bytes)?;
editor
    .set_cell("Data", 0, 0, "new")?
    .set_cell("Data", 1, 0, 42.5)?
    .set_cell("Data", 2, 0, NewValue::Formula("=SUM(A2:A2)".into()))?
    .set_cell("Data", 3, 0, NewValue::Date(excel::date::serial(2026, 12, 1)))?
    .set_cell("Data", 4, 0, NewValue::Blank)?;
assert!(editor.set_cell("Nope", 0, 0, 1.0).is_err()); // no such sheet
let bytes = editor.to_bytes()?;
# let book = excel::Workbook::from_bytes(bytes)?;
# assert_eq!(book.range("Data")?.get(0, 0), excel::Value::Text("new"));
# Ok::<(), excel::Error>(())
```

- The cell **keeps its style**. If the cell is new, it takes the style of its row if the row is
  formatted, or else of its column, as typing into it in Excel does.
- Setting a cell inside a table resolves `[@Column]` in a formula against that table.
- The sheet name must match exactly here (unlike the reader, which ignores case).
- Setting the same cell twice keeps the last value. `set_cell` runs after table appends, so if both
  touch a cell the `set_cell` wins.
- Refused: a sheet that does not exist ([`Error::NoSuchSheet`](crate::Error::NoSuchSheet)), a cell past
  Excel's last (`Error::Invalid`), NaN or infinity, text over 32,767 characters, and a cell that
  holds a **shared formula's master** (the one cell whose formula the others point at): changing it
  would change all of them. Clear or change the others, or use Excel.
- Edits to the cells of a formula that other cells share are fine; only the master is protected.

## Recalculation

New formula cells have no stored result, and the crate does not calculate. So when there is any
edit, the crate does two things to the workbook:

- it marks the workbook to **recalculate everything when it opens** (`fullCalcOnLoad`), so Excel fills in
  every result the moment the file is opened; and
- it removes the **calculation chain** (`calcChain`), which lists formula cells and which Excel
  rebuilds anyway; leaving it would let it go stale.

A workbook you open and save without any edit is not touched by either. A program that reads the edited file *without*
calculating (this crate included) sees an empty value in the new formula cells, until Excel opens and
saves the file:

```rust
use excel::{Editor, NewValue, Value, Workbook};
# use excel::write::Workbook as Writer;
# let bytes = {
#     let mut w = Writer::new();
#     let id = w.add_sheet("Data")?;
#     w.sheet(id).write(0, 0, 2.0, None)?.write(1, 0, 3.0, None)?;
#     w.to_bytes()?
# };
let mut editor = Editor::from_bytes(bytes)?;
editor.set_cell("Data", 2, 0, NewValue::Formula("=SUM(A1:A2)".into()))?;
let book = Workbook::from_bytes(editor.to_bytes()?)?;
let range = book.range_with_formulas("Data")?;
assert_eq!(range.formula(2, 0), Some("SUM(A1:A2)"));
assert_eq!(range.get(2, 0), Value::Empty); // not calculated yet
# Ok::<(), excel::Error>(())
```

A dynamic-array formula needs a metadata part in the workbook. A workbook that has none gets
`Error::Unsupported` ("these formulas need dynamic-array metadata"): add one dynamic-array formula in
Excel first.

## What it refuses, and why

| Refused | Because |
| --- | --- |
| `.xls`, `.xlsb` and other non-`.xlsx` files | The editor works on the package parts of an `.xlsx`. |
| Password-protected workbooks | They are encrypted; nothing inside can be read or changed. |
| Appending under a **totals row** | Moving the totals row is not supported yet. |
| Appending where **cells already are** | It would overwrite data you did not ask to change. |
| Changing a **shared formula's master** | The other cells' formulas would change with it. |
| NaN or infinity, text over 32,767 characters, cells past the sheet | Excel cannot open such a file. |
| A dynamic array in a workbook with no dynamic-array metadata | Excel would repair the file. |
| Workbooks over 4 GB or with over 65,535 parts | The package writer's limits. |

Every refusal is an `Error` you can match on, and happens before anything is written, so the file on
disk is as it was.

## Saving safely

[`save(path)`](crate::Editor::save) is safe even when `path` is the file you opened. It builds the
edited workbook in memory, writes it to a temporary file beside the target (named
`.name.xlsx.excel-<process id>.tmp`), and then renames it over the target. If anything fails, the
temporary file is removed and the original is untouched.

If a person has the workbook open in Excel, Excel holds the file and will not let you replace it,
and a save from Excel afterwards would overwrite your edits. Check first with
[`is_open_in_excel`](crate::is_open_in_excel):

```rust,no_run
use excel::{Editor, NewValue};

let path = "ledger.xlsx";
if excel::is_open_in_excel(path) {
    eprintln!("Someone has {path} open in Excel; try again later.");
} else {
    let mut editor = Editor::open(path)?;
    editor.set_cell("Ledger", 0, 0, NewValue::Text("Updated".into()))?;
    editor.save(path)?;
}
# Ok::<(), excel::Error>(())
```

`is_open_in_excel` looks for Excel's `~$name.xlsx` lock file beside the workbook. It is a courtesy
check, not a lock: someone can open the file the moment after you check.

A good habit with files that matter: [`to_bytes`](crate::Editor::to_bytes) first, check the result
(for example by reading it back with [`Workbook::from_bytes`](crate::Workbook::from_bytes)), and only
then write it out.
