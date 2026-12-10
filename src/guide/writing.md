# Writing

[`excel::write::Workbook`](crate::write::Workbook) builds a new `.xlsx` from nothing. You add sheets,
write cells, and save. Everything is checked against Excel's rules as you go (or when you save), so
the file opens in Excel without the "we found a problem with some content" repair box.

The writer cannot open an existing file and add to it. To change a file somebody else made, use the
[`Editor`](crate::guide::editing).

```rust
use excel::write::{Format, Workbook};

let mut book = Workbook::new();
let bold = book.add_format(Format::new().bold());
let id = book.add_sheet("Report")?;
let sheet = book.sheet(id);
sheet.write(0, 0, "Region", Some(bold))?;
sheet.write(1, 0, "North", None)?;
let bytes = book.to_bytes()?; // or book.save("report.xlsx")?
# assert!(bytes.starts_with(b"PK"));
# Ok::<(), excel::Error>(())
```

## Workbooks and sheets

- [`Workbook::new`](crate::write::Workbook::new) makes an empty workbook.
- [`add_sheet(name)`](crate::write::Workbook::add_sheet) adds a worksheet at the end and gives back a
  [`SheetId`](crate::write::SheetId). The name must be 1 to 31 characters, none of `[ ] : * ? / \`,
  must not start or end with an apostrophe, and must not repeat another sheet's name (ignoring case).
  Anything else is [`Error::Invalid`](crate::Error::Invalid).
- [`sheet(id)`](crate::write::Workbook::sheet) gives the [`Worksheet`](crate::write::Worksheet) to
  write into.
- A workbook with no sheets gets one called `Sheet1` when saved, because Excel needs at least one.
- [`set_active`](crate::write::Workbook::set_active) chooses the sheet that opens first.
- [`set_title`](crate::write::Workbook::set_title), [`set_author`](crate::write::Workbook::set_author)
  and [`set_company`](crate::write::Workbook::set_company) fill in File, Info.

Sheet methods return `&mut Self`, so they chain: `sheet.write(...)?.write(...)?`. Calls that can fail
return `Result<&mut Self>`; calls that cannot just return `&mut Self`.

### Saving

- [`save(path)`](crate::write::Workbook::save) writes the file at `path`, replacing it if it exists.
  It writes straight to that path: if the process dies half way you can be left with a partial file.
  To be safe, write to a temporary name beside the target and rename it.
- [`to_bytes`](crate::write::Workbook::to_bytes) gives the file as a `Vec<u8>`, for an HTTP response,
  a database or a test.

Both take `&mut self` and **can be used once**: writing hands the cells over to the file, so a second
call returns [`Error::Unsupported`](crate::Error::Unsupported). Build another workbook to write
again. Problems Excel would repair the file for (every sheet hidden, two tables with one name,
overlapping merges) are found when you save, before anything is written.

## Cell values

[`Worksheet::write`](crate::write::Worksheet::write) takes a zero-based row and column, a value, and
an optional format:

```rust
use excel::write::{CellValue, Workbook};
use excel::CellError;

let mut book = Workbook::new();
let id = book.add_sheet("Values")?;
let s = book.sheet(id);
s.write(0, 0, "text", None)?;                              // &str
s.write(1, 0, 12.5, None)?;                                // f64
s.write(2, 0, 7, None)?;                                   // i32, i64 and u32 work too
s.write(3, 0, true, None)?;                                // bool
s.write(4, 0, CellValue::Date(excel::date::serial(2026, 11, 1)), None)?; // see Formats for the date format
s.write(5, 0, CellValue::Error(CellError::NotAvailable), None)?;
s.write(6, 0, CellValue::Blank, None)?;                    // empty, but keeps its format
s.write(7, 0, Some(3.5), None)?;                           // Some(x) writes x
s.write(8, 0, None::<f64>, None)?;                         // None is blank
s.write_at("B1", "same as (0, 1)", None)?;                 // A1-style address
# Ok::<(), excel::Error>(())
```

[`CellValue`](crate::write::CellValue) is what a cell can hold: `Number`, `Text`, `Bool`, `Date`,
`Error` and `Blank`. `f64`, `i64`, `i32`, `u32`, `&str`, `&String`, `bool` and `Option<T>` convert into
it, so you rarely name it.

- A **date** is a number. `CellValue::Date` is the same as `Number`, but says what you mean; give the
  cell a date [format](#formats) or it shows as a number. Make the serial with
  [`date::serial`](crate::date::serial) or [`date::serial_time`](crate::date::serial_time).
- **Empty text** is written as a blank cell, because Excel never stores an empty string.
- **NaN and infinity** are refused with `Error::Invalid`: Excel cannot store them.
- **Text** may be up to 32,767 characters; longer is refused.
- Control characters in text are escaped for you, so a tab or a bell character does not corrupt the
  file.
- Writing to a cell twice keeps the **last** write. Cells can be written in any order; rows are
  sorted when the workbook is saved.
- Rows and columns go up to Excel's last cell (row 1,048,575, column 16,383 when zero-based);
  beyond that is `Error::Invalid`.

## Formats

A [`Format`](crate::write::Format) is how a cell looks. You build one with methods, register it with
[`add_format`](crate::write::Workbook::add_format), and use the [`FormatId`](crate::write::FormatId)
it gives back. Registering the same format twice gives the same id, so it is fine to register inside
a loop, though it is tidier not to.

```rust
use excel::write::{Align, BorderStyle, Color, Format, VAlign, Workbook};

let mut book = Workbook::new();
let heading = book.add_format(
    Format::new()
        .font("Arial")
        .font_size(12.0)
        .bold()
        .italic()
        .underline()
        .strikeout()
        .font_color(Color::WHITE)
        .fill(Color::hex("#1F3864"))
        .align(Align::Center)
        .valign(VAlign::Center)
        .wrap()
        .indent(1)
        .border(BorderStyle::Thin, Some(Color::rgb(0x808080)))
        .border_bottom(BorderStyle::Double, None),
);
let money = book.add_format(Format::new().num_format("#,##0.00;[Red]-#,##0.00"));
let day = book.add_format(Format::new().num_format("dd mmm yyyy"));

let id = book.add_sheet("Formats")?;
let s = book.sheet(id);
s.write(0, 0, "Heading", Some(heading))?;
s.write(1, 0, -1234.5, Some(money))?;
s.write(2, 0, excel::write::CellValue::Date(excel::date::serial(2026, 11, 1)), Some(day))?;
# Ok::<(), excel::Error>(())
```

| Method | Sets |
| --- | --- |
| [`font(name)`](crate::write::Format::font) | The typeface, 1 to 31 characters. The default is Calibri. |
| [`font_size(points)`](crate::write::Format::font_size) | Point size. Excel takes 1 to 409; anything outside is brought into line, and NaN is ignored. The default is 11. |
| [`bold`](crate::write::Format::bold), [`italic`](crate::write::Format::italic), [`underline`](crate::write::Format::underline), [`strikeout`](crate::write::Format::strikeout) | Those font styles. |
| [`font_color(color)`](crate::write::Format::font_color) | Text colour. |
| [`fill(color)`](crate::write::Format::fill) | A solid background colour. |
| [`num_format(code)`](crate::write::Format::num_format) | A number format code such as `#,##0.00`, `0%` or `dd mmm yyyy`, up to 255 characters. The ones Excel has built in are stored by number; anything else becomes a custom format. |
| [`align(Align)`](crate::write::Format::align) | `Left`, `Center`, `Right`, `Fill`, `Justify` or `CenterAcross` (centre across selection). |
| [`valign(VAlign)`](crate::write::Format::valign) | `Top`, `Center` or `Bottom`. |
| [`wrap`](crate::write::Format::wrap) | Wrap long text onto more lines. |
| [`indent(level)`](crate::write::Format::indent) | Indent text by that many steps. |
| [`border(style, color)`](crate::write::Format::border) | The same border on all four sides. |
| [`border_bottom(style, color)`](crate::write::Format::border_bottom) | A border on the bottom edge. |
| [`border_top`](crate::write::Format::border_top), [`border_left`](crate::write::Format::border_left), [`border_right`](crate::write::Format::border_right) | A border on that edge alone, such as the outer line of a boxed table. A one-edge border wins over `border` on its edge. |

[`BorderStyle`](crate::write::BorderStyle) is `Thin`, `Medium`, `Thick`, `Dashed`, `Dotted`, `Double` or
`Hair`. A border colour of `None` is automatic (black).

[`Color`](crate::write::Color) is an RGB colour: [`Color::rgb(0xRRGGBB)`](crate::write::Color::rgb),
[`Color::hex("#1F3864")`](crate::write::Color::hex) (a `#` is optional; text it cannot read is
black), or the constants `Color::WHITE` and `Color::BLACK`.

[`Format::merged_with(&other)`](crate::write::Format::merged_with) lays one format over another and
gives a new one: anything `other` sets wins, and bold, italic, underline, strikeout and wrap stay on
if either has them. Use it to build a "money, but bold" from two parts.

[`Workbook::format(id)`](crate::write::Workbook::format) gives back the `Format` behind an id.

Formats are limited: a font name must be 1 to 31 characters and a number format at most 255, or
saving fails with `Error::Invalid`. There is no `Format` for protection, text rotation, patterns
other than solid, or diagonal borders yet.

## Column widths and row heights

```rust
use excel::write::{Format, Workbook};

let mut book = Workbook::new();
let shaded = book.add_format(Format::new().fill(excel::write::Color::hex("#F2F2F2")));
let id = book.add_sheet("Layout")?;
let s = book.sheet(id);
s.set_column_width(0, 0, 30.0)         // column A, 30 characters wide
    .set_column_width(2, 4, 12.0)      // columns C to E
    .set_column_format(5, 5, shaded)   // column F: empty cells and new cells take this format
    .hide_columns(6, 6)                // column G is hidden
    .set_row_height(0, 28.0)           // row 1 is 28 points tall
    .hide_row(3)                       // row 4 is hidden
    .set_zoom(125)                     // 125%
    .hide_gridlines();
# Ok::<(), excel::Error>(())
```

- [`set_column_width(first, last, width)`](crate::write::Worksheet::set_column_width): the width is in
  characters, as in Excel's Column Width box, and goes up to 255. A width that is not a number is
  ignored. Only the columns in the range change, so settings on the columns beside it are kept.
- [`set_column_format`](crate::write::Worksheet::set_column_format) gives columns a format for their
  empty cells and for cells written with no format of their own.
- [`hide_columns`](crate::write::Worksheet::hide_columns) and
  [`hide_row`](crate::write::Worksheet::hide_row) hide.
- [`set_row_height(row, points)`](crate::write::Worksheet::set_row_height): up to 409.5 points. A
  height that is not a number is ignored.
- [`set_zoom`](crate::write::Worksheet::set_zoom) takes 10 to 400.
- [`hide_gridlines`](crate::write::Worksheet::hide_gridlines) turns the gridlines off.
- [`set_tab_color`](crate::write::Worksheet::set_tab_color) colours the sheet's tab.

## Frozen panes

[`freeze_panes(row, col)`](crate::write::Worksheet::freeze_panes) freezes the rows above `row` and the
columns left of `col`, as Excel's Freeze Panes does when the cursor is on that cell. `freeze_panes(1,
0)` keeps the first row (a heading row) in view; `freeze_panes(1, 1)` also keeps column A;
`freeze_panes(0, 0)` removes a freeze.

```rust
# let mut book = excel::write::Workbook::new();
# let id = book.add_sheet("Data")?;
book.sheet(id).freeze_panes(1, 0);
# Ok::<(), excel::Error>(())
```

## Tables

A [`Table`](crate::write::Table) is Excel's Insert, Table: a named block with a heading row, filter
buttons, banded rows, and **calculated columns** that fill themselves in.

```rust
use excel::write::{Format, Table, TableColumn, Workbook};
use excel::Area;

let mut book = Workbook::new();
let money = book.add_format(Format::new().num_format("#,##0.00"));
let id = book.add_sheet("Invoices")?;
let s = book.sheet(id);

// Area::new(first_row, first_col, last_row, last_col): the heading row and three data rows, three columns.
s.add_table(
    Table::new(
        "Invoices",
        Area::new(0, 0, 3, 2),
        vec![
            TableColumn::new("Customer"),
            TableColumn::new("Amount").format(money),
            TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
        ],
    )
    .style("Table Style Light 9"),
)?;
// You do not write the headings: the table does. Write the data.
s.write(1, 0, "Example Traders", None)?.write(1, 1, 200.0, Some(money))?;
s.write(2, 0, "Sample Stores", None)?.write(2, 1, 50.0, Some(money))?;
s.write(3, 0, "Another Client", None)?.write(3, 1, 75.0, Some(money))?;
// The VAT cells fill themselves. Write a value into one and it keeps that value as an override.
s.write(3, 2, 0.0, Some(money))?;
# Ok::<(), excel::Error>(())
```

How a table works:

- The `Area` covers the heading row and every data row. The table needs at least one data row.
- The number of columns in the `Area` must equal the number of `TableColumn`s.
- **Headings are written for you** from the column names. A heading must be text with something in
  it, no longer than 255 characters, and no two may be the same (ignoring case).
- A **calculated column** ([`TableColumn::formula`](crate::write::TableColumn::formula)) puts its formula
  in every data row you did not write a value into. Write as you would in Excel, with `[@Column]` for
  "this row"; the crate stores the long form Excel needs. See [Formulas](#formulas).
- [`TableColumn::format`](crate::write::TableColumn::format) gives the column's cells a format. New rows
  someone types into the table in Excel take it too.
- [`Table::style`](crate::write::Table::style) takes one of Excel's table style names (`TableStyleMedium2`,
  `TableStyleLight9`, ...). Spaces are removed, so `"Table Style Light 9"` works. The default is
  `TableStyleMedium2`, Excel's blue.
- [`Table::without_filter`](crate::write::Table::without_filter) hides the filter buttons.
- A table's name must start with a letter, underscore or backslash, contain only letters, digits,
  underscores, dots and backslashes, be at most 255 characters, and not look like a cell reference
  (`A1`, `R1C1`). Table names are unique in the whole workbook, ignoring case.
- Tables cannot overlap each other, a merged area or a plain-range filter.
- There is no totals row yet.

## Formulas

[`Worksheet::formula`](crate::write::Worksheet::formula) takes the formula **as you type it in Excel**,
with or without the leading `=`:

```rust
use excel::write::{CellValue, Format, Table, TableColumn, Workbook};
use excel::Area;

let mut book = Workbook::new();
let money = book.add_format(Format::new().num_format("#,##0.00"));
let id = book.add_sheet("Calc")?;
let s = book.sheet(id);
s.add_table(Table::new("Items", Area::new(0, 0, 2, 1), vec![TableColumn::new("Name"), TableColumn::new("Price")]))?;
s.write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
s.write(2, 0, "Ruler", None)?.write(2, 1, 8.0, None)?;

// A formula, its format, and the result Excel shows until it recalculates.
s.formula(4, 1, "=SUM(Items[Price])", Some(money), 20.5)?;
// Newer functions and table references are written the way you type them.
s.formula(5, 1, "=XLOOKUP(\"Pen\",Items[Name],Items[Price])", None, 12.5)?;
// The result is optional: say Blank and Excel works it out when the file opens.
s.formula(6, 1, "=AVERAGE(Items[Price])", None, CellValue::Blank)?;
// An A1-style address works too.
s.formula_at("B8", "=B5*2", None, 25.0)?;
# Ok::<(), excel::Error>(())
```

The arguments are the row, column, formula, format and **cached result**. The cached result is what
Excel (and any program that reads the file, including this crate) shows until the workbook is
calculated. The writer marks every workbook to **recalculate when it opens**, so the cached result
may be `CellValue::Blank`; give a real one when other programs will read the file without Excel.
This crate does not calculate formulas.

### What is done for you

The file format does not store formulas the way Excel shows them. Excel's own file would hold
`_xlfn.XLOOKUP(Items[[#This Row],[Name]],...)` and refuse to open one with `XLOOKUP(` or `[@Name]`.
The writer translates, so you write what you see in Excel:

| You write | The file stores |
| --- | --- |
| `=XLOOKUP(...)`, `=TEXTJOIN(...)`, `=IFS(...)` and every other function Excel added after 2007 | `_xlfn.XLOOKUP(...)` and so on |
| `=FILTER(...)`, `=SORT(...)`, `=UNIQUE(...)` | `_xlfn._xlws.FILTER(...)` and so on |
| `=[@Amount]*2` in a table | `Invoices[[#This Row],[Amount]]*2` |
| `=T[@Amount]` | `T[[#This Row],[Amount]]` |
| `=SUM(A6#)` (spill reference) | `SUM(_xlfn.ANCHORARRAY(A6))` |
| `=GROUPBY(A:A,B:B,SUM)` (a function passed by name) | `_xlfn.GROUPBY(A:A,B:B,_xleta.SUM)` |
| `=LET(x,A1*2,x+1)` and `LAMBDA` parameters | `_xlfn.LET(_xlpm.x,A1*2,_xlpm.x+1)` |

Text inside quotes is never touched, and a formula that is already in the stored form is left
alone. You can see exactly what will be stored with
[`formula::to_file`](crate::formula::to_file), and undo it with
[`formula::to_display`](crate::formula::to_display):

```rust
use excel::formula;

let stored = formula::to_file("=XLOOKUP([@Name],Prices[Name],Prices[Price])", Some("Invoices"));
assert_eq!(stored.text, "_xlfn.XLOOKUP(Invoices[[#This Row],[Name]],Prices[Name],Prices[Price])");
assert!(stored.dynamic); // XLOOKUP returns an array
assert_eq!(formula::to_display(&stored.text), "=XLOOKUP(Invoices[[#This Row],[Name]],Prices[Name],Prices[Price])");
```

Note that `to_display` shows the long table form (`Invoices[[#This Row],[Name]]`) as it is: it only
removes the prefixes.

`[@Column]` only makes sense in a cell inside a table, because it needs the table's name. The
writer works that out from where the cell is.

### Dynamic arrays

A formula that **returns an array** (`FILTER`, `SORT`, `UNIQUE`, `XLOOKUP`, `GROUPBY` and friends)
has to be flagged in the file as a dynamic array, or Excel shows it with an `@` in front and
does not spill. The writer does this for every function it knows returns an array, and adds the
workbook part Excel needs for it. For a formula whose functions are not on that list (`=MMULT(...)`,
or plain arithmetic on a range such as `=A1:A9*2`), use
[`dynamic_formula`](crate::write::Worksheet::dynamic_formula), which always spills:

```rust
use excel::write::Workbook;

let mut book = Workbook::new();
let id = book.add_sheet("Spill")?;
let s = book.sheet(id);
for r in 0..3 { s.write(r, 0, f64::from(r) + 1.0, None)?; }
s.dynamic_formula(0, 2, "=A1:A3*2", None)?; // fills C1:C3 when Excel calculates
s.formula(0, 4, "=SORT(A1:A3,1,-1)", None, excel::write::CellValue::Blank)?; // knows SORT spills
# Ok::<(), excel::Error>(())
```

A dynamic array has no cached result when written with `dynamic_formula`.

### Shared formulas

When a run of cells down a column holds the **same** formula with no relative references (a total
that is `=$C$8/2` ten times, say), the writer stores it once and lets the rest point at it, as Excel's
shared formulas do. It makes files smaller and quicker to open. It is on by default, and a formula
with a table reference is never shared, because Excel will not open a file that does that.
[`set_shared_formulas(false)`](crate::write::Workbook::set_shared_formulas) turns it off.

A formula longer than 8,192 characters is refused.

## Conditional formatting

[`conditional_format(areas, rule, format)`](crate::write::Worksheet::conditional_format) formats the
cells in one or more areas when a [`Rule`](crate::write::Rule) is true. The `Format` says how they
look *when it applies*; only its font, fill, number format and borders are used.

```rust
use excel::write::{Color, Format, Rule, Workbook};
use excel::Area;

let mut book = Workbook::new();
let id = book.add_sheet("Scores")?;
let s = book.sheet(id);
for r in 0..5 { s.write(r, 0, f64::from(r) * 25.0, None)?; }

let red = Format::new().fill(Color::hex("#FFC7CE")).font_color(Color::hex("#9C0006"));
let bold = Format::new().bold();

// When a formula is true. It is written for the top-left cell of the first area;
// Excel moves its relative references along for every other cell.
s.conditional_format(&[Area::new(0, 0, 4, 0)], Rule::Expression("=A1<50".into()), red.clone());
// When the cell compares with a value (or a formula).
s.conditional_format(&[Area::new(0, 0, 4, 0)], Rule::CellIs("greaterThan", "90".into(), None), bold.clone());
s.conditional_format(&[Area::new(0, 0, 4, 0)], Rule::CellIs("between", "40".into(), Some("60".into())), bold);
# Ok::<(), excel::Error>(())
```

- [`Rule::Expression`](crate::write::Rule::Expression) takes a formula, with or without `=`.
- [`Rule::CellIs`](crate::write::Rule::CellIs)`(operator, first, second)` compares the cell. The operator is
  one of `greaterThan`, `lessThan`, `equal`, `notEqual`, `greaterThanOrEqual`, `lessThanOrEqual`,
  `between` and `notBetween`. Use the second value only for `between` and `notBetween`.
  The operator is not checked: a misspelt one makes a file Excel complains about.
- Formulas are translated as described above.

## Data validation

[`DataValidation`](crate::write::DataValidation) restricts what may be typed into some cells, or gives
them a dropdown. Make one with a constructor, adjust it with the methods, and add it with
[`data_validation`](crate::write::Worksheet::data_validation).

```rust
use excel::write::{DataValidation, Workbook};
use excel::Area;

let mut book = Workbook::new();
let id = book.add_sheet("Form")?;
let s = book.sheet(id);

// A dropdown of fixed choices.
s.data_validation(DataValidation::list_of(Area::new(1, 0, 20, 0), &["Open", "Closed", "On hold"]));
// A dropdown from a range, a named range or a table column.
s.data_validation(DataValidation::list_from(Area::new(1, 1, 20, 1), "=StatusList").warning());
// A whole number of at least 1, with messages.
s.data_validation(
    DataValidation::whole(Area::new(1, 2, 20, 2), "greaterThanOrEqual", 1.0)
        .input_message("Quantity", "Enter 1 or more")
        .error_message("Not allowed", "The quantity must be a whole number, 1 or more"),
);
// A date between two serial numbers, text up to 40 characters, a formula.
s.data_validation(DataValidation::date_between(Area::new(1, 3, 20, 3), excel::date::serial(2026, 1, 1), excel::date::serial(2026, 12, 31)));
s.data_validation(DataValidation::text_up_to(Area::new(1, 4, 20, 4), 40).information());
s.data_validation(DataValidation::custom(Area::new(1, 5, 20, 5), "=COUNTIF($F$2:$F$21,F2)=1"));
# Ok::<(), excel::Error>(())
```

| Constructor | Allows |
| --- | --- |
| [`list_of(area, &[choices])`](crate::write::DataValidation::list_of) | One of the fixed choices. |
| [`list_from(area, source)`](crate::write::DataValidation::list_from) | One of the values in a range, name or table column. |
| [`whole(area, operator, value)`](crate::write::DataValidation::whole) | A whole number compared with a value. |
| [`decimal(area, operator, value)`](crate::write::DataValidation::decimal) | A number compared with a value. |
| [`date(area, operator, serial)`](crate::write::DataValidation::date) | A date compared with a serial number. |
| [`date_between(area, first, last)`](crate::write::DataValidation::date_between) | A date from `first` to `last`. |
| [`text_up_to(area, max)`](crate::write::DataValidation::text_up_to) | Text no longer than `max` characters. |
| [`custom(area, formula)`](crate::write::DataValidation::custom) | Anything that makes the formula true. |

The operators are the same strings as for conditional formats. By default a bad value is **refused**
(the "stop" style); [`warning`](crate::write::DataValidation::warning) lets the person keep it after a
warning, and [`information`](crate::write::DataValidation::information) only tells them.
[`input_message`](crate::write::DataValidation::input_message) is the hint shown when the cell is
selected, [`error_message`](crate::write::DataValidation::error_message) the message shown for a bad
value, and [`without_dropdown`](crate::write::DataValidation::without_dropdown) hides a list's arrow.

Limits Excel enforces, and so does the writer when you save: a list or formula of at most 255
characters (so a typed list of choices has to be short), a message title of at most 32 characters and
a message of at most 255.

## Merged cells

[`merge(area)`](crate::write::Worksheet::merge) merges cells. Write the value into the top-left cell;
the others stay empty.

```rust
use excel::write::{Align, Format, Workbook};
use excel::Area;

let mut book = Workbook::new();
let centre = book.add_format(Format::new().bold().align(Align::Center));
let id = book.add_sheet("Report")?;
let s = book.sheet(id);
s.write(0, 0, "Quarterly report", Some(centre))?.merge(Area::new(0, 0, 0, 3));
# Ok::<(), excel::Error>(())
```

Merges that overlap each other, run back to front or past Excel's last cell, or overlap a table are
refused when you save.

## Hyperlinks

[`hyperlink(row, col, link, format)`](crate::write::Worksheet::hyperlink) writes a link into a cell. The
cell shows the link's text, or its address if you gave none. With no format it looks like a link in
Excel: blue and underlined.

```rust
use excel::write::{Hyperlink, Workbook};

let mut book = Workbook::new();
let id = book.add_sheet("Links")?;
book.add_sheet("Rates 2026")?;
let s = book.sheet(id);
s.hyperlink(0, 0, Hyperlink::url("https://example.com").text("Our site").tip("Opens in your browser"), None)?;
s.hyperlink(1, 0, Hyperlink::url("mailto:someone@example.com"), None)?;
s.hyperlink(2, 0, Hyperlink::url("file:///C:/Reports/Sales.xlsx").text("Sales file"), None)?;
s.hyperlink(3, 0, Hyperlink::internal("'Rates 2026'!A1").text("Go to the rates"), None)?;
# Ok::<(), excel::Error>(())
```

- [`Hyperlink::url`](crate::write::Hyperlink::url) is a link outside the workbook (`https://`,
  `mailto:`, `file:///`), up to 2,079 characters.
- [`Hyperlink::internal`](crate::write::Hyperlink::internal) is a place in this workbook (`Rates!A1`,
  `'Sales 2026'!B2:C9`, or a defined name), up to 255 characters.
- [`text`](crate::write::Hyperlink::text) is what the cell shows; [`tip`](crate::write::Hyperlink::tip) is
  the tip shown when the pointer rests on it.
- An empty address, one over the limit, or more than 65,530 links on one sheet is `Error::Invalid`.
- A second link on a cell replaces the first.

## Notes

[`note(row, col, note)`](crate::write::Worksheet::note) puts a note (the yellow box that shows when you
point at a cell) on a cell:

```rust
use excel::write::{Note, Workbook};

let mut book = Workbook::new();
let id = book.add_sheet("Checks")?;
book.sheet(id)
    .write(0, 0, 710.49, None)?
    .note(0, 0, Note::new("Checked against the bank statement").author("Alex").size(220, 90))?;
# Ok::<(), excel::Error>(())
```

[`Note::new`](crate::write::Note::new) takes the text (up to 32,767 characters),
[`author`](crate::write::Note::author) says who wrote it, and
[`size`](crate::write::Note::size) sets the box in pixels (the default is 144 by 79, as Excel makes it;
it is kept between 20 and 2,000). A second note on the same cell replaces the first. Notes are hidden
until the pointer rests on the cell.

## Autofilter

[`autofilter(area)`](crate::write::Worksheet::autofilter) adds filter buttons to the first row of a plain
range (Data, Filter). A table already has its own filter; use this for a range that is *not* a table.
A sheet has one: calling it again replaces the range. An area that overlaps a table is refused when
you save.

```rust
# let mut book = excel::write::Workbook::new();
# let id = book.add_sheet("Data")?;
book.sheet(id).autofilter(excel::Area::new(0, 0, 99, 4)); // A1:E100
# Ok::<(), excel::Error>(())
```

## Rich text

[`write_rich`](crate::write::Worksheet::write_rich) writes text whose pieces have different fonts. Each
piece is its text and, if you want, the [`Format`](crate::write::Format) whose font it takes (bold,
italic, underline, strikeout, colour, size, name). A piece with `None` is in Excel's default font.
The last argument is the cell's own format.

```rust
use excel::write::{Color, Format, Workbook};

let mut book = Workbook::new();
let id = book.add_sheet("Totals")?;
let bold = Format::new().bold();
let red = Format::new().italic().font_color(Color::rgb(0xC00000)).font_size(14.0);
book.sheet(id).write_rich(
    0,
    0,
    &[("Total: ", Some(&bold)), ("R 1,200", Some(&red)), (" (excl. VAT)", None)],
    None,
)?;
# Ok::<(), excel::Error>(())
```

The whole text may be up to 32,767 characters. Only the font parts of each piece's `Format` apply.

## Images

[`insert_image(row, col, image)`](crate::write::Worksheet::insert_image) puts a picture on the sheet with
its top left corner at a cell. [`Image`](crate::write::Image) takes PNG, JPEG and GIF files. The pixel
size, and the resolution when the file says one, are read from the file's header, so the picture comes
out the size Excel would give it if you inserted it by hand.

```rust
use excel::write::{Image, Workbook};
# // A made-up GIF header: the writer only reads the size from it, so this keeps the example short.
# let picture = [b"GIF89a".as_slice(), &[100, 0, 50, 0]].concat();

let logo = Image::from_bytes(picture)? // or Image::from_path("logo.png")?
    .scale(0.5, 0.5)   // half size; or .size(200, 100) for pixels
    .offset(4, 4)      // 4 pixels right and down from the cell's corner
    .alt_text("Company logo");
assert_eq!((logo.pixel_width(), logo.pixel_height()), (100, 50));

let mut book = Workbook::new();
let id = book.add_sheet("Pictures")?;
book.sheet(id).insert_image(1, 1, logo);
# Ok::<(), excel::Error>(())
```

- [`Image::from_path`](crate::write::Image::from_path) and
  [`Image::from_bytes`](crate::write::Image::from_bytes) refuse anything that is not a readable PNG,
  JPEG or GIF, or has no pixels, with `Error::Invalid`.
- [`scale(x, y)`](crate::write::Image::scale) stretches (`1.0` is natural size);
  [`size(width, height)`](crate::write::Image::size) sets the displayed size in pixels (96 to the inch).
- [`offset(x, y)`](crate::write::Image::offset) moves it within the cell, and
  [`alt_text`](crate::write::Image::alt_text) is for screen readers.
- Pictures and charts on one sheet share one drawing. The same picture bytes used twice are stored
  once in the file.

## Charts

[`insert_chart(row, col, chart)`](crate::write::Worksheet::insert_chart) puts a
[`Chart`](crate::write::Chart) on the sheet. A chart is a kind, a title, and one or more
[`Series`](crate::write::Series): ranges of cells. Excel reads the ranges itself, so the chart follows
the cells when they change.

```rust
use excel::write::{Chart, ChartKind, Color, Grouping, Legend, Series, Workbook};

let mut book = Workbook::new();
let id = book.add_sheet("Data")?;
let s = book.sheet(id);
s.write(0, 0, "Month", None)?.write(0, 1, "Widgets", None)?.write(0, 2, "Gadgets", None)?;
for (i, m) in ["Jan", "Feb", "Mar", "Apr"].iter().enumerate() {
    let r = i as u32 + 1;
    s.write(r, 0, *m, None)?.write(r, 1, 10.0 + f64::from(r), None)?.write(r, 2, 20.0 - f64::from(r), None)?;
}

let chart = Chart::new(ChartKind::Column)
    .title("Sales by month")
    .series(Series::new("B2:B5").name_from("B1").categories("A2:A5").colour(Color::hex("#1F77B4")))
    .series(Series::new("Data!$C$2:$C$5").name("Gadgets").categories("A2:A5"))
    .x_axis_title("Month")
    .y_axis_title("Units")
    .legend(Legend::Bottom)
    .grouping(Grouping::Stacked)
    .size(640, 360)
    .offset(8, 4)
    .alt_text("Units sold each month, stacked");
s.insert_chart(1, 4, chart)?; // top left corner at E2
# Ok::<(), excel::Error>(())
```

**Series ranges** are written `Sheet1!$A$2:$A$10`, `'My Data'!A2:A10`, or just `A2:A10` (the sheet
the chart sits on). Sheet names are quoted for you where Excel needs it. A range that is not a range
is `Error::Invalid`, and so is a chart with no series. A series can take its name as text
([`name`](crate::write::Series::name)) or from a cell
([`name_from`](crate::write::Series::name_from)), its labels from
[`categories`](crate::write::Series::categories), and a [`colour`](crate::write::Series::colour).

**Kinds** ([`ChartKind`](crate::write::ChartKind)):

| Kind | Draws |
| --- | --- |
| `Column` | Vertical bars. |
| `Bar` | Horizontal bars. |
| `Line` | Lines with markers. |
| `Pie` | A pie. Only the first series is drawn. |
| `Doughnut` | A pie with a hole, one ring for each series. |
| `Scatter` | Points on an x and y axis: a series' categories are its x values. |
| `Area` | Filled areas under lines. |

**Grouping** ([`Grouping`](crate::write::Grouping)) says how the series sit together in a column, bar, line
or area chart: `Clustered` (the default: side by side for column and bar, each on its own for line and
area), `Stacked` (piled on top of each other), or `PercentStacked` (piled up and scaled so each
category adds to 100%). Pie, doughnut and scatter charts ignore it.

**Legend** ([`Legend`](crate::write::Legend)) is `Right` (the default), `Left`, `Top`, `Bottom` or
`None`.

The chart is 480 by 288 pixels unless you call [`size`](crate::write::Chart::size). Series colours apply
to bars, lines and areas; a pie or doughnut keeps Excel's own colours.

## Defined names

[`define_name(name, refers_to)`](crate::write::Workbook::define_name) defines a name for the whole
workbook, as Formulas, Name Manager does. [`define_sheet_name`](crate::write::Workbook::define_sheet_name)
defines one local to a sheet. The target is a formula, written as you would type it:

```rust
use excel::write::{DataValidation, Workbook};
use excel::Area;

let mut book = Workbook::new();
let lists = book.add_sheet("Lists")?;
let form = book.add_sheet("Form")?;
for (i, s) in ["Open", "Closed"].iter().enumerate() {
    book.sheet(lists).write(i as u32, 0, *s, None)?;
}
book.define_name("StatusList", "=Lists!$A$1:$A$2");
book.define_sheet_name(form, "FirstRow", "=Form!$A$1:$Z$1"); // only visible on the Form sheet
book.sheet(form).data_validation(DataValidation::list_from(Area::new(1, 0, 20, 0), "=StatusList"));
# Ok::<(), excel::Error>(())
```

Names are written in alphabetical order, as Excel does, and a sheet with an
[`autofilter`](crate::write::Worksheet::autofilter) gets the hidden `_xlnm._FilterDatabase` name Excel
keeps for it. Names are not checked for Excel's naming rules, so use letters, digits, underscores and
dots, and do not make one that looks like a cell (`A1`).

## Old .xls files

[`save_as(path, FileFormat::Xls)`](crate::write::Workbook::save_as) and
[`to_bytes_as`](crate::write::Workbook::to_bytes_as) write the workbook as an Excel 97-2003 file, for
the program or the person who still needs one. The same rules apply: it is written once, and a
workbook that was refused can be fixed and written again.

```rust
use excel::FileFormat;
use excel::write::Workbook;

let mut book = Workbook::new();
let id = book.add_sheet("Sales")?;
book.sheet(id).write(0, 0, "Total", None)?.formula(0, 1, "=SUM(B2:B9)", None, 0.0)?;
let bytes = book.to_bytes_as(FileFormat::Xls)?; // or book.save_as("sales.xls", FileFormat::Xls)?
# assert_eq!(&bytes[..4], [0xD0, 0xCF, 0x11, 0xE0]);
# Ok::<(), excel::Error>(())
```

**What is written:** values, dates, number formats, fonts, fills, borders and alignment, column
widths, row heights, hidden rows, columns and sheets, merged cells, frozen panes, zoom, the active
sheet, defined names (workbook and sheet), tab colours, and the title, author and company. Formulas
are written with their cached result, and Excel recalculates them when the file opens.

**Limits of the format**, all checked before anything is written: 65,536 rows and 256 columns (column
`IV`), 4,000 different cell formats, 500 fonts, 250 custom number formats, text up to 32,767
characters, formulas up to 1,024 characters, 30 arguments to a function and functions nested 7 deep.
Colours beyond the 56 in the old palette use the nearest one.

**What is refused**, with an `Error::Unsupported` that names the sheet and the feature: tables,
conditional formatting, data validation, hyperlinks, notes, pictures and charts, autofilters and
rich text. A formula can use any function the old format has (about 250, plus `IFERROR`, `SUMIFS`,
`COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS` and the add-in functions such as `EDATE`, `EOMONTH`,
`NETWORKDAYS` and `WORKDAY`). One that uses a newer function (`XLOOKUP`, `FILTER`, `LET` and the
rest), a dynamic array, a table reference or another workbook gives `Error::Unsupported` naming the
function and the cell, because the old format has no way to write it.

## Hiding sheets

[`Worksheet::hide`](crate::write::Worksheet::hide) hides a sheet's tab (the person can unhide it in
Excel). At least one sheet has to stay visible, or saving fails with `Error::Invalid`: Excel cannot
open a workbook with every sheet hidden. The crate cannot write a "very hidden" sheet.

```rust
# let mut book = excel::write::Workbook::new();
book.add_sheet("Report")?;
let lookups = book.add_sheet("Lookups")?;
book.sheet(lookups).hide();
# Ok::<(), excel::Error>(())
```

## Printing and protecting

A sheet carries Excel's Page Layout settings and a header and footer:

```rust
use excel::write::{Paper, Workbook};

let mut book = Workbook::new();
let id = book.add_sheet("Payroll")?;
let sheet = book.sheet(id);
sheet.set_landscape().set_paper(Paper::A4).fit_to_pages(1, 0).set_margins(0.4, 0.4, 0.75, 0.75);
sheet.center_horizontally().protect();
sheet.set_footer("&L&8A Firm: payroll&R&8Page &P of &N")?;
# Ok::<(), excel::Error>(())
```

`fit_to_pages(1, 0)` keeps every column on one page and lets the rows run on. Header and footer text
uses Excel's codes (`&L`, `&C`, `&R` for the parts, `&P` page, `&N` pages, `&A` sheet name, `&8` font
size, `&&` a literal `&`), at most 255 characters.
[`protect`](crate::write::Worksheet::protect) locks the sheet against typing with no password; filtering
and sorting still work, and anyone can unprotect it. These are written to `.xlsx` only.

### The same bytes every time

A workbook says when it was made, so writing the same cells twice gives different files.
[`Workbook::set_made_at`](crate::write::Workbook::set_made_at) fixes that moment: a program that
rewrites a report on a timer can compare the new bytes with the file on disk and leave it alone when
nothing changed.

## Compression

[`set_compression(level)`](crate::write::Workbook::set_compression) takes 1 (fastest) to 9 (smallest);
the default is 6, the level Excel uses. Large sheets are built and compressed on every core, so the
level matters less to speed than you might think. See [Performance and memory](crate::guide::performance).

```rust
# let mut book = excel::write::Workbook::new();
book.set_compression(9);
# Ok::<(), excel::Error>(())
```

## A bigger example

```rust
use excel::write::{Align, CellValue, Chart, ChartKind, Color, DataValidation, Format, Hyperlink, Rule, Series, Table, TableColumn, Workbook};
use excel::Area;

let mut book = Workbook::new();
book.set_title("Sales report").set_author("Example Ltd");

let head = book.add_format(Format::new().bold().font_color(Color::WHITE).fill(Color::hex("#1F3864")).align(Align::Center));
let money = book.add_format(Format::new().num_format("#,##0.00"));
let day = book.add_format(Format::new().num_format("dd mmm yyyy"));

let sales = book.add_sheet("Sales")?;
let s = book.sheet(sales);
s.write(0, 0, "Sales report", Some(head))?.merge(Area::new(0, 0, 0, 3));
s.add_table(Table::new(
    "Sales",
    Area::new(2, 0, 5, 3),
    vec![
        TableColumn::new("Date").format(day),
        TableColumn::new("Customer"),
        TableColumn::new("Amount").format(money),
        TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
    ],
))?;
for (i, (customer, amount)) in [("Example Traders", 200.0), ("Sample Stores", 50.0), ("Another Client", 75.0)].iter().enumerate() {
    let r = 3 + i as u32;
    s.write(r, 0, CellValue::Date(excel::date::serial(2026, 11, 1 + i as u32)), Some(day))?;
    s.write(r, 1, *customer, None)?.write(r, 2, *amount, Some(money))?;
}
s.formula(7, 2, "=SUM(Sales[Amount])", Some(money), 325.0)?;
s.conditional_format(&[Area::new(3, 2, 5, 2)], Rule::CellIs("greaterThan", "100".into(), None), Format::new().bold());
s.data_validation(DataValidation::decimal(Area::new(3, 2, 5, 2), "greaterThan", 0.0));
s.hyperlink(9, 0, Hyperlink::url("https://example.com").text("Source data"), None)?;
s.set_column_width(0, 3, 16.0).freeze_panes(3, 0);
s.insert_chart(1, 5, Chart::new(ChartKind::Column).title("Amount").series(Series::new("C4:C6").categories("B4:B6")).legend(excel::write::Legend::None))?;

book.set_active(sales);
let bytes = book.to_bytes()?;
assert!(excel::Workbook::from_bytes(bytes)?.table("Sales").is_ok());
# Ok::<(), excel::Error>(())
```

## Other formats

The same workbook can be written as an OpenDocument spreadsheet:

```rust
use excel::FileFormat;
use excel::write::Workbook;

let mut book = Workbook::new();
let id = book.add_sheet("Data")?;
book.sheet(id).write(0, 0, "Item", None)?;
let bytes = book.to_bytes_as(FileFormat::Ods)?; // or book.save_as("data.ods", FileFormat::Ods)?
assert_eq!(excel::Workbook::from_bytes(bytes)?.format(), FileFormat::Ods);
# Ok::<(), excel::Error>(())
```

`FileFormat::Xlsx` is the same as `to_bytes`. An `.ods` holds less than an `.xlsx`: when the workbook
uses something it can't hold yet (tables, charts, validation and so on), you get an
[`Error::Unsupported`](crate::Error::Unsupported) naming it, and nothing is written. The list is in
[Old and odd files](crate::guide::old_and_odd_files). A workbook is written once, whichever format.
