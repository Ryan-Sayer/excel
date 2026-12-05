# CSV and TSV

CSV is the file everyone can open and nobody agrees on: separators, quotes, encodings and types all
vary. This chapter says exactly what the crate does with them, reading and writing.

A CSV file has one sheet, no formats and no types. Reading builds a one-sheet
[`Workbook`](crate::Workbook) you read with the usual [`rows`](crate::Workbook::rows),
[`range`](crate::Workbook::range) and [`range_in`](crate::Workbook::range_in), and (with the `serde`
feature) [`Range::deserialize`](crate::Range). Writing turns any [`Range`](crate::Range), read from
any kind of file, into CSV.

## Reading

```rust
use excel::{CsvOptions, Value, Workbook};

let text = "Item;Price;Due\nPen;12,50;2026-11-01\n";
let book = Workbook::from_csv(text, &CsvOptions::new().decimal_comma(true))?;
let range = book.range("Sheet1")?;

assert_eq!(range.get(1, 0), Value::Text("Pen"));
assert_eq!(range.get(1, 1), Value::Number(12.5));
assert_eq!(range.get(1, 2), Value::Date(46327.0));
# Ok::<(), excel::Error>(())
```

- [`Workbook::from_csv`](crate::Workbook::from_csv) takes bytes (or a `&str`) and
  [`Workbook::open_csv`](crate::Workbook::open_csv) a path. The sheet is called `Sheet1`, or for
  `open_csv` the file's name without its extension (cut to fit Excel's rules for sheet names).
- Nothing is taken to be a heading: the first line is row 1. A range read from a CSV starts at
  `A1`, and for serde it is the heading row, as usual.
- Empty fields are empty cells, and so are fields that are only `""`. Rows may have different
  numbers of fields; the range is as wide as the widest. A blank line is an empty row, and keeps its
  row number.
- [`Workbook::format`](crate::Workbook::format) says [`FileFormat::Csv`](crate::FileFormat::Csv).
  The workbook is read whole when it is opened, so, as with `.xls`, `is_xls` is true, there are no
  formulas, tables or names, and it cannot be edited.

### Plain `open` reads clear CSV by itself

[`Workbook::open`](crate::Workbook::open) and [`from_bytes`](crate::Workbook::from_bytes) read text
as CSV when it plainly is:

- it is valid UTF-8 text (a UTF-8 byte order mark is fine), or UTF-16 that starts with a byte order
  mark (what Excel's "Unicode Text" saves);
- it does not start with `<` (HTML and XML are never taken for CSV);
- counting fields as the reader does (quotes respected), two or more of its first lines have the
  **same number of fields, two or more**, split by a comma, semicolon, tab or `|`.

Anything else is still [`Error::Unsupported`](crate::Error::Unsupported) saying it is plain text:
HTML, prose, a single column, ragged lines, one line only. Use `from_csv` for those; it never
refuses text. Text in Windows-1252 is not valid UTF-8, so plain `open` does not take it either: use
`from_csv`.

### Options

[`CsvOptions`](crate::CsvOptions) has five settings.

| Setting | Default | What it does |
| --- | --- | --- |
| `delimiter(b';')` / `auto_delimiter()` | auto | Fix the separator, or work it out. |
| `quote(b'"')` | `"` | The quote character. |
| `infer_types(bool)` | on | Turn text into numbers, booleans and dates. |
| `decimal_comma(bool)` | off | Read `12,50` as 12.5. |
| `encoding(CsvEncoding)` | auto | How bytes become text. |

**The delimiter** is worked out from the first 64 KiB, at most 40 lines. For each of `,` `;` tab and
`|` it splits those lines (a separator inside quotes does not count) and counts fields. The winner is
the one that gives the same count on the most lines; on a tie, the one with more fields; on a tie
again, the first of `,` `;` tab `|`. If none gives two fields on a line, it is a comma. If your
file is unusual (every line of a `;` file has a comma in it as well, say), set the delimiter yourself.

**Quoting** follows RFC 4180: a field that starts with the quote character runs to the closing quote,
and inside it the delimiter and line breaks are text, and two quotes make one. Lines end with CRLF,
LF or a lone CR. Sloppy files are read, not refused: a quote in the middle of an unquoted field is just
a character, text after a closing quote is kept, and a quote that is never closed runs to the end of
the file.

**Encoding** with [`CsvEncoding::Auto`](crate::CsvEncoding::Auto): a UTF-8, UTF-16 LE or UTF-16 BE
byte order mark says which (and is not part of the text); with no mark, valid UTF-8 is UTF-8, and
anything else is read as **Windows-1252**, the code page older Windows programs use, so `é` saved as
one byte comes out right. Choose an encoding yourself with `CsvEncoding::Utf8` (strict: invalid bytes
are an [`Error::Invalid`](crate::Error::Invalid)), `Utf16Le`, `Utf16Be` or `Windows1252`. UTF-32 and
other code pages are not supported.

### What is recognised as a number, boolean or date

With `infer_types` on, a field that was **not quoted** is looked at (ignoring spaces around it); the
text of anything else is kept exactly. A **quoted** field is always text: that is how a CSV says
"this really is text", and it is what the writer relies on.

| Becomes | When | Examples |
| --- | --- | --- |
| Number | An optional `-`, digits with an optional `.`, an optional exponent. | `12`, `-3.5`, `.25`, `1.5e3`, `1E-4` |
| Boolean | `TRUE` or `FALSE`, in any case. | `TRUE`, `false` |
| Date | `yyyy-mm-dd`, optionally followed by a space or `T` and `hh:mm`, `hh:mm:ss` or `hh:mm:ss.fff`. The date must exist, in the years 1900 to 9999. | `2026-11-01`, `2026-11-01 08:30`, `2026-11-01T08:30:15` |
| Text | Everything else. | |

Kept as text, on purpose, because they are identifiers and not quantities:

- numbers with a **leading zero**: `007`, `-007`, `0821234567` (but `0`, `0.5` stay numbers);
- a whole number of **more than 15 digits**, which a double cannot hold exactly (card numbers, long IDs);
- a leading plus (`+27821234567`), thousands separators (`1,234`), `NaN`, `inf`, hexadecimal;
- dates that do not exist (`2026-02-30`), with a time zone (`2026-11-01Z`, `…+02:00`), or in another
  layout (`01/11/2026`). Slash dates are ambiguous between countries; read them as text and convert.

A date is a [`Value::Date`](crate::Value::Date) holding the serial number, in the 1900 system. A time
without a seconds part is fine; a time on its own (`08:30`) is text.

With `decimal_comma(true)`, the comma is the decimal separator and the point is not: `12,50` is 12.5
and `12.5` is text. The delimiter then must not be a comma. This is what South African and European
Excel writes (with `;` between fields).

With `infer_types(false)`, every non-empty field is text.

### Limits

Excel's grid is 1,048,576 rows by 16,384 columns. A CSV with more is an
[`Error::Invalid`](crate::Error::Invalid) saying so: it is **never cut short**, because silently losing
rows is worse than an error. Trailing empty fields and trailing blank lines do not count. Memory is
about 40 bytes for each non-empty cell, plus the text, on top of the file itself; empty fields cost
nothing. For a CSV too big for that, a streaming CSV reader suits better than a workbook.

## Writing

```rust
use excel::{CsvWriteOptions, Workbook};

# let mut w = excel::write::Workbook::new();
# let id = w.add_sheet("Sales")?;
# w.sheet(id).write(0, 0, "Item", None)?.write(0, 1, "Price", None)?;
# w.sheet(id).write(1, 0, "Pen, blue", None)?.write(1, 1, 12.5, None)?;
# let bytes = w.to_bytes()?;
let book = Workbook::from_bytes(bytes)?; // an .xlsx, .xls, XML 2003 or CSV file
let range = book.range("Sales")?;

let csv: String = range.to_csv(&CsvWriteOptions::new());
assert_eq!(csv, "Item,Price\r\n\"Pen, blue\",12.5\r\n");

// Or straight to a file (wrap it in a BufWriter), for Excel:
// range.write_csv(std::io::BufWriter::new(std::fs::File::create("out.csv")?), &CsvWriteOptions::for_excel())?;
# Ok::<(), excel::Error>(())
```

[`Range::to_csv`](crate::Range::to_csv) and [`Range::write_csv`](crate::Range::write_csv) write a
range read from **any** input. Each row is as wide as the range, so every line has the same number of
fields, and the first line is the range's first row (use `range_in` to write part of a sheet).

| Value | Written as |
| --- | --- |
| Number | The shortest text that reads back as the same number, never with an exponent for ordinary sizes: `710.49`, `1000000`, `0.1`. Only a number of 1e21 or more, or under 1e-9, is written with an exponent (`1e21`). `-0` is `0`. |
| Date | `2026-11-01`, or `2026-11-01 08:30:00` with a time of day. A time alone is `08:30:00`. Change it with `date_format`. |
| Boolean | `TRUE` or `FALSE`. |
| Error | `#N/A` and the others. |
| Formula | Its last calculated value; the crate does not write formulas into CSV. |
| Empty | Nothing between the delimiters. |
| Text | As it is, quoted when it must be. |

[`CsvWriteOptions`](crate::CsvWriteOptions) controls the rest.

| Setting | Default | What it does |
| --- | --- | --- |
| `delimiter(b';')` | `,` | The separator: `;`, `b'\t'` for TSV, `\|`. |
| `quote(b'"')` | `"` | The quote character. |
| `quoting(CsvQuoting)` | `Minimal` | Which fields get quotes. |
| `line_ending(LineEnding)` | `CrLf` | CRLF as RFC 4180 and Excel write it, or `Lf`. |
| `bom(bool)` | off | A UTF-8 byte order mark first. |
| `date_format(DateFormat)` | `Iso` | ISO, or your own `%d/%m/%Y`-style pattern. |
| `decimal_comma(bool)` | off | Numbers as `12,5`. |
| `guard_formulas(bool)` | off | CSV injection defence, below. |

**Quoting.** `Minimal` quotes a field that holds the delimiter, the quote character or a line break,
and also text that this crate would read back as a number, boolean or date (`12` is quoted; `007` is
not, since it is read as text anyway). So **text survives a round trip as text**. `Text` quotes every text value and nothing
else; `Always` quotes every field, numbers and empty ones too (and a reader that, like this one,
treats quoted fields as text then sees numbers as text).

**For Excel.** Excel reads a CSV as the computer's old Windows code page unless the file starts with a
UTF-8 byte order mark, so any `é`, `ñ`, `€` or emoji comes out as rubbish without one. Use
[`CsvWriteOptions::for_excel()`](crate::CsvWriteOptions::for_excel), which is the defaults plus the
mark. The mark is left off by default because other programs (and many parsers) show it as a stray
character at the start of the first heading. One more Excel habit: with a decimal comma, Excel
expects `;` between fields, so a South African or German user wants
`CsvWriteOptions::for_excel().delimiter(b';').decimal_comma(true)`. Excel will still turn `007` into 7
when it opens a CSV, whatever quotes it has; that is Excel, not the file.

**CSV injection.** A cell that starts with `=`, `+`, `-` or `@` (or a tab or carriage return) is run
as a formula when Excel opens the CSV, which an attacker can use to steal data or start programs if
they can put text in your data. `guard_formulas(true)` puts a `'` in front of such **text** (numbers,
even negative ones, are left alone), so it shows as text. It is off by default because it changes
your data (the `'` is in the file, and comes back when you read it), but switch it on when the text came
from users and the file is for someone else to open.

```rust
use excel::{CsvWriteOptions, Workbook};

let book = Workbook::from_csv("name\n=HYPERLINK(\"http://example.com\")\n", &Default::default())?;
let csv = book.range("Sheet1")?.to_csv(&CsvWriteOptions::new().guard_formulas(true));
assert_eq!(csv, "name\r\n\"'=HYPERLINK(\"\"http://example.com\"\")\"\r\n");
# Ok::<(), excel::Error>(())
```

### Writing a new workbook as CSV

[`write::Workbook::to_bytes_as(FileFormat::Csv)`](crate::write::Workbook::to_bytes_as) and `save_as`
write a workbook that has **one sheet** as CSV with the default options: the values only (a number
with a date format comes out as a date; formats, merges and notes are left out), starting at the first
used cell. A workbook with **more than one sheet** is an
[`Error::Unsupported`](crate::Error::Unsupported): a CSV file holds one sheet, and guessing which would
lose data. Pick the sheet, and the options, with
[`sheet_to_csv_bytes`](crate::write::Workbook::sheet_to_csv_bytes) or
[`save_sheet_csv`](crate::write::Workbook::save_sheet_csv). Unlike `to_bytes`, these do not use the
workbook up.

```rust
use excel::{CsvWriteOptions, write::Workbook};

let mut book = Workbook::new();
let sales = book.add_sheet("Sales")?;
let notes = book.add_sheet("Notes")?;
book.sheet(sales).write(0, 0, "Total", None)?.write(0, 1, 710.49, None)?;
book.sheet(notes).write(0, 0, "Café", None)?;

let csv = book.sheet_to_csv_bytes(notes, &CsvWriteOptions::for_excel())?;
assert_eq!(csv, "\u{FEFF}Café\r\n".as_bytes());
# Ok::<(), excel::Error>(())
```

## Checking against Excel

The crate's tests check that the output reads back here. To check that **Excel** reads it (the byte
order mark, the quotes, an embedded line break), set `EXCEL_CSV_CHECK` to a folder and run
`cargo test --test csv writes_files_for_the_excel_check`: it writes `with_bom.csv` and `no_bom.csv`
there. Open them in Excel, or from PowerShell with Excel's COM object (note the process you start and
close only that one, so a workbook you have open is never touched).
