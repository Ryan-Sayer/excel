# Errors

Everything that can fail returns [`excel::Result<T>`](crate::Result), which is
`std::result::Result<T, excel::Error>`. [`Error`](crate::Error) implements `std::error::Error`, so it
works with `?`, `Box<dyn Error>`, `anyhow` and `thiserror`. Its `Display` text is written to be shown to
a person. It is `#[non_exhaustive]`: always keep a `_` arm when you `match` on it, because new kinds
may be added.

An error in a *cell* (`#N/A`, `#DIV/0!`) is not a Rust error. It is a
[`Value::Error`](crate::Value::Error); see [Reading](crate::guide::reading#error-values).

```rust
use excel::{Error, Workbook};

fn friendly(bytes: Vec<u8>, sheet: &str) -> String {
    match Workbook::from_bytes(bytes).and_then(|book| book.range(sheet).map(|r| r.height())) {
        Ok(rows) => format!("{rows} rows"),
        Err(Error::Encrypted) => "This workbook needs a password.".into(),
        Err(Error::NoSuchSheet(name)) => format!("There is no sheet called {name:?}."),
        Err(Error::Zip(_) | Error::MissingPart(_) | Error::Xml { .. }) => "That does not look like a workbook.".into(),
        Err(Error::Unsupported(why)) => format!("Cannot read that: {why}"),
        Err(other) => format!("Something went wrong: {other}"),
    }
}

assert!(friendly(b"hello".to_vec(), "Data").contains("Cannot read that"));
```

## Every error

| Variant | When it happens | What to do |
| --- | --- | --- |
| [`Io`](crate::Error::Io)`(std::io::Error)` | A file could not be read or written: it is missing, locked, or the disk is full. Also a failing reader passed to `from_reader`. | Look at `error.kind()` (`NotFound`, `PermissionDenied`...). A file open in Excel is often the cause when saving. See [`is_open_in_excel`](crate::is_open_in_excel). |
| [`Zip`](crate::Error::Zip)`(String)` | The bytes are not a zip package, or the package is damaged: no end of central directory, cut short, a bad local header, or a compression method other than "stored" or "deflate". Text starts `not a readable .xlsx package:`. | The file is probably not an `.xlsx`, or was cut off in a download or an email. Try opening it in Excel. See [Old and odd files](crate::guide::old_and_odd_files). |
| [`MissingPart`](crate::Error::MissingPart)`(String)` | A part the workbook needs is missing from the package. `the workbook has no xl/workbook.xml` is what an `.ods` file gives. | The zip is not an Excel workbook, or is badly damaged. |
| [`Xml { part, message }`](crate::Error::Xml) | A part's XML could not be understood: a sheet that points at no part, a row that could not be read. `part` names it (`xl/workbook.xml`). | The file is damaged or written by a program that breaks the format. Report it with the file if you can. |
| [`NoSuchSheet`](crate::Error::NoSuchSheet)`(String)` | No sheet has that name. Reading matches ignoring case; `Editor::set_cell` needs an exact match. | List the names with [`sheet_names`](crate::Workbook::sheet_names). |
| [`NoSuchTable`](crate::Error::NoSuchTable)`(String)` | No table has that name (ignoring case). | List them with [`tables`](crate::Workbook::tables). |
| [`NoSuchColumn { table, column }`](crate::Error::NoSuchColumn) | An append named a column the table does not have. | Check the table's [`columns`](crate::Table::columns). Headings match ignoring case. |
| [`Unsupported`](crate::Error::Unsupported)`(String)` | The request cannot be done safely or is not supported. See the list below. The text says why. | Depends on the text; usually change the request or save the file as `.xlsx`. |
| [`Invalid`](crate::Error::Invalid)`(String)` | A value breaks one of Excel's rules. See [Limits](crate::guide::limits). The text names the rule. | Fix the value: shorten the text, rename the sheet, give a finite number. |
| [`Encrypted`](crate::Error::Encrypted) | The workbook is password protected and no password was given. | Open it with `open_with_password`; see [Password-protected workbooks](crate::guide::passwords). |
| [`WrongPassword`](crate::Error::WrongPassword) | The password given doesn't open the workbook. | Check the password (it's case sensitive). |
| [`Deserialize { row, message }`](crate::Error::Deserialize) | A row could not be turned into your type (the `serde` feature). `row` is the row number as Excel shows it; the message names the column. | See [serde chapter](crate::guide::serde#error-messages). |

### What `Unsupported` covers

- Reading rows or a range from a **sheet that is not a worksheet** (chart, dialog, macro, module).
- A sheet whose area is **too sparse to hold as a grid**: use `rows` or `range_in`.
- **Plain text** that is not clearly CSV (HTML, prose, one column) saved with an Excel name; **Excel 5.0/95** files; an `.xls` or
  XML Spreadsheet 2003 file that cannot be read, such as one that is not UTF-8.
- **Editing** an `.xls` or `.xlsb`; appending to a table with a **totals row**; appending where **cells already
  are**; changing the **master of a shared formula**; adding a **dynamic-array** formula to a workbook
  that has no dynamic-array metadata; a table range written in a way the crate does not recognise.
- Writing a workbook **twice** with the same `write::Workbook`.
- Packages over **4 GB** or with over **65,535 parts**.

### What `Invalid` covers

Sheet names, table names and headings, text, formula and link lengths, numbers that are not finite,
cells past Excel's last, bad ranges, overlapping merges, tables or filters, pictures that are not
PNG, JPEG or GIF, and the other rules listed in [Limits and Excel's rules](crate::guide::limits). Also
`cell::parse_cell` and `Area::parse` for text that is not a cell address.

## Examples

```rust
use excel::write::Workbook as Writer;
use excel::{Editor, Error, Workbook};

let mut w = Writer::new();
let id = w.add_sheet("Data")?;
w.sheet(id).write(0, 0, 1.0, None)?;

// Invalid: a name Excel would not accept.
assert!(matches!(w.add_sheet("a/b"), Err(Error::Invalid(_))));
// Invalid: a number that cannot be stored.
assert!(matches!(w.sheet(id).write(1, 0, f64::NAN, None), Err(Error::Invalid(_))));

let bytes = w.to_bytes()?;
// Unsupported: a workbook can be written once.
assert!(matches!(w.to_bytes(), Err(Error::Unsupported(_))));

let book = Workbook::from_bytes(bytes.clone())?;
assert!(matches!(book.range("Nope"), Err(Error::NoSuchSheet(_))));
assert!(matches!(book.table("Nope"), Err(Error::NoSuchTable(_))));

let mut editor = Editor::from_bytes(bytes)?;
assert!(matches!(editor.append("Nope", Default::default()), Err(Error::NoSuchTable(_))));
println!("{}", book.range("Nope").err().unwrap()); // no sheet is called "Nope"
# Ok::<(), Error>(())
```

## Panics

The crate is built not to panic on any input. Reading, editing and formula translation are fuzzed
with mutated and truncated files (see [Testing and robustness](crate::guide::testing)), and anything that
turns up becomes a regression test. A panic from a file is a bug: please report it. Passing an
[`Area`](crate::Area) whose last row or column comes before its first is a mistake in your own
arguments, and is documented as one on [`Workbook::range_in`](crate::Workbook::range_in).
