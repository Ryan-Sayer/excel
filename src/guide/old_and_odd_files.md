# Old and odd files

Most workbooks are `.xlsx` or `.xlsm`. This chapter covers the others: old `.xls` files, the plain-XML
files banks and accountants still call `.xls`, text that is pretending to be a workbook, and the
formats the crate does not read.

[`Workbook::open`](crate::Workbook::open), [`from_bytes`](crate::Workbook::from_bytes) and
[`from_reader`](crate::Workbook::from_reader) look at the **contents** of a file, never its name, and
pick the reader to match:

| The file starts with | It is | Result |
| --- | --- | --- |
| `PK` (a zip file) | `.xlsx` or `.xlsm` | Read as a package. |
| An OLE compound file header | `.xls` (Excel 5.0 to 2003), or a password-protected `.xlsx` | Read as `.xls`; a password-protected one needs its password (see [Password-protected workbooks](crate::guide::passwords)). |
| `<?xml` or `<Workbook` with Excel's spreadsheet namespace | XML Spreadsheet 2003 | Read. |
| Readable text and nothing else | CSV, tab-separated, HTML... | [`Error::Unsupported`](crate::Error::Unsupported), saying so. |
| Anything else | Not a workbook | [`Error::Zip`](crate::Error::Zip). |

## Excel `.xls` (BIFF5 and BIFF8)

An `.xls` file opens through the same [`Workbook`](crate::Workbook), and you read it with the same
[`rows`](crate::Workbook::rows), [`range`](crate::Workbook::range) and
[`range_in`](crate::Workbook::range_in). Check which you have with
[`Workbook::is_xls`](crate::Workbook::is_xls).

```rust,no_run
use excel::Workbook;

let book = Workbook::open("old-report.xls")?;
assert!(book.is_xls());
for name in book.sheet_names() {
    let range = book.range(name)?;
    println!("{name}: {} rows", range.height());
}
# Ok::<(), excel::Error>(())
```

What you get from an `.xls`:

- **Values**: numbers, text, booleans and error values. A formula cell gives its last calculated
  result.
- **Dates**: a number whose cell format is a date format is a `Value::Date`, and
  [`is_1904`](crate::Workbook::is_1904) reports the file's date system.
- **Number formats and styles**: [`Workbook::number_format`](crate::Workbook::number_format) works.
- **Merged cells**: [`merged_cells`](crate::Workbook::merged_cells).
- **Sheet names, visibility and kind**: worksheets, chart sheets, Excel 4 macro sheets and VBA
  modules are listed; only worksheets have cells.

- **Formula text**: [`range_with_formulas`](crate::Workbook::range_with_formulas) and
  [`Rows::with_formulas`](crate::Rows::with_formulas) give each formula as an `.xlsx` would store it
  (`SUM(Data!A1:B2)`, no `=`, functions newer than Excel 2007 as `_xlfn.XLOOKUP`). Shared formulas are
  spelled out for each cell, an array formula is given on its first cell, and a reference to another
  workbook is `[1]Sheet1!A1`. The text is worked out only when you ask for formulas, so reading values
  costs nothing extra. A formula that cannot be turned into text with certainty gives `None`, never a
  guess: data tables, a formula split across CONTINUE records, and tokens or functions this reader does
  not know. Spaces typed between tokens are not kept (an `.xlsx` keeps them).
- **Defined names**: [`defined_names`](crate::Workbook::defined_names) lists global and sheet-local names,
  with Excel's own as `_xlnm.Print_Area` and so on. The hidden `_xlfn.` names Excel adds to record which
  newer functions a file calls are left out.
- **Excel 5.0 and 95 files** (BIFF5, in a stream called `Book`): values, dates, text, merged cells, sheet
  names and defined names. Text is decoded with the file's code page: Windows-1252, 1250 and 1251 are
  exact, and any other is read as 1252 (plain ASCII is always right). Formula text works for the same
  references and functions, but not for references to other workbooks or to a name that is local to
  another sheet (those give `None`).

What you do not get:

- **Tables.** [`tables`](crate::Workbook::tables) is empty.
- **Editing.** [`Editor`](crate::Editor) refuses an `.xls` with `Error::Unsupported`. Save it as `.xlsx` in
  Excel first.
- **Anything older than Excel 5.0** (BIFF2 to BIFF4): `Error::Unsupported`, saying so.
- **Password-protected `.xls` files** open with their password (RC4 and RC4 CryptoAPI); see
  [Password-protected workbooks](crate::guide::passwords).

An `.xls` is read **whole when it is opened** (the format is a single stream of records and rarely
more than a few megabytes), so `rows` over an `.xls` does not stream, and `range` reads on one core.
The values are the same either way.

## XML Spreadsheet 2003

Excel 2002 and 2003 could save "XML Spreadsheet 2003", a plain-XML format. Many bank, payroll and
accounting exports still write it, usually with an `.xls` name, and Excel opens it without complaint.
It is not a BIFF `.xls` file and not a zip file, so many readers fail on it. This crate reads it
through the same `open`, `rows` and `range`.

```rust
use excel::{Value, Workbook};

let xml = r#"<?xml version="1.0"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
          xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Worksheet ss:Name="Export">
    <Table>
      <Row><Cell><Data ss:Type="String">Item</Data></Cell><Cell><Data ss:Type="String">Amount</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Pen</Data></Cell><Cell><Data ss:Type="Number">12.5</Data></Cell></Row>
    </Table>
  </Worksheet>
</Workbook>"#;

let book = Workbook::from_bytes(xml.as_bytes().to_vec())?;
assert_eq!(book.sheet_names(), ["Export"]);
assert_eq!(book.range("Export")?.get(1, 1), Value::Number(12.5));
# Ok::<(), excel::Error>(())
```

You get values, dates, number formats, merged cells and hidden sheets. You do **not** get formulas
(they are stored in R1C1 form), defined names or tables. [`Workbook::is_xls`](crate::Workbook::is_xls)
is also true for these files, because they are read the same way: it means "read whole, no formulas,
no editing".

The file is recognised by its start: an XML declaration or a `Workbook` element, and Excel's spreadsheet
namespace within the first 8 KiB. It must be UTF-8 (with or without a byte order mark); other encodings
give `Error::Unsupported`.

## Text files with an Excel name

A surprising number of "Excel exports" are CSV, tab-separated text or HTML tables saved with an `.xls` or
`.xlsx` name, because Excel opens them anyway. They are not workbooks. Rather than report a
confusing zip error, the crate recognises text (valid UTF-8 with no control characters other than tabs
and line breaks) and says so:

```rust
use excel::{Error, Workbook};

let err = Workbook::from_bytes(b"Name,Amount\nPen,12.5\n".to_vec()).err().unwrap();
assert!(matches!(err, Error::Unsupported(_)));
assert!(err.to_string().contains("plain text"));
```

The same message is given for an HTML table (it is text too). Read CSV and similar with a CSV reader.
A text file in a legacy encoding, or one with odd control characters, is not recognised as text and
gives an [`Error::Zip`](crate::Error::Zip) instead.

## What is not supported

| Format | What happens |
| --- | --- |
| `.xlsb` (Excel binary workbook) | Not read. The file is a zip package, so it opens, but its sheets are binary and are not understood: **you get a workbook with no sheets**, not an error. Check `sheet_names()` is not empty, or save the file as `.xlsx`. |
| Excel 2.x to 4.0 `.xls` (BIFF2 to BIFF4) | [`Error::Unsupported`](crate::Error::Unsupported): save it as `.xlsx`. |
| `.ods` (OpenDocument) | [`Error::MissingPart`](crate::Error::MissingPart) for `xl/workbook.xml`: it is a zip package, but not an Office Open XML one. |
| `.csv`, `.tsv`, `.html` | [`Error::Unsupported`](crate::Error::Unsupported), as above. |
| Writing password-protected workbooks, XOR-obfuscated `.xls` | Not supported; see [Password-protected workbooks](crate::guide::passwords). |
| Editing anything but `.xlsx` and `.xlsm` | [`Error::Unsupported`](crate::Error::Unsupported). |

Within an `.xlsx`, the reader handles both the "transitional" and "strict" Office Open XML
namespaces, ZIP64 packages, part names with odd case or slashes, and the many small variations other
programs write. Sheets that are not worksheets (chart sheets, dialog sheets, macro sheets) are listed
by [`sheets`](crate::Workbook::sheets) but have no cells to read.
