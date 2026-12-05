# Old and odd files

Most workbooks are `.xlsx` or `.xlsm`. This chapter covers the others: old `.xls` files, the plain-XML
files banks and accountants still call `.xls`, text that is pretending to be a workbook, and the
formats the crate does not read.

[`Workbook::open`](crate::Workbook::open), [`from_bytes`](crate::Workbook::from_bytes) and
[`from_reader`](crate::Workbook::from_reader) look at the **contents** of a file, never its name, and
pick the reader to match:

| The file starts with | It is | Result |
| --- | --- | --- |
| `PK` (a zip file) | `.xlsx` or `.xlsm`, or an `.ods` (its first entry is `mimetype`) | Read as a package, or as OpenDocument. |
| An OLE compound file header | `.xls` (BIFF8), or a password-protected `.xlsx` | Read as `.xls`; a password-protected one needs its password (see [Password-protected workbooks](crate::guide::passwords)). |
| `<?xml` or `<Workbook` with Excel's spreadsheet namespace | XML Spreadsheet 2003 | Read. |
| `<?xml` or `<office:document` naming the spreadsheet type | flat OpenDocument (`.fods`) | Read. |
| Readable text and nothing else | CSV, tab-separated, HTML... | [`Error::Unsupported`](crate::Error::Unsupported), saying so. |
| Anything else | Not a workbook | [`Error::Zip`](crate::Error::Zip). |

## Excel 97–2003 `.xls` (BIFF8)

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

What you do not get:

- **Formula text.** [`range_with_formulas`](crate::Workbook::range_with_formulas) gives the values but
  `formula` is always `None`.
- **Tables and defined names.** [`tables`](crate::Workbook::tables) and
  [`defined_names`](crate::Workbook::defined_names) are empty.
- **Editing.** [`Editor`](crate::Editor) refuses an `.xls` with `Error::Unsupported`. Save it as `.xlsx` in
  Excel first.
- **Excel 5.0 and 95 files** (BIFF5): these give `Error::Unsupported` saying so. Only Excel 97–2003
  (BIFF8) is read.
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

## OpenDocument spreadsheets (`.ods`)

OpenOffice, LibreOffice and Excel save `.ods`. It opens through the same `open`, `rows` and `range`;
[`Workbook::format`](crate::Workbook::format) says `FileFormat::Ods`. Like an `.xls`, an `.ods` is read
whole when opened, and `is_xls` is true for it (it means "read whole, no editing").

```rust
use excel::{FileFormat, Value, Workbook, write};

let mut w = write::Workbook::new();
let id = w.add_sheet("Data")?;
w.sheet(id).write(0, 0, "Item", None)?.write(0, 1, 12.5, None)?;
w.sheet(id).formula(1, 1, "=SUM(B1:B1)", None, 12.5)?;
let bytes = w.to_bytes_as(FileFormat::Ods)?;

let book = Workbook::from_bytes(bytes)?;
assert_eq!(book.format(), FileFormat::Ods);
let range = book.range_with_formulas("Data")?;
assert_eq!(range.get(0, 1), Value::Number(12.5));
assert_eq!(range.formula(1, 1), Some("SUM(B1:B1)"));
# Ok::<(), excel::Error>(())
```

What you get when reading:

- **Values** by their type: numbers, percentages and currency as numbers; dates and times as
  `Value::Date`; booleans; text, with line breaks, tabs and runs of spaces kept; error values.
- **Formulas**, converted from OpenFormula to Excel text (`of:=SUM([.A1:.B2];[Sheet2.C3])` becomes
  `SUM(A1:B2,Sheet2!C3)`). The common forms are converted; a formula in another dialect, or one this
  doesn't understand, is given as written minus its prefix. Read them with `range_with_formulas`.
- **Number formats**, rebuilt as Excel codes from the file's number styles, so
  [`number_format`](crate::Workbook::number_format) says `0.0%`, `dd/mm/yyyy` and the like. Colours and
  conditions in a format are not kept.
- **Merged cells**, **hidden sheets** and **named ranges** ([`defined_names`](crate::Workbook::defined_names)).
- The 1904 date system, if the file asks for it.

Empty cells are not cells: the million empty rows and thousand empty columns a file lists after its
data cost nothing, and cells with only a format are skipped. A cell or row repeated many times is
spelled out, up to a limit (a few million cells in all); a crafted file that asks for more is an
`Error::Unsupported`. Text over 1 MB in one cell is refused too. Styles, tables, charts and pictures
are not read. Only `.ods` and `.fods` are read: other OpenDocument files (text, slides) say what they
are in an `Error::Unsupported`.

### Writing an `.ods`

[`write::Workbook::to_bytes_as`](crate::write::Workbook::to_bytes_as) and
[`save_as`](crate::write::Workbook::save_as) with `FileFormat::Ods` write sheets, numbers, text,
booleans, dates (by their format), errors, formulas (Excel text to OpenFormula, with the stored result),
number formats, fonts, bold, italic, underline, strikeout, colours, fills, borders, alignment, wrapping,
merged cells, column widths, row heights, hidden rows, columns and sheets, and workbook-wide defined
names. Freeze panes, zoom, hidden gridlines and tab colours are written too, but Excel ignores them
when it opens an `.ods`; LibreOffice uses them.

What it will not write is an `Error::Unsupported` that names it, and the workbook is not used up:
tables, conditional formatting, data validation, hyperlinks, notes, pictures and charts, autofilters,
rich text, dynamic array formulas, sheet-level defined names, the fill and centre-across alignments,
number formats with a condition, a zero section, or a fraction, formulas that use table references,
and text with control characters. Values typed into the covered cells of a merged area are dropped,
as Excel drops them.

Files written this way were opened in Excel to check values, formats, merges, sizes and hidden rows.
Excel computes a formula cell with no stored result, but give one anyway for other readers.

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
| Excel 5.0 and 95 `.xls` (BIFF5) | [`Error::Unsupported`](crate::Error::Unsupported): save it as `.xlsx`. |
| `.csv`, `.tsv`, `.html` | [`Error::Unsupported`](crate::Error::Unsupported), as above. |
| Writing password-protected workbooks, XOR-obfuscated `.xls` | Not supported; see [Password-protected workbooks](crate::guide::passwords). |
| Editing anything but `.xlsx` and `.xlsm` | [`Error::Unsupported`](crate::Error::Unsupported). |

Within an `.xlsx`, the reader handles both the "transitional" and "strict" Office Open XML
namespaces, ZIP64 packages, part names with odd case or slashes, and the many small variations other
programs write. Sheets that are not worksheets (chart sheets, dialog sheets, macro sheets) are listed
by [`sheets`](crate::Workbook::sheets) but have no cells to read.
