# Limits and Excel's rules

Excel is strict. A file that breaks one of its rules does not just look wrong: Excel shows "We found a
problem with some content... Do you want us to try to recover as much as we can?", and then drops
what it did not like. The writer and the editor check Excel's rules **before** anything is written,
so a rule you break is an [`Error::Invalid`](crate::Error::Invalid) (or
[`Unsupported`](crate::Error::Unsupported)) you can handle, not a broken file you find later.

This chapter lists the rules the crate enforces, where, and what it does about each. "Refused" means
an error; "brought into line" means the value is clamped silently to the nearest allowed one.

## Sheet size

| Rule | Value | Enforced |
| --- | --- | --- |
| Last row | 1,048,576 (row index 1,048,575, [`cell::MAX_ROW`](crate::cell::MAX_ROW)) | Writing, editing and address parsing: refused. |
| Last column | `XFD`, 16,384 (column index 16,383, [`cell::MAX_COL`](crate::cell::MAX_COL)) | Writing, editing and address parsing: refused. Column ranges past it are ignored. |
| Rows and columns are zero-based | `(0, 0)` is `A1` | |

## Text

Excel's limits count **UTF-16 code units**: a character outside the basic plane, such as an emoji,
counts as two.

| Rule | Value | Enforced |
| --- | --- | --- |
| Text in a cell | 32,767 | Writer: refused (counted in UTF-16 code units). Editor: refused (counted in characters). |
| Rich text in a cell (all pieces together) | 32,767 | Refused. |
| Text in a note | 32,767 | Refused. |
| Formula length | 8,192 | Writer: refused. |
| Empty text in a cell | Excel never stores it | Writer: written as a blank cell. |
| Control characters in text and headings | Not allowed raw in XML | Escaped for you (`_x0007_` and so on); they read back as they were. |

## Numbers

| Rule | Enforced |
| --- | --- |
| NaN and infinity cannot be stored in a cell or as a formula's result | Refused by the writer and the editor. |
| Date serials | Any finite number is stored. [`date::from_serial`](crate::date::from_serial) clamps serials to plus or minus a billion so odd numbers cannot overflow the calendar maths. |

## Sheets and names

| Rule | Value | Enforced |
| --- | --- | --- |
| Sheet name length | 1 to 31 (UTF-16 code units) | Refused. |
| Characters not allowed in a sheet name | `[ ] : * ? / \` and control characters | Refused. |
| Sheet name may not start or end with an apostrophe | | Refused. |
| Sheet names are unique, ignoring case | | Refused. |
| At least one sheet shows | | Refused when saving. A workbook with no sheets gets `Sheet1`. |
| Table name | Starts with a letter, `_` or `\`; letters, digits, `_`, `.` and `\` only; at most 255; not a cell address (`A1`) or an R1C1 form (`R`, `C`, `R2`, `RC5`) | Refused. |
| Table names are unique in the workbook, ignoring case | | Refused when saving. |
| Number of sheets | Excel has no fixed limit. The crate enforces none. | |

## Tables

| Rule | Enforced |
| --- | --- |
| A table needs at least one row under its headings | Refused. |
| The area must be inside the sheet and not back to front | Refused. |
| The number of `TableColumn`s equals the number of columns in the area | Refused. |
| A heading is not empty and at most 255 characters | Refused. |
| Headings are unique, ignoring case | Refused. |
| Tables do not overlap each other | Refused. |
| A table does not overlap a merged area, or a plain-range autofilter | Refused when saving. |
| A table's formulas are never stored as shared formulas | Always written cell by cell: Excel refuses to open a file that shares a formula with a table reference. |

## Merges, filters and drawings

| Rule | Enforced |
| --- | --- |
| Merged areas do not overlap each other | Refused when saving. |
| A merged area is inside the sheet, and not back to front | Refused when saving. |
| A sheet has one autofilter; it may not overlap a table | A second call replaces the first; an overlap is refused when saving. |
| A chart has at least one series | Refused. |
| A chart range is a cell range such as `Sheet1!$A$2:$A$10`, `'My Data'!A2:A10` or `A2:A10` | Refused otherwise. Whole-column ranges (`A:A`) are not accepted. |
| Pictures are PNG, JPEG or GIF with at least one pixel | Refused otherwise. |

## Hyperlinks

| Rule | Value | Enforced |
| --- | --- | --- |
| Link address (web, mail, file) | 1 to 2,079 characters | Refused. |
| Link location (in this workbook) | 1 to 255 characters | Refused. |
| Links on one sheet | 65,530 | Refused. |

## Formats and appearance

| Rule | Value | Enforced |
| --- | --- | --- |
| Font name | 1 to 31 characters | Refused when saving. |
| Number format code | at most 255 characters | Refused when saving. |
| Font size | 1 to 409 points | Brought into line. NaN is ignored. |
| Column width | 0 to 255 characters | Brought into line. NaN is ignored. |
| Row height | 0 to 409.5 points | Brought into line. NaN is ignored. |
| Zoom | 10% to 400% | Brought into line. |
| Note box size | 20 to 2,000 pixels each way | Brought into line. |
| Compression level | 1 to 9 | Brought into line. |

## Data validation

| Rule | Value | Enforced |
| --- | --- | --- |
| A list, or a formula | at most 255 characters (a typed list of choices is counted without its quotes) | Refused when saving. |
| A message title | at most 32 characters | Refused when saving. |
| A message | at most 255 characters | Refused when saving. |

## Editing

| Rule | Enforced |
| --- | --- |
| The table must not have a totals row | Append refused. |
| The rows an append would take must be free of cells in the table's columns | Append refused. |
| The table must not already reach the last row | Append refused. |
| The cell must be inside the sheet | `set_cell` refused. |
| The master cell of a shared formula cannot be changed | `set_cell` refused. |
| A dynamic-array formula needs the workbook's dynamic-array metadata | Refused when saving. |

## The package

| Rule | Enforced |
| --- | --- |
| A written or edited package is under 4 GB | Refused. (Reading handles ZIP64.) |
| A written or edited package has at most 65,535 parts | Refused. |

## Reading

| Rule | Behaviour |
| --- | --- |
| A grid of over 67 million cells where fewer than one cell in 64 holds anything | `range` refuses with `Unsupported`; use `rows` or `range_in`. |
| Whole file in memory | `open`, `from_reader` and `from_bytes` hold the whole file in memory. |
| Unknown error spellings | Read as `#VALUE!`. |

## Not checked for you

The crate keeps files openable, but it does not validate everything you give it:

- **Formulas are not parsed or calculated.** A formula with a typo is written as you gave it, and Excel
  shows `#NAME?` or complains when it opens. Only its length is checked.
- **Defined names** ([`define_name`](crate::write::Workbook::define_name)) are not checked against Excel's
  naming rules.
- **Conditional-format and data-validation operators** (`"greaterThan"` and so on) are plain text and are not
  checked; a misspelt one makes a file Excel complains about.
- **Table style names** are passed through; an unknown one is ignored by Excel.
- **Number format codes** are not validated, only their length.
- **A chart's range may name a sheet that does not exist.**
- [`Area`](crate::Area) does not check its own corners: pass areas whose first row and column are not
  after the last ones.
