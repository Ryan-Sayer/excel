# xlcraft

Fast, pure-Rust Excel workbooks: read `.xlsx`, write new ones, and edit existing ones in place without
losing anything Excel put there.

- **Read**: values, dates, formulas (shared formulas spelled out per cell), tables and defined names.
  `Workbook::rows` streams a sheet in constant memory; `Workbook::range` reads a whole sheet into a
  grid, parsing it on every core.
- **Write**: styles, tables with calculated columns, dynamic-array formulas, conditional formats,
  data validation, frozen panes, widths. Big sheets are built and compressed on every core.
- **Edit**: `Editor` appends rows to a table or sets cells, and rewrites only the rows that change.
  Every other part of the file (styles, pivot caches, macros, extensions) is copied byte for byte,
  still compressed.

Formulas go in the way Excel shows them. The file format wants `_xlfn.XLOOKUP`,
`Table[[#This Row],[Col]]`, `_xlfn.ANCHORARRAY(A6)`, `_xleta.SUM` and `_xlpm.x`; xlcraft writes those
for you, and `formula::to_display` turns them back.

```rust
use xlcraft::write::{Format, Table, TableColumn, Workbook};
use xlcraft::{Area, Editor, TableAppend};

// Write
let mut book = Workbook::new();
let money = book.add_format(Format::new().num_format("#,##0.00"));
let data = book.add_sheet("Data")?;
let sheet = book.sheet(data);
sheet.add_table(Table::new("Ledger", Area::new(0, 0, 1, 2), vec![
    TableColumn::new("Client"),
    TableColumn::new("Amount").format(money),
    TableColumn::new("VAT").formula("=[@Amount]*0.15").format(money),
]))?;
sheet.write(1, 0, "Example", None)?.write(1, 1, 710.49, Some(money))?;
sheet.formula(3, 1, "=SUM(Ledger[Amount])", Some(money), 710.49)?;
book.save("ledger.xlsx")?;

// Read
let book = xlcraft::Workbook::open("ledger.xlsx")?;
let range = book.range("Data")?;
assert_eq!(range.get(1, 1).as_f64(), Some(710.49));

// Edit: the new row takes the column formats and the VAT formula from the rows above.
let mut editor = Editor::open("ledger.xlsx")?;
editor.append("Ledger", TableAppend::new().set("Client", "Another").set("Amount", 120.0))?;
editor.save("ledger.xlsx")?; // written beside it, then swapped in
# Ok::<(), xlcraft::Error>(())
```

## Speed

On a 10 MB workbook with 1.4 million cells (one 134 MB sheet of XML), on a 20-thread laptop:

| | xlcraft | other |
| --- | --- | --- |
| Read every sheet into grids | 115 ms | calamine 0.38: 580 ms |
| Build and save the workbook from scratch | 1.4 s | Python XlsxWriter: 36 s |
| Append rows to a table and save | 0.37 s | — |

Every cell read matched calamine.

Excel 97–2003 `.xls` (BIFF8) workbooks open with the same `Workbook::open` and read through the same
`rows()` and `range()`: values, dates and sheet names (not formulas or tables; they cannot be edited).
Checked against calamine on 271 real workbooks, 937,569 cells: every value, sheet name and sheet area
identical.

## Rules it follows

- Excel refuses shared formulas that contain table references, so those are always written per cell.
- XML reads a literal CR LF as LF; only `&#13;` or `_x000D_` keeps a carriage return.
- An edit never writes over cells it was not asked to change: an append that would land on existing
  cells below a table is refused.
- Edited workbooks ask Excel to recalculate on opening (new formula cells have no cached result yet), and
  the calculation chain is dropped for Excel to rebuild.

Not yet: Excel 95 `.xls` (BIFF5) and `.xlsb`, password-protected workbooks (decrypt first), charts and images in
new workbooks, totals rows when appending.

## License

MIT OR Apache-2.0.
