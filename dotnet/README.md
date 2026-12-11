# ExcelRs

Read, write and edit Excel workbooks from .NET. One package covers `.xlsx`, `.xlsm`, `.xlsb`, `.xls`
(Excel 5.0 to 2003), `.ods` and CSV, plus password-protected workbooks, with no separate decryption
step. It's built on [`excel`](https://crates.io/crates/excel), a pure-Rust crate, and needs nothing
else installed: no Excel, no COM, no Office SDK.

```
dotnet add package ExcelRs
```

It runs on .NET 8 and later, on Windows (x64, Arm64), Linux (x64, Arm64) and macOS (Apple silicon,
Intel). The native library for each is inside the package.

## Reading

```csharp
using ExcelRs;

using var book = Workbook.Open("report.xlsx");   // or .xlsb, .xls, .ods, .csv: told apart by contents
book.SheetNames;                                 // ["Sales", "Notes"]

SheetData sales = book.ReadSheet("Sales");       // the whole sheet, in one go
sales["B2"];                                     // 1234.5 (object: double, string, bool, DateTime, CellError or null)
sales.GetDouble(1, 1);                           // the same cell by zero-based row and column
sales.GetString(0, 0);                           // "Region"
sales.GetDateTime(4, 2);                         // dates come back as DateTime
object?[,] grid = sales.ToArray();               // grid[0, 0] is A1
DataTable table = sales.ToDataTable();           // first row as column names, one type per column

var part = book.ReadSheet("Sales", area: "B2:D20");
var first = book.ReadSheet();                    // the first sheet; ReadSheet(1) is the second
```

Positions are the sheet's own and count from zero: `(0, 0)` is A1, whatever area you read. A cell
outside the data is empty. The typed getters (`GetDouble`, `GetString`, `GetBoolean`,
`GetDateTime`, `GetError`, `GetKind`) allocate nothing but the strings they return, and text that
repeats across the workbook comes back as one shared .NET string.

For a big sheet, read it row by row:

```csharp
using var rows = book.ReadRows("Sales");
while (rows.Read())
{
    int row = rows.RowIndex;                     // rows with no cells are skipped
    if (rows.GetKind(3) == CellKind.Number)
        total += rows.GetDouble(3);
    string? name = rows.GetString(0);
}

foreach (object?[] values in book.EnumerateRows("Sales")) { … }   // simpler, one array a row
```

Formulas give their last calculated value. Ask for the formulas too with
`book.ReadSheet("Sales", formulas: true)` and `GetFormula(row, col)` (`"=SUM(B2:B9)"`).

Also on `Workbook`: `Sheets` (name, visibility, kind), `DefinedNames`, `Tables()` and
`ReadTable(name)`, `MergedCells(sheet)`, `Format` and `Is1904`. Open from a path, a `byte[]` or a
`Stream`; pass `password:` for an encrypted workbook.

## Writing

```csharp
using var w = new Writer();
var money = w.AddFormat(new FormatOptions { NumberFormat = "#,##0.00", Bold = true });
var sheet = w.AddSheet("Sales");

sheet.Write(0, 0, "Region").Write(0, 1, "Amount");
sheet.Write(1, 0, "North").Write(1, 1, 1234.5, money);
sheet.Write("C2", DateTime.Today);               // dates get a date format if you give none
sheet.Formula(3, 1, "=SUM(B2:B3)");
sheet.WriteRow(5, 0, new object?[] { "a", 1, true, null });

sheet.AddTable("A1:B3", "SalesTable", "Region", "Amount");
sheet.SetColumnWidth(0, 18).FreezePanes(1, 0).AutoFilter("A1:B3").Merge("D1:F1");

w.Save("sales.xlsx");                            // .xlsx, .xls, .ods or .csv by extension
w.Save("locked.xlsx", password: "s3cret");       // Excel asks for it on opening
byte[] bytes = w.ToBytes();
```

Values are numbers (any numeric type), `string`, `bool`, `DateTime`, `DateOnly`, `TimeOnly`,
`TimeSpan`, `CellError` or `null` (blank). A string starting with `=` is written as text; use
`Formula()` for formulas, written as you would type them in Excel (newer functions such as
`XLOOKUP` need no prefix). Cells are gathered in .NET and handed over in large batches.

## Editing in place

```csharp
using var e = Editor.Open("ledger.xlsx");
e.Append("Payments", new Dictionary<string, object?> { ["Date"] = DateTime.Today, ["Amount"] = 250.0 });
e.SetCell("Summary", "B2", "Updated");
e.SetCell("Summary", "B3", new Formula("=SUM(Payments[Amount])"));
e.Save("ledger.xlsx");
```

Everything else in the file (formats, charts, macros, pivot tables) is kept exactly as it was. New
table rows take the style of the row above, and columns left out take the table's calculated
formula. Only `.xlsx` and `.xlsm` files can be edited. A workbook opened with a password is locked
with it again on saving, unless you call `RemovePassword()`.

## Errors

Failures throw `ExcelException`, or one of its kinds: `SheetNotFoundException`,
`PasswordRequiredException`, `WrongPasswordException`. A missing file throws
`FileNotFoundException`; other file trouble, `IOException`.

## Building from source

The native part is the Rust crate in [`native/`](native). From the repository root:

```
cargo build --release -p excel-dotnet
dotnet test dotnet/tests/ExcelRs.Tests
```

The test project picks up `target/release/excel_native.dll` (or `.so`, `.dylib`) by itself.
[`bench/`](bench) times ExcelRs beside other .NET Excel libraries on made-up data; see its
`run.sh`.

## Licence

MIT or Apache-2.0, as you prefer.
