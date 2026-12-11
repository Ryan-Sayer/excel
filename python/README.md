# excel-rs

Read, write and password-protect Excel workbooks from Python. One package covers `.xlsx`, `.xlsm`,
`.xlsb`, `.xls` (Excel 5.0 to 2003), `.ods` and CSV, plus encrypted workbooks, with no separate
decryption step. It's built on [`excel`](https://crates.io/crates/excel), a pure-Rust crate, and
needs nothing else installed: no Excel, no Java, no C libraries.

```
pip install excel-rs
```

Wheels work on CPython 3.10 and later on Windows, macOS and Linux.

## Reading

```python
import excel_rs

book = excel_rs.open("report.xlsx")            # or .xlsb, .xls, .ods, .csv: told apart by contents
book.sheet_names                               # ['Sales', 'Notes']

rows = book.read("Sales")                      # list of rows; rows[0][0] is cell A1
part = book.read("Sales", area="B2:D20")       # just a rectangle
first = book.read()                            # the first sheet; book.read(1) is the second

for row in book.iter_rows("Sales"):            # one row at a time, for big sheets
    print(row)
```

`open()` takes a path, `bytes`, or a file opened in binary mode (`io.BytesIO`, an upload, an
S3 body).

Cell values come back as plain Python:

| In the cell | You get |
| --- | --- |
| empty | `None` |
| number | `float` |
| text | `str` |
| TRUE / FALSE | `bool` |
| date, date and time, time | `datetime.date`, `datetime.datetime`, `datetime.time` |
| `#N/A`, `#DIV/0!` … | `excel_rs.CellError` (`str()` gives `"#N/A"`) |

A formula cell gives its last calculated value. `read(sheet, formulas=True)` gives the formula text
(`"=SUM(B2:B9)"`) for those cells instead. Workbooks on the 1904 date system are converted for you.

### Encrypted workbooks

```python
book = excel_rs.open("payroll.xlsx", password="secret")
```

An encrypted file opened without a password raises `excel_rs.PasswordRequiredError`, and a wrong
password raises `excel_rs.WrongPasswordError`. Both are `excel_rs.ExcelError`.

### Tables, names, merged cells

```python
book.tables()             # [{'name': 'Ledger', 'sheet': 'Data', 'area': 'A1:D40', 'columns': [...], ...}]
book.read_table("Ledger") # header row first
book.defined_names        # [{'name': 'Rates', 'refers_to': 'Data!$B$2:$B$9', 'sheet': None, 'hidden': False}]
book.merged_cells("Data") # ['A1:D1']
book.data_validations("Data")  # [{'type': 'list', 'sqref': 'C2:C500', 'formula1': 'InsurerList', 'error_style': 'stop', ...}]
book.format               # 'xlsx', 'xlsb', 'xls', 'ods' or 'csv'
```

## Writing

```python
import datetime as dt
import excel_rs

w = excel_rs.Writer()
sheet = w.add_sheet("Sales")

bold = w.add_format(bold=True, fill="#DDEBF7", border_bottom="thin")
money = w.add_format(num_format="#,##0.00")

sheet.write_row(0, 0, ["Item", "Qty", "Price", "Sold on"], format=bold)
sheet.write_rows(1, 0, [
    ["Pen", 3, 12.5, dt.date(2026, 11, 2)],
    ["Ink", 1, 80.0, dt.date(2026, 11, 3)],
])
sheet.formula(3, 2, "=SUM(C2:C3)", format=money)
sheet.set_column_width(0, 14)
sheet.freeze_panes(1, 0)

w.save("sales.xlsx")                       # the extension picks the format: .xlsx .xls .ods .csv
w.save("sales.xlsx", password="secret")    # or encrypted; Excel asks for the password
data = w.to_bytes()                        # or bytes, for a web response
```

Rows and columns count from 0, so `(0, 0)` is A1. `write_at("B2", value)` takes a cell name.
Dates written without a format get a date format so they show as dates. Text starting with `=`
is written as text; use `formula()` for formulas.

`add_format()` takes `bold`, `italic`, `underline`, `strikeout`, `font`, `font_size`,
`font_color`, `fill`, `num_format`, `align`, `valign`, `wrap`, `indent`, `border`, `border_bottom`
and `border_color`. Colours are `"#RRGGBB"`.

Sheets also have `add_table()` (an Excel table, with calculated columns), `merge()`,
`dynamic_formula()`, `write_rich()` (several styles in one cell), `autofilter()`,
`set_row_height()`, `set_column_format()`, `hide_row()`, `hide_columns()`, `set_zoom()`,
`set_tab_color()`, `hide()` and `hide_gridlines()`.

### Conditional formats and data validation

```python
red = w.add_format(fill="#FFC7CE", font_color="#9C0006")
sheet.conditional_format("C2:C50", red, operator="<", value=0)          # > < >= <= == != between not_between
sheet.conditional_format("A2:D50", red, formula='=$E2="Overdue"')       # written for the top-left cell

sheet.data_validation("E2:E50", list=["Open", "Closed", "Overdue"])     # a dropdown
sheet.data_validation("F2:F50", list="=Lists!$A$2:$A$9")                # choices from a range
sheet.data_validation("B2:B50", whole=(">=", 1), error=("Quantity", "Use a whole number, 1 or more"))
sheet.data_validation("D2:D50", date=("between", dt.date(2026, 1, 1), dt.date(2026, 12, 31)))
sheet.data_validation("A2:A50", max_length=40, style="warning")
```

### Links, notes, pictures and charts

```python
sheet.hyperlink(0, 5, "https://example.com", text="Our site", tip="Opens the browser")
sheet.hyperlink(1, 5, location="Rates!A1", text="See rates")
sheet.note(1, 0, "Checked against the bank statement", author="Alex")
sheet.insert_image(0, 7, "logo.png", scale=(0.5, 0.5))   # PNG, JPEG or GIF; a path or bytes

sheet.insert_chart(5, 7, "column", [
    {"values": "C2:C13", "categories": "A2:A13", "name": "Sales", "color": "#1F4E79"},
    {"values": "D2:D13", "name": "Target"},
], title="Sales by month", legend="bottom")
```

Chart kinds are `column`, `bar`, `line`, `pie`, `doughnut`, `scatter` and `area`, with
`grouping="stacked"` or `"percent_stacked"` for the first, second, third and last.

## Editing a workbook in place

`edit()` opens an `.xlsx` or `.xlsm` file to change, keeping everything you don't touch exactly as
it was: formats, charts, pivot tables, macros, other sheets. Add rows to the bottom of a table,
set single cells, or add tables, defined names and dropdowns:

```python
book = excel_rs.edit("ledger.xlsx")                      # password= for an encrypted one
book.append("Ledger", {"Date": dt.date(2026, 12, 1), "Client": "Example Traders", "Amount": 120.0})
book.append_rows("Ledger", more_rows)                    # a list of dicts
book.set_cell("Summary", 0, 1, "Checked")
book.set_at("Summary", "B2", excel_rs.Formula("=SUM(Ledger[Amount])"))
book.save("ledger.xlsx")                                 # safe to save over the original
```

Column headings match ignoring case. A column you leave out gets the table's calculated formula
for that column, or stays empty, and new cells take the style of the row above. The table, and the
conditional formats and validations that covered it, grow to take the new rows in. A plain `str`
is always text; wrap formulas in `excel_rs.Formula`.

### Tables, names and dropdowns

A typical lookup: a list on one sheet made into a table, a name for its column, and a dropdown on
another sheet's column that takes its choices from the name.

```python
book = excel_rs.edit("ledger.xlsx")
book.add_table("Lists", "Insurers", "A1:A40")            # header row first; names from its cells
book.define_name("InsurerList", "=Insurers[Insurer]")    # or "=Lists!$A$2:$A$40"; sheet= for a local name
book.add_data_validation("Ledger", "D2:D5000", list_from="=InsurerList",
                         error_style="warning",          # or "stop" (the default) or "information"
                         error_title="Unknown insurer", error="Pick an insurer from the list")
book.add_data_validation("Ledger", "E2:E5000", list_of=["Open", "Closed"], allow_blank=False)
book.remove_name("OldList")
book.save("ledger.xlsx")
```

`add_table()` takes its column names from the header row's cells, as Excel does (an empty heading
becomes `Column1`, `Column2`…, a repeated one gets a number), or from `columns=[...]`; either way
they are written into the header cells. It also takes `style=` (such as `"TableStyleLight9"`) and
`filter=False`. It refuses a name a table or defined name already has, and an area that overlaps
another table, merged cells or the sheet's filter. A new table can be appended to like any other.
`define_name()` replaces a name that already exists, and names are kept in Excel's order.
`book.defined_names` lists the names as the file had them. `set_cell()` works anywhere on the sheet,
past the last used row or column and beside a table.

To check a workbook's dropdowns, read them back with `excel_rs.open(path).data_validations(sheet)`.

A workbook opened with a password is locked with the same password when saved;
`book.remove_password()` saves it unlocked and `save(path, password="new")` sets a new one.

## pandas and polars

```python
df = excel_rs.read_pandas("report.xlsx", "Sales")        # pip install excel-rs[pandas]
df = excel_rs.read_polars("report.xlsb", "Sales")        # pip install excel-rs[polars]
df = excel_rs.read_pandas("payroll.xlsx", password="secret")

excel_rs.write_frame(df, "out.xlsx", "Sales")            # bold header row, frozen in place
```

Empty rows and columns around the data are dropped before the header row is read. To write
several frames to one file, pass a `Writer`:

```python
w = excel_rs.Writer()
excel_rs.write_frame(sales, w, "Sales")
excel_rs.write_frame(stock, w, "Stock")
w.save("report.xlsx", password="secret")
```

## Licence

MIT or Apache-2.0, at your choice.
