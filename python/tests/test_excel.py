import datetime as dt
import io

import pytest

import excel_rs


def sample() -> excel_rs.Writer:
    w = excel_rs.Writer()
    s = w.add_sheet("Sales")
    s.write_row(0, 0, ["Item", "Qty", "Price", "Sold on", "OK"])
    s.write_rows(
        1,
        0,
        [
            ["Pen", 3, 12.5, dt.date(2026, 11, 2), True],
            ["Ink", 1, 80.0, dt.datetime(2026, 11, 3, 14, 30, 15), False],
        ],
    )
    s.write(3, 0, excel_rs.CellError("#N/A"))
    s.write(3, 1, None)
    s.write(3, 3, dt.time(8, 15))
    w.add_sheet("Empty")
    return w


def test_round_trip_xlsx(tmp_path):
    path = tmp_path / "s.xlsx"
    sample().save(path)
    book = excel_rs.open(path)
    assert book.sheet_names == ["Sales", "Empty"]
    assert book.format == "xlsx"
    rows = book.read("Sales")
    assert rows[0] == ["Item", "Qty", "Price", "Sold on", "OK"]
    assert rows[1] == ["Pen", 3.0, 12.5, dt.date(2026, 11, 2), True]
    assert rows[2] == ["Ink", 1.0, 80.0, dt.datetime(2026, 11, 3, 14, 30, 15), False]
    assert rows[3][0] == excel_rs.CellError("#N/A")
    assert str(rows[3][0]) == "#N/A"
    assert rows[3][3] == dt.time(8, 15)
    assert book.read("Empty") == []
    assert book.read(0) == rows and book.read(-2) == rows and book.read() == rows


@pytest.mark.parametrize("fmt", ["xls", "ods", "xlsx"])
def test_round_trip_other_formats(fmt):
    data = sample().to_bytes(fmt)
    book = excel_rs.open(data)
    assert book.format == fmt
    rows = book.read("Sales")
    assert rows[1][:3] == ["Pen", 3.0, 12.5]
    assert rows[1][3] == dt.date(2026, 11, 2)


def test_csv():
    w = excel_rs.Writer()
    w.add_sheet("Only").write_rows(0, 0, [["a", "b"], [1, 2.5]])
    book = excel_rs.open(w.to_bytes("csv"))
    assert book.format == "csv"
    assert book.read() == [["a", "b"], [1.0, 2.5]]


def test_password():
    data = sample().to_bytes(password="hunter2")
    with pytest.raises(excel_rs.PasswordRequiredError):
        excel_rs.open(data)
    with pytest.raises(excel_rs.WrongPasswordError):
        excel_rs.open(data, password="nope")
    assert excel_rs.open(data, password="hunter2").read()[1][0] == "Pen"
    assert issubclass(excel_rs.WrongPasswordError, excel_rs.ExcelError)


def test_sources(tmp_path):
    data = sample().to_bytes()
    assert excel_rs.open(io.BytesIO(data)).sheet_names == ["Sales", "Empty"]
    assert excel_rs.open(bytearray(data)).sheet_names == ["Sales", "Empty"]
    path = tmp_path / "s.xlsx"
    path.write_bytes(data)
    assert excel_rs.open(str(path)).sheet_names == ["Sales", "Empty"]
    with path.open("rb") as f:
        assert excel_rs.open(f).sheet_names == ["Sales", "Empty"]
    with pytest.raises(FileNotFoundError):
        excel_rs.open(tmp_path / "missing.xlsx")
    with pytest.raises(TypeError):
        excel_rs.open(12)


def test_missing_sheet():
    book = excel_rs.open(sample().to_bytes())
    with pytest.raises(excel_rs.SheetNotFoundError):
        book.read("Nope")
    with pytest.raises(excel_rs.SheetNotFoundError):
        book.read(5)


def test_positions_match_the_sheet():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    s.write_at("C3", "x")
    s.write_at("D4", 1)
    book = excel_rs.open(w.to_bytes())
    rows = book.read()
    assert len(rows) == 4 and len(rows[0]) == 4
    assert rows[2][2] == "x" and rows[3][3] == 1.0
    assert rows[0] == [None] * 4
    assert book.read(area="C3:D4") == [["x", None], [None, 1.0]]
    assert book.read(area="C3:F9") == [["x", None], [None, 1.0]]


def test_iter_rows_keeps_row_numbers():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    s.write(0, 0, "top")
    s.write(3, 2, "later")
    rows = list(excel_rs.open(w.to_bytes()).iter_rows())
    assert rows == [["top"], [], [], [None, None, "later"]]


def test_formulas():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    s.write_column(0, 0, [1, 2, 3])
    s.formula(3, 0, "=SUM(A1:A3)", result=6)
    book = excel_rs.open(w.to_bytes())
    assert book.read()[3] == [6.0]
    assert book.read(formulas=True)[3] == ["=SUM(A1:A3)"]
    assert book.read(formulas=True)[0] == [1.0]


def test_tables_and_merges():
    w = excel_rs.Writer()
    s = w.add_sheet("Data")
    money = w.add_format(num_format="#,##0.00")
    s.write_rows(1, 0, [[2, 3.0], [4, 1.5]])
    s.add_table(
        "A1:C3",
        name="Ledger",
        columns=["Qty", "Price", {"name": "Total", "formula": "=[@Qty]*[@Price]", "format": money}],
    )
    s.merge("E1:F1")
    book = excel_rs.open(w.to_bytes())
    (t,) = book.tables()
    assert t["name"] == "Ledger" and t["area"] == "A1:C3" and t["columns"] == ["Qty", "Price", "Total"]
    assert book.read_table("Ledger")[0] == ["Qty", "Price", "Total"]
    assert book.read_table("Ledger")[1][:2] == [2.0, 3.0]
    assert book.merged_cells("Data") == ["E1:F1"]
    with pytest.raises(excel_rs.SheetNotFoundError):
        book.read_table("Nope")


def test_writer_rules():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    with pytest.raises(TypeError):
        s.write(0, 0, object())
    with pytest.raises(ValueError):
        s.write(0, 0, float("inf"))
    s.write(0, 0, float("nan"))  # missing value: a blank cell
    other = excel_rs.Writer().add_format(bold=True)
    with pytest.raises(ValueError):
        s.write(0, 1, "x", format=other)
    with pytest.raises(ValueError):
        w.add_format(fill="red")
    with pytest.raises(excel_rs.ExcelError):
        w.add_sheet("S")
    assert w.sheet("s").name == "S"
    w.to_bytes()
    with pytest.raises(excel_rs.ExcelError):
        w.to_bytes()
    with pytest.raises(excel_rs.ExcelError):
        s.write(0, 0, 1)


def test_cell_names():
    assert excel_rs.column_name(27) == "AB"
    assert excel_rs.cell_name(0, 1) == "B1"
    assert excel_rs.parse_cell("AB10") == (9, 27)
    with pytest.raises(ValueError):
        excel_rs.CellError("#NOPE")


def test_openpyxl_agrees(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    path = tmp_path / "ours.xlsx"
    sample().save(path)
    theirs = openpyxl.load_workbook(path).active
    assert theirs["A2"].value == "Pen" and theirs["B2"].value == 3
    assert theirs["D2"].value == dt.datetime(2026, 11, 2)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "From openpyxl"
    ws.append(["name", "when", "n"])
    ws.append(["a", dt.datetime(2026, 1, 5, 9, 0), 1.5])
    path2 = tmp_path / "theirs.xlsx"
    wb.save(path2)
    assert excel_rs.open(path2).read() == [["name", "when", "n"], ["a", dt.datetime(2026, 1, 5, 9, 0), 1.5]]


def test_pandas(tmp_path):
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame({"item": ["Pen", "Ink", None], "qty": [3, 1, float("nan")], "when": pd.to_datetime(["2026-11-02", None, "2026-11-04"])})
    path = tmp_path / "df.xlsx"
    excel_rs.write_frame(df, path, "Data", password="pw")
    back = excel_rs.read_pandas(path, "Data", password="pw")
    assert list(back.columns) == ["item", "qty", "when"]
    assert back["item"].tolist()[:2] == ["Pen", "Ink"] and pd.isna(back["item"].tolist()[2])
    assert back["qty"].tolist()[:2] == [3.0, 1.0]
    assert back["when"].tolist()[0] == dt.datetime(2026, 11, 2)


def test_pandas_trims_and_names_headers():
    pd = pytest.importorskip("pandas")
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    s.write_rows(2, 1, [["a", None, "a"], [1, 2, 3]])
    df = excel_rs.read_pandas(w.to_bytes())
    assert list(df.columns) == ["a", "Unnamed: 1", "a.1"]
    assert df.iloc[0].tolist() == [1.0, 2.0, 3.0]


def test_polars():
    pl = pytest.importorskip("polars")
    df = pl.DataFrame({"item": ["Pen", "Ink"], "qty": [3, 1]})
    w = excel_rs.Writer()
    excel_rs.write_frame(df, w, "One")
    excel_rs.write_frame(df, w, "Two")
    data = w.to_bytes()
    back = excel_rs.read_polars(data, "Two")
    assert back.columns == ["item", "qty"]
    assert back["item"].to_list() == ["Pen", "Ink"]
    assert back["qty"].to_list() == [3.0, 1.0]


def test_date_kind_follows_the_cell_format():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    s.write(0, 0, dt.datetime(2026, 11, 2))  # midnight, but a date-and-time value
    s.write(1, 0, dt.date(2026, 11, 2), format=w.add_format(num_format='dd mmm yyyy "(due)"'))
    s.write(2, 0, dt.time(30 % 24, 5), format=w.add_format(num_format="[h]:mm"))
    s.write(3, 0, dt.datetime(2026, 11, 2, 9, 30), format=w.add_format(num_format="yyyy-mm-dd"))
    col = [r[0] for r in excel_rs.open(w.to_bytes()).read()]
    assert col[0] == dt.datetime(2026, 11, 2)
    assert col[1] == dt.date(2026, 11, 2)
    assert col[2] == dt.time(6, 5)
    assert col[3] == dt.datetime(2026, 11, 2, 9, 30)  # the time is kept even though the format hides it
