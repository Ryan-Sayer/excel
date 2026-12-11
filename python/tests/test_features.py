"""The writer's extras (conditional formats, validation, links, notes, rich text, images, charts) and the
editor. openpyxl, where installed, checks that another program reads what was written."""

import base64
import datetime as dt
import io
import zipfile

import pytest

import excel_rs

# A 1x1 PNG, made up for the test.
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


def parts(data: bytes) -> list:
    return zipfile.ZipFile(io.BytesIO(data)).namelist()


def extras_book() -> bytes:
    w = excel_rs.Writer()
    s = w.add_sheet("Scores")
    s.write_row(0, 0, ["Name", "Score", "Status", "Due"])
    s.write_rows(1, 0, [["Ann", 40, "Open", dt.date(2026, 12, 1)], ["Ben", 95, "Closed", dt.date(2026, 12, 2)]])
    red = w.add_format(fill="#FFC7CE", font_color="#9C0006")
    green = w.add_format(fill="#C6EFCE")
    s.conditional_format("B2:B3", red, operator="<", value=50)
    s.conditional_format(["B2:B3"], green, operator="between", value=90, value2=100)
    s.conditional_format("A2:D3", green, formula="=$C2=\"Closed\"")
    s.data_validation("C2:C20", list=["Open", "Closed"], input=("Status", "Pick one"))
    s.data_validation("B2:B20", whole=(">=", 0), error=("No", "A whole number, 0 or more"), style="warning")
    s.data_validation("D2:D20", date=("between", dt.date(2026, 1, 1), dt.date(2026, 12, 31)))
    s.data_validation("A2:A20", max_length=20)
    s.hyperlink(5, 0, "https://example.com", text="Example", tip="A site")
    s.hyperlink(6, 0, location="Scores!A1", text="Top")
    s.note(1, 0, "Checked", author="Alex", width=200, height=60)
    bold = w.add_format(bold=True)
    s.write_rich(7, 0, [("Total: ", bold), "R 1,200"])
    s.autofilter("A1:D3")
    s.hide_row(10)
    s.hide_columns(6, 7)
    s.set_column_format(8, bold)
    s.insert_image(0, 6, PNG, scale=(2, 2), alt_text="dot")
    s.insert_chart(
        10,
        0,
        "column",
        [{"values": "B2:B3", "categories": "A2:A3", "name": "Score", "color": "#1F4E79"}],
        title="Scores",
        legend="bottom",
        grouping="stacked",
    )
    s.insert_chart(10, 8, "pie", "B2:B3")
    return w.to_bytes()


def test_extras_are_in_the_file():
    names = parts(extras_book())
    assert any(n.startswith("xl/charts/chart") for n in names)
    assert any(n.startswith("xl/media/") for n in names)
    assert any(n.startswith("xl/comments") for n in names)
    # and our own reader still reads the cells
    book = excel_rs.open(extras_book())
    rows = book.read("Scores")
    assert rows[1][:2] == ["Ann", 40.0]
    assert rows[5][0] == "Example"
    assert rows[7][0] == "Total: R 1,200"


def test_openpyxl_reads_the_extras():
    openpyxl = pytest.importorskip("openpyxl")
    ws = openpyxl.load_workbook(io.BytesIO(extras_book()))["Scores"]
    rules = [r for cf in ws.conditional_formatting for r in cf.rules]
    assert {r.type for r in rules} == {"cellIs", "expression"}
    assert {r.operator for r in rules if r.type == "cellIs"} == {"lessThan", "between"}
    kinds = {dv.type for dv in ws.data_validations.dataValidation}
    assert kinds == {"list", "whole", "date", "textLength"}
    status = next(dv for dv in ws.data_validations.dataValidation if dv.type == "list")
    assert status.formula1 == '"Open,Closed"'
    assert ws["A6"].hyperlink.target == "https://example.com"
    assert ws["A7"].hyperlink.location == "Scores!A1"
    assert ws["A2"].comment.text.strip().endswith("Checked")
    assert ws.auto_filter.ref == "A1:D3"
    assert ws.row_dimensions[11].hidden
    assert ws.column_dimensions["G"].hidden


def test_bad_arguments_are_refused():
    w = excel_rs.Writer()
    s = w.add_sheet("S")
    f = w.add_format(bold=True)
    with pytest.raises(ValueError):
        s.conditional_format("A1:A9", f)  # neither formula nor operator
    with pytest.raises(ValueError):
        s.conditional_format("A1:A9", f, operator="between", value=1)  # no value2
    with pytest.raises(ValueError):
        s.conditional_format("A1:A9", f, operator="~", value=1)
    with pytest.raises(ValueError):
        s.data_validation("A1:A9")
    with pytest.raises(ValueError):
        s.data_validation("A1:A9", list=["a"], max_length=3)
    with pytest.raises(ValueError):
        s.hyperlink(0, 0)
    with pytest.raises(ValueError):
        s.insert_chart(0, 0, "radar", "A1:A3")
    with pytest.raises(excel_rs.ExcelError):
        s.insert_image(0, 0, b"not a picture")
    with pytest.raises(excel_rs.ExcelError):
        s.insert_chart(0, 0, "line", [])  # no series


def ledger() -> bytes:
    w = excel_rs.Writer()
    s = w.add_sheet("Data")
    money = w.add_format(num_format="#,##0.00")
    s.write_row(0, 0, ["Client", "Qty", "Price", "Total"])
    s.write_row(1, 0, ["Example Traders", 2, 10.0])
    s.add_table(
        "A1:D2",
        name="Ledger",
        columns=["Client", "Qty", {"name": "Price", "format": money}, {"name": "Total", "formula": "=[@Qty]*[@Price]"}],
    )
    s.write(4, 5, "keep me")
    w.add_sheet("Summary").write(0, 0, "Total")
    return w.to_bytes()


def test_editor_appends_and_sets_cells(tmp_path):
    ed = excel_rs.edit(ledger())
    assert [t["name"] for t in ed.tables()] == ["Ledger"]
    assert ed.tables()[0]["columns"] == ["Client", "Qty", "Price", "Total"]
    ed.append("ledger", {"client": "Another Client", "Qty": 3, "Price": 5.5})
    ed.append_rows("Ledger", [{"Client": "Third", "Qty": 1, "Price": 1.0}])
    ed.set_cell("Summary", 0, 1, excel_rs.Formula("=SUM(Ledger[Total])"))
    ed.set_at("Summary", "A2", dt.date(2026, 12, 10))
    ed.set_at("Summary", "A3", None)
    path = tmp_path / "ledger.xlsx"
    ed.save(path)

    book = excel_rs.open(path)
    table = book.tables()[0]
    assert table["area"] == "A1:D4"
    rows = book.read("Data")
    assert rows[2][:3] == ["Another Client", 3.0, 5.5]
    assert rows[3][0] == "Third"
    assert rows[4][5] == "keep me"
    formulas = book.read("Data", formulas=True)
    assert formulas[2][3] == "=[@Qty]*[@Price]" or "Qty" in formulas[2][3]
    summary = book.read("Summary", formulas=True)
    assert summary[0][1].replace(" ", "") == "=SUM(Ledger[Total])"


def test_editor_refuses_bad_edits():
    ed = excel_rs.edit(ledger())
    with pytest.raises(excel_rs.SheetNotFoundError):
        ed.append("Nope", {"Client": "x"})
    with pytest.raises(excel_rs.ExcelError):
        ed.append("Ledger", {"Colour": "red"})
    with pytest.raises(excel_rs.SheetNotFoundError):
        ed.set_cell("Nope", 0, 0, 1)
    with pytest.raises(TypeError):
        ed.set_cell("Data", 0, 0, excel_rs.CellError("#N/A"))


def lookup_book() -> bytes:
    w = excel_rs.Writer()
    led = w.add_sheet("Ledger")
    led.write_row(0, 0, ["Client", "Insurer"])
    led.write_row(1, 0, ["Client One", "Example Mutual"])
    led.add_table("A1:B2", name="Ledger", columns=["Client", "Insurer"])
    led.data_validation("D2:D9", whole=(">", 0))
    lists = w.add_sheet("Lists")
    lists.write_column(0, 0, ["Insurer", "Example Mutual", "Sample Assurance"])
    lists.write_row(0, 2, ["Agency", None, "agency"])
    w.define_name("Zone", "=Lists!$C$2:$C$9")
    return w.to_bytes()


def test_editor_adds_tables_names_and_dropdowns(tmp_path):
    ed = excel_rs.edit(lookup_book())
    assert [n["name"] for n in ed.defined_names] == ["Zone"]
    ed.add_table("Lists", "Insurers", "A1:A3")
    ed.add_table("Lists", "Agencies", "C1:E2", style="TableStyleLight9", filter=False)
    ed.define_name("InsurerList", "=Insurers[Insurer]")
    ed.define_name("Local", "=Lists!$A$1", sheet="Lists")
    ed.remove_name("Zone")
    ed.add_data_validation(
        "Ledger", "B2:B2", list_from="=InsurerList", error_style="warning", error_title="Unknown insurer", error="Pick one"
    )
    ed.add_data_validation("Ledger", "C2:C9", list_of=["Open", "Closed"], allow_blank=False, prompt="Status")
    ed.append("Ledger", {"Client": "Client Two", "Insurer": "Sample Assurance"})
    ed.set_at("Ledger", "H20", "far away")
    path = tmp_path / "lookup.xlsx"
    ed.save(path)

    book = excel_rs.open(path)
    tables = {t["name"]: t for t in book.tables()}
    assert tables["Insurers"]["area"] == "A1:A3" and tables["Insurers"]["columns"] == ["Insurer"]
    assert tables["Agencies"]["columns"] == ["Agency", "Column2", "agency2"]
    assert tables["Ledger"]["area"] == "A1:B3"
    assert [(n["name"], n["refers_to"], n["sheet"]) for n in book.defined_names] == [
        ("InsurerList", "Insurers[Insurer]", None),
        ("Local", "Lists!$A$1", 1),
    ]
    rules = book.data_validations("Ledger")
    assert [(r["type"], r["sqref"]) for r in rules] == [("whole", "D2:D9"), ("list", "B2:B3"), ("list", "C2:C9")]
    assert rules[0]["operator"] == "greaterThan"
    assert (rules[1]["formula1"], rules[1]["error_style"], rules[1]["error_title"], rules[1]["error"]) == (
        "InsurerList", "warning", "Unknown insurer", "Pick one",
    )
    assert rules[2]["formula1"] == '"Open,Closed"' and rules[2]["allow_blank"] is False and rules[2]["prompt"] == "Status"
    assert book.read("Ledger")[19][7] == "far away"
    assert book.read("Lists")[0][3] == "Column2"

    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.load_workbook(path)
    assert set(wb["Lists"].tables) == {"Insurers", "Agencies"}
    assert "InsurerList" in wb.defined_names
    assert len(wb["Ledger"].data_validations.dataValidation) == 3


def test_editor_refuses_clashing_tables_and_names():
    ed = excel_rs.edit(lookup_book())
    with pytest.raises(excel_rs.ExcelError):
        ed.add_table("Lists", "ledger", "A1:A3")  # a table has that name
    with pytest.raises(excel_rs.ExcelError):
        ed.add_table("Lists", "zone", "A1:A3")  # a defined name has that name
    with pytest.raises(excel_rs.ExcelError):
        ed.add_table("Ledger", "Other", "B2:C4")  # overlaps the ledger
    with pytest.raises(excel_rs.ExcelError):
        ed.add_table("Lists", "Other", "A1:B3", columns=["One"])
    with pytest.raises(excel_rs.ExcelError):
        ed.define_name("Bad Name", "=A1")
    with pytest.raises(excel_rs.ExcelError):
        ed.remove_name("Missing")
    with pytest.raises(ValueError):
        ed.add_data_validation("Ledger", "B2:B9")
    with pytest.raises(ValueError):
        ed.add_data_validation("Ledger", "B2:B9", list_of=["a"], error_style="loud")
    assert excel_rs.open(lookup_book()).data_validations(0)[0]["type"] == "whole"


def test_editor_with_password(tmp_path):
    w = excel_rs.Writer()
    w.add_sheet("S").write(0, 0, "secret")
    locked = w.to_bytes(password="pw")
    with pytest.raises(excel_rs.PasswordRequiredError):
        excel_rs.edit(locked)
    ed = excel_rs.edit(io.BytesIO(locked), password="pw")
    assert ed.has_password
    ed.set_cell("S", 0, 1, "more")
    again = ed.to_bytes()
    assert excel_rs.open(again, password="pw").read("S") == [["secret", "more"]]
    ed.remove_password()
    assert excel_rs.open(ed.to_bytes()).read("S") == [["secret", "more"]]
    ed.save(tmp_path / "x.xlsx", password="new")
    assert excel_rs.open(tmp_path / "x.xlsx", password="new").read("S")[0][0] == "secret"


def typed_book() -> bytes:
    w = excel_rs.Writer()
    s = w.add_sheet("T")
    s.write_row(2, 1, ["num", "flag", "day", "stamp", "clock", "mixed", "err", "", "num"])
    s.write_row(3, 1, [1.5, True, dt.date(2026, 1, 2), dt.datetime(2026, 1, 2, 3, 4, 5), dt.time(6, 7, 8), 1, excel_rs.CellError("#N/A"), None, 2])
    s.write_row(4, 1, [None, False, None, dt.date(2026, 1, 3), dt.time(23, 0), "x", "fine", None, 3])
    s.write_row(5, 1, [3, None, dt.date(2026, 1, 4), None, None, True, None, None, 4])
    return w.to_bytes()


def test_to_arrow_with_polars():
    pl = pytest.importorskip("polars")
    df = excel_rs.read_polars(typed_book())
    assert df.columns == ["num", "flag", "day", "stamp", "clock", "mixed", "err", "Unnamed: 7", "num.1"]
    assert df.schema["num"] == pl.Float64
    assert df.schema["flag"] == pl.Boolean
    assert df.schema["day"] == pl.Date
    assert df.schema["stamp"] == pl.Datetime("us")
    assert df.schema["clock"] == pl.Time
    assert df.schema["mixed"] == pl.String
    assert df["num"].to_list() == [1.5, None, 3.0]
    assert df["day"].to_list() == [dt.date(2026, 1, 2), None, dt.date(2026, 1, 4)]
    assert df["stamp"].to_list() == [dt.datetime(2026, 1, 2, 3, 4, 5), dt.datetime(2026, 1, 3), None]
    assert df["clock"].to_list() == [dt.time(6, 7, 8), dt.time(23, 0), None]
    assert df["mixed"].to_list() == ["1.0", "x", "True"]
    assert df["err"].to_list() == ["#N/A", "fine", None]
    assert df["Unnamed: 7"].null_count() == 3


def test_to_arrow_options():
    pl = pytest.importorskip("polars")
    book = excel_rs.open(typed_book())
    table = book.to_arrow(header=None)
    assert table.num_rows == 4 and len(table) == 4
    assert table.column_names[0] == "column_0"
    assert pl.DataFrame(table)["column_0"].to_list() == ["num", "1.5", None, "3.0"]
    part = pl.DataFrame(book.to_arrow(area="B3:C6"))
    assert part.columns == ["num", "flag"] and part.height == 3
    assert pl.DataFrame(book.to_arrow(header=1)).columns[0] == "1.5"
    assert book.to_arrow(header=10).num_rows == 0
    empty = excel_rs.Writer()
    empty.add_sheet("E")
    assert excel_rs.open(empty.to_bytes()).to_arrow().num_rows == 0
    # a big sheet goes through the threaded path and must agree with the plain reader
    w = excel_rs.Writer()
    s = w.add_sheet("Big")
    s.write_row(0, 0, ["a", "b", "c"])
    s.write_rows(1, 0, [[i, f"t{i}", i % 2 == 0] for i in range(30_000)])
    df = excel_rs.read_polars(w.to_bytes())
    assert df.height == 30_000 and df["a"].sum() == sum(range(30_000)) and df["b"][29_999] == "t29999"


def test_to_arrow_with_pyarrow_and_pandas():
    pa = pytest.importorskip("pyarrow")
    pytest.importorskip("pandas")
    t = pa.table(excel_rs.open(typed_book()).to_arrow())
    assert t.schema.field("day").type == pa.date32()
    assert t.schema.field("stamp").type == pa.timestamp("us")
    df = excel_rs.read_pandas(typed_book())
    assert df["num"].tolist()[0] == 1.5
    assert str(df["day"].dtype).startswith("datetime64")
    assert list(excel_rs.read_pandas(typed_book(), header=None).columns) == list(range(9))
