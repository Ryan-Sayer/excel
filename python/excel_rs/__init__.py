"""Read, write and password-protect Excel workbooks, built on the pure-Rust ``excel`` crate.

Reading::

    import excel_rs

    book = excel_rs.open("report.xlsx")          # .xlsx .xlsm .xlsb .xls .ods .csv
    rows = book.read("Sales")                    # list of rows; rows[0][0] is A1
    for row in book.iter_rows("Sales"):          # one row at a time
        ...

Writing::

    w = excel_rs.Writer()
    sheet = w.add_sheet("Sales")
    bold = w.add_format(bold=True)
    sheet.write_row(0, 0, ["Item", "Qty"], format=bold)
    sheet.write_rows(1, 0, [["Pen", 3], ["Ink", 1]])
    w.save("sales.xlsx", password="optional")

Editing in place (everything else in the file is kept as it was)::

    ed = excel_rs.edit("ledger.xlsx")
    ed.append("Ledger", {"Client": "Example Traders", "Amount": 120.0})
    ed.set_at("Summary", "B2", excel_rs.Formula("=SUM(Ledger[Amount])"))
    ed.save("ledger.xlsx")

pandas and polars: :func:`read_pandas`, :func:`read_polars` and :func:`write_frame`.
"""

from __future__ import annotations

from importlib.metadata import PackageNotFoundError, version as _version
from os import PathLike
from typing import IO, Any, List, Optional, Sequence, Union

from ._native import (
    ArrowTable,
    CellError,
    Editor,
    ExcelError,
    Format,
    Formula,
    PasswordRequiredError,
    RowIter,
    SheetNotFoundError,
    Workbook,
    Worksheet,
    WrongPasswordError,
    Writer,
    cell_name,
    column_name,
    edit,
    open,
    parse_cell,
)

try:
    __version__ = _version("excel-rs")
except PackageNotFoundError:  # running from a source tree
    __version__ = "0.0.0"

__all__ = [
    "ArrowTable",
    "CellError",
    "Editor",
    "ExcelError",
    "Format",
    "Formula",
    "PasswordRequiredError",
    "RowIter",
    "SheetNotFoundError",
    "Workbook",
    "Worksheet",
    "WrongPasswordError",
    "Writer",
    "cell_name",
    "column_name",
    "edit",
    "open",
    "parse_cell",
    "read_pandas",
    "read_polars",
    "write_frame",
]

Source = Union[str, "PathLike[str]", bytes, bytearray, memoryview, IO[bytes], Workbook]


def _book(source: Source, password: Optional[str]) -> Workbook:
    if isinstance(source, Workbook):
        return source
    return open(source, password=password)


def _trim(rows: List[List[Any]]) -> List[List[Any]]:
    """Drops empty rows and columns around the data, so a sheet starting at C3 starts at its data."""

    def empty(v: Any) -> bool:
        return v is None or v == ""

    rows = list(rows)
    while rows and all(empty(v) for v in rows[-1]):
        rows.pop()
    first = 0
    while first < len(rows) and all(empty(v) for v in rows[first]):
        first += 1
    rows = rows[first:]
    if not rows:
        return []
    width = max(len(r) for r in rows)
    used = [c for c in range(width) if any(c < len(r) and not empty(r[c]) for r in rows)]
    if not used:
        return []
    left, right = used[0], used[-1] + 1
    return [r[left:right] + [None] * max(0, right - len(r)) for r in rows]


def _headings(row: Sequence[Any]) -> List[str]:
    """Column names from a header row, the way pandas makes them: blanks become ``Unnamed: n`` and
    repeats get ``.1``, ``.2``."""
    seen: dict = {}
    out = []
    for i, v in enumerate(row):
        name = f"Unnamed: {i}" if v is None or v == "" else str(v)
        if name in seen:
            seen[name] += 1
            name = f"{name}.{seen[name]}"
        else:
            seen[name] = 0
        out.append(name)
    return out


def _grid(source: Source, sheet: Union[str, int, None], area: Optional[str], password: Optional[str]) -> List[List[Any]]:
    rows = _book(source, password).read(sheet, area=area)
    return rows if area else _trim(rows)


def read_pandas(
    source: Source,
    sheet: Union[str, int, None] = None,
    *,
    header: Optional[int] = 0,
    area: Optional[str] = None,
    password: Optional[str] = None,
):
    """A sheet as a pandas DataFrame.

    Empty rows and columns around the data are dropped (unless you give ``area``). ``header`` is the
    row, counted from the first row of data, that holds the column names; ``None`` for none.

    With pyarrow installed (``pip install excel-rs[pandas]``) the columns are built in Rust and
    typed as :meth:`Workbook.to_arrow` describes: dates become ``datetime64``, a column mixing kinds
    becomes text and error cells give their text. Without it, cells come through as Python values
    (error cells as :class:`CellError`).
    """
    import pandas as pd

    try:
        import pyarrow as pa
    except ImportError:  # no pyarrow: build the frame from Python values
        pa = None
    if pa is not None:
        table = pa.table(_book(source, password).to_arrow(sheet, area=area, header=header))
        df = table.to_pandas(date_as_object=False)
        if header is None:
            df.columns = range(len(df.columns))
        return df
    rows = _grid(source, sheet, area, password)
    if header is None:
        return pd.DataFrame(rows)
    if header >= len(rows):
        return pd.DataFrame()
    return pd.DataFrame(rows[header + 1 :], columns=_headings(rows[header]))


def read_polars(
    source: Source,
    sheet: Union[str, int, None] = None,
    *,
    header: bool = True,
    area: Optional[str] = None,
    password: Optional[str] = None,
):
    """A sheet as a polars DataFrame, built in Rust and handed over as Arrow. Empty rows and columns
    around the data are dropped (unless you give ``area``). The first row of data holds the column
    names unless ``header=False``. Column types are as :meth:`Workbook.to_arrow` describes; a column
    mixing kinds of value (numbers and text, say) becomes text."""
    import polars as pl

    return pl.DataFrame(_book(source, password).to_arrow(sheet, area=area, header=0 if header else None))


def _frame_rows(df: Any, index: bool):
    """The column names and rows of a pandas or polars DataFrame, with missing values as None."""
    module = type(df).__module__
    if module.startswith("polars"):
        return [str(c) for c in df.columns], df.rows()
    if module.startswith("pandas"):
        import pandas as pd

        frame = df.reset_index() if index else df
        names = [str(c) for c in frame.columns]
        clean = frame.astype(object).where(pd.notna(frame), None)
        return names, clean.itertuples(index=False, name=None)
    raise TypeError(f"write_frame takes a pandas or polars DataFrame, not {type(df).__name__}")


def write_frame(
    df: Any,
    target: Union[str, "PathLike[str]", Writer],
    sheet: str = "Sheet1",
    *,
    index: bool = False,
    header: bool = True,
    password: Optional[str] = None,
    format: Optional[str] = None,
) -> Optional[Worksheet]:
    """Writes a pandas or polars DataFrame to a sheet.

    ``target`` is a path (the file is written straight away; the extension picks the format, as in
    :meth:`Writer.save`) or a :class:`Writer` you go on adding to, in which case the new sheet is
    returned. The header row is bold and stays in view when scrolling.
    """
    writer = target if isinstance(target, Writer) else Writer()
    names, rows = _frame_rows(df, index)
    ws = writer.add_sheet(sheet)
    first = 0
    if header:
        ws.write_row(0, 0, names, format=writer.add_format(bold=True))
        ws.freeze_panes(1, 0)
        first = 1
    ws.write_rows(first, 0, rows)
    if isinstance(target, Writer):
        return ws
    writer.save(target, format=format, password=password)
    return None
