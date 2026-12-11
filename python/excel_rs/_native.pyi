import datetime as _dt
from os import PathLike
from typing import IO, Iterable, Iterator, List, Mapping, Optional, Sequence, Tuple, TypedDict, Union, final

Value = Union[None, float, str, bool, _dt.date, _dt.datetime, _dt.time, "CellError"]
WriteValue = Union[None, bool, int, float, str, _dt.date, _dt.datetime, _dt.time, "CellError"]
SheetRef = Union[str, int, None]

class ExcelError(Exception): ...
class SheetNotFoundError(ExcelError): ...
class PasswordRequiredError(ExcelError): ...
class WrongPasswordError(ExcelError): ...

@final
class CellError:
    """An error value in a cell, such as ``#N/A``."""

    def __init__(self, code: str) -> None: ...
    @property
    def code(self) -> str: ...
    def __eq__(self, other: object) -> bool: ...
    def __hash__(self) -> int: ...

class SheetInfo(TypedDict):
    name: str
    visible: str
    kind: str

class DefinedName(TypedDict):
    name: str
    refers_to: str
    sheet: Optional[int]
    hidden: bool

class TableInfo(TypedDict):
    name: str
    sheet: str
    area: str
    columns: List[str]
    header_rows: int
    totals_rows: int

class DataValidationInfo(TypedDict):
    type: str
    operator: Optional[str]
    sqref: str
    formula1: Optional[str]
    formula2: Optional[str]
    error_style: str
    error_title: Optional[str]
    error: Optional[str]
    prompt_title: Optional[str]
    prompt: Optional[str]
    allow_blank: bool
    show_dropdown: bool
    show_error: bool
    show_prompt: bool

@final
class Workbook:
    """A workbook opened for reading. Make one with :func:`open`."""

    @property
    def sheet_names(self) -> List[str]: ...
    @property
    def sheets(self) -> List[SheetInfo]: ...
    @property
    def format(self) -> str: ...
    @property
    def is_1904(self) -> bool: ...
    @property
    def defined_names(self) -> List[DefinedName]: ...
    def read(self, sheet: SheetRef = None, *, area: Optional[str] = None, formulas: bool = False) -> List[List[Value]]: ...
    def iter_rows(self, sheet: SheetRef = None) -> "RowIter": ...
    def tables(self) -> List[TableInfo]: ...
    def read_table(self, name: str) -> List[List[Value]]: ...
    def merged_cells(self, sheet: SheetRef = None) -> List[str]: ...
    def data_validations(self, sheet: SheetRef = None) -> List[DataValidationInfo]: ...
    def to_arrow(self, sheet: SheetRef = None, *, area: Optional[str] = None, header: Optional[int] = 0) -> "ArrowTable": ...

@final
class ArrowTable:
    """A sheet as an Arrow table: pass it to ``polars.DataFrame()``, ``pyarrow.table()`` or DuckDB."""

    def __arrow_c_stream__(self, requested_schema: object = None) -> object: ...
    @property
    def num_rows(self) -> int: ...
    @property
    def column_names(self) -> List[str]: ...
    def __len__(self) -> int: ...

@final
class RowIter(Iterator[List[Value]]):
    def __iter__(self) -> "RowIter": ...
    def __next__(self) -> List[Value]: ...

def open(
    source: Union[str, "PathLike[str]", bytes, bytearray, memoryview, IO[bytes]],
    *,
    password: Optional[str] = None,
) -> Workbook: ...

@final
class Format:
    """A cell format from :meth:`Writer.add_format`."""

class TableColumnSpec(TypedDict, total=False):
    name: str
    formula: str
    format: Format

class SeriesSpec(TypedDict, total=False):
    values: str
    name: str
    name_from: str
    categories: str
    color: str

@final
class Worksheet:
    @property
    def name(self) -> str: ...
    def write(self, row: int, col: int, value: WriteValue, format: Optional[Format] = None) -> None: ...
    def write_at(self, cell: str, value: WriteValue, format: Optional[Format] = None) -> None: ...
    def write_row(self, row: int, col: int, values: Iterable[WriteValue], format: Optional[Format] = None) -> None: ...
    def write_column(self, row: int, col: int, values: Iterable[WriteValue], format: Optional[Format] = None) -> None: ...
    def write_rows(self, row: int, col: int, rows: Iterable[Iterable[WriteValue]], format: Optional[Format] = None) -> None: ...
    def formula(
        self, row: int, col: int, formula: str, format: Optional[Format] = None, result: WriteValue = None
    ) -> None: ...
    def dynamic_formula(self, row: int, col: int, formula: str, format: Optional[Format] = None) -> None: ...
    def set_column_width(self, col: int, width: float, last: Optional[int] = None) -> None: ...
    def set_row_height(self, row: int, points: float) -> None: ...
    def freeze_panes(self, row: int, col: int) -> None: ...
    def merge(self, area: str) -> None: ...
    def add_table(
        self,
        area: str,
        *,
        name: str,
        columns: Sequence[Union[str, TableColumnSpec]],
        style: Optional[str] = None,
        filter: bool = True,
    ) -> None: ...
    def hide(self) -> None: ...
    def hide_gridlines(self) -> None: ...
    def set_zoom(self, percent: int) -> None: ...
    def set_tab_color(self, color: str) -> None: ...
    def set_column_format(self, col: int, format: Format, last: Optional[int] = None) -> None: ...
    def hide_columns(self, col: int, last: Optional[int] = None) -> None: ...
    def hide_row(self, row: int) -> None: ...
    def autofilter(self, area: str) -> None: ...
    def write_rich(
        self, row: int, col: int, runs: Iterable[Union[str, Tuple[str, Format]]], format: Optional[Format] = None
    ) -> None: ...
    def hyperlink(
        self,
        row: int,
        col: int,
        url: Optional[str] = None,
        *,
        location: Optional[str] = None,
        text: Optional[str] = None,
        tip: Optional[str] = None,
        format: Optional[Format] = None,
    ) -> None: ...
    def note(
        self,
        row: int,
        col: int,
        text: str,
        *,
        author: Optional[str] = None,
        width: Optional[int] = None,
        height: Optional[int] = None,
    ) -> None: ...
    def conditional_format(
        self,
        area: Union[str, Sequence[str]],
        format: Format,
        *,
        formula: Optional[str] = None,
        operator: Optional[str] = None,
        value: Union[None, float, str, bool, _dt.date] = None,
        value2: Union[None, float, str, bool, _dt.date] = None,
    ) -> None: ...
    def data_validation(
        self,
        area: str,
        *,
        list: Union[None, str, Sequence[str]] = None,
        whole: Optional[Tuple[str, float]] = None,
        decimal: Optional[Tuple[str, float]] = None,
        date: Union[None, Tuple[str, _dt.date], Tuple[str, _dt.date, _dt.date]] = None,
        max_length: Optional[int] = None,
        formula: Optional[str] = None,
        style: str = "stop",
        input: Optional[Tuple[str, str]] = None,
        error: Optional[Tuple[str, str]] = None,
        dropdown: bool = True,
    ) -> None: ...
    def insert_image(
        self,
        row: int,
        col: int,
        image: Union[str, "PathLike[str]", bytes],
        *,
        scale: Optional[Tuple[float, float]] = None,
        size: Optional[Tuple[int, int]] = None,
        offset: Optional[Tuple[int, int]] = None,
        alt_text: Optional[str] = None,
    ) -> None: ...
    def insert_chart(
        self,
        row: int,
        col: int,
        kind: str,
        series: Union[str, SeriesSpec, Sequence[Union[str, SeriesSpec]]],
        *,
        title: Optional[str] = None,
        x_axis_title: Optional[str] = None,
        y_axis_title: Optional[str] = None,
        legend: Optional[str] = None,
        grouping: Optional[str] = None,
        size: Optional[Tuple[int, int]] = None,
        offset: Optional[Tuple[int, int]] = None,
        alt_text: Optional[str] = None,
    ) -> None: ...

@final
class Writer:
    """A workbook being written. Add sheets, write cells, then save once."""

    def __init__(self) -> None: ...
    def add_sheet(self, name: str) -> Worksheet: ...
    def sheet(self, name: str) -> Worksheet: ...
    def add_format(
        self,
        *,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        strikeout: bool = False,
        font: Optional[str] = None,
        font_size: Optional[float] = None,
        font_color: Optional[str] = None,
        fill: Optional[str] = None,
        num_format: Optional[str] = None,
        align: Optional[str] = None,
        valign: Optional[str] = None,
        wrap: bool = False,
        indent: Optional[int] = None,
        border: Optional[str] = None,
        border_bottom: Optional[str] = None,
        border_color: Optional[str] = None,
    ) -> Format: ...
    def define_name(self, name: str, refers_to: str) -> None: ...
    def set_properties(self, *, title: Optional[str] = None, author: Optional[str] = None, company: Optional[str] = None) -> None: ...
    def save(self, path: Union[str, "PathLike[str]"], *, format: Optional[str] = None, password: Optional[str] = None) -> None: ...
    def to_bytes(self, format: str = "xlsx", *, password: Optional[str] = None) -> bytes: ...

@final
class Formula:
    """A formula for :class:`Editor`, such as ``Formula("=SUM(B2:B9)")``."""

    def __init__(self, text: str) -> None: ...
    @property
    def text(self) -> str: ...

EditValue = Union[None, bool, int, float, str, _dt.date, _dt.datetime, _dt.time, Formula]

class EditTableInfo(TypedDict):
    name: str
    sheet: str
    area: str
    columns: List[str]

@final
class Editor:
    """A workbook opened to change in place. Make one with :func:`edit`."""

    def tables(self) -> List[EditTableInfo]: ...
    @property
    def defined_names(self) -> List[DefinedName]: ...
    def add_table(
        self,
        sheet: str,
        name: str,
        area: str,
        *,
        columns: Optional[Sequence[str]] = None,
        style: Optional[str] = None,
        filter: bool = True,
    ) -> None: ...
    def define_name(self, name: str, refers_to: str, sheet: Optional[str] = None) -> None: ...
    def remove_name(self, name: str, sheet: Optional[str] = None) -> None: ...
    def add_data_validation(
        self,
        sheet: str,
        area: str,
        *,
        list_from: Optional[str] = None,
        list_of: Optional[Sequence[str]] = None,
        error_style: str = "stop",
        error_title: Optional[str] = None,
        error: Optional[str] = None,
        prompt_title: Optional[str] = None,
        prompt: Optional[str] = None,
        allow_blank: bool = True,
        dropdown: bool = True,
    ) -> None: ...
    def append(self, table: str, row: Mapping[str, EditValue]) -> None: ...
    def append_rows(self, table: str, rows: Iterable[Mapping[str, EditValue]]) -> None: ...
    def set_cell(self, sheet: str, row: int, col: int, value: EditValue) -> None: ...
    def set_at(self, sheet: str, cell: str, value: EditValue) -> None: ...
    @property
    def has_password(self) -> bool: ...
    def remove_password(self) -> None: ...
    def save(self, path: Union[str, "PathLike[str]"], *, password: Optional[str] = None) -> None: ...
    def to_bytes(self, *, password: Optional[str] = None) -> bytes: ...

def edit(
    source: Union[str, "PathLike[str]", bytes, IO[bytes]],
    *,
    password: Optional[str] = None,
) -> Editor: ...

def column_name(col: int) -> str: ...
def cell_name(row: int, col: int) -> str: ...
def parse_cell(cell: str) -> Tuple[int, int]: ...
