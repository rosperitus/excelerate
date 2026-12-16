"""Read, write and recalculate spreadsheets.

    import excelerate

    wb = excelerate.open("report.xlsx")
    ws = wb["Sales"]
    ws["B2"] = 5
    ws["C2"] = "=B2*2"
    wb.recalculate()
    print(ws["C2"].value)          # 10.0
    wb.save("report.xlsb")

Rows and columns are numbered from 1, as Excel shows them.
"""

from __future__ import annotations

import os
from typing import Any, Iterator, Optional, Union

from ._native import Book, CellError, ExcelerateError, cell_index, range_index

__all__ = [
    "Workbook",
    "Sheet",
    "Cell",
    "CellError",
    "ExcelerateError",
    "open",
    "load",
]

PathLike = Union[str, "os.PathLike[str]"]


def open(  # noqa: A001
    path: PathLike,
    *,
    password: Optional[str] = None,
    codepage: Optional[int] = None,
    max_expanded: Optional[int] = None,
) -> "Workbook":
    """Reads a workbook from a file: xlsx, xlsm, xlsb, xls, ods, csv, html,
    SYLK, Gnumeric or SpreadsheetML. The bytes decide the format.

    ``codepage`` (1251 for Cyrillic) reads an Excel 5 or 95 workbook that does
    not name its code page; one that does keeps its own. ``max_expanded``
    raises the 512 MB a zipped package may expand to, for a large file you
    trust."""
    return Workbook(Book.open(path, password, codepage, max_expanded))


def load(
    data: bytes,
    name: Optional[str] = None,
    *,
    password: Optional[str] = None,
    codepage: Optional[int] = None,
    max_expanded: Optional[int] = None,
) -> "Workbook":
    """Reads a workbook from bytes in memory. ``name`` matters only where the
    bytes do not tell the format, as with CSV. The other arguments are as for
    :func:`open`."""
    return Workbook(Book.from_bytes(data, name, password, codepage, max_expanded))


class Workbook:
    """A workbook: its sheets by name or position, saving and recalculation."""

    def __init__(self, book: Optional[Book] = None) -> None:
        self._book = book if book is not None else Book()

    @property
    def sheetnames(self) -> list[str]:
        return self._book.sheet_names()

    def __len__(self) -> int:
        return len(self.sheetnames)

    def __iter__(self) -> Iterator["Sheet"]:
        return (Sheet(self._book, i) for i in range(len(self)))

    def __getitem__(self, key: Union[str, int]) -> "Sheet":
        if isinstance(key, int):
            count = len(self)
            index = key + count if key < 0 else key
            if not 0 <= index < count:
                raise IndexError(f"there is no sheet {key}")
            return Sheet(self._book, index)
        index = self._book.sheet_index(key)
        if index is None:
            raise KeyError(key)
        return Sheet(self._book, index)

    def __contains__(self, name: str) -> bool:
        return self._book.sheet_index(name) is not None

    @property
    def active(self) -> "Sheet":
        """The sheet the workbook opens on."""
        return Sheet(self._book, self._book.active)

    @active.setter
    def active(self, sheet: Union["Sheet", int]) -> None:
        self._book.active = sheet.index if isinstance(sheet, Sheet) else sheet

    def create_sheet(self, name: str) -> "Sheet":
        """Adds an empty sheet at the end."""
        return Sheet(self._book, self._book.add_sheet(name))

    def recalculate(self) -> int:
        """Recomputes every formula; returns how many were computed."""
        return self._book.recalculate()

    def save(self, path: PathLike) -> None:
        """Writes to a file; the extension picks the format: xlsx, xlsm,
        xlsb, xls, ods, csv (the active sheet) or html."""
        self._book.save(path)

    def to_bytes(self, format: str = "xlsx") -> bytes:  # noqa: A002
        """The workbook as the bytes of a file in ``format``."""
        return self._book.to_bytes(format)

    def __repr__(self) -> str:
        return f"<Workbook {self.sheetnames!r}>"


class Sheet:
    """One sheet. ``ws["B2"]`` is a cell, ``ws["A1:C9"]`` a range of values,
    ``ws["B2"] = 5`` sets a cell."""

    def __init__(self, book: Book, index: int) -> None:
        self._book = book
        self.index = index

    @property
    def title(self) -> str:
        return self._book.sheet_names()[self.index]

    @title.setter
    def title(self, name: str) -> None:
        self._book.rename_sheet(self.index, name)

    def cell(self, row: int, column: int, value: Any = ...) -> "Cell":
        """The cell at ``row`` and ``column``, both from 1; sets it first
        when ``value`` is given."""
        if value is not ...:
            self._book.set(self.index, row, column, value)
        return Cell(self._book, self.index, row, column)

    def __getitem__(self, address: str) -> Any:
        if ":" in address:
            return self.values(address)
        return self.cell(*cell_index(address))

    def __setitem__(self, address: str, value: Any) -> None:
        if ":" in address:
            row, column, _, _ = range_index(address)
            self._book.set_range(self.index, row, column, value)
        else:
            self._book.set(self.index, *cell_index(address), value)

    def values(self, area: Optional[str] = None) -> list[list[Any]]:
        """The values of ``area`` (``"A1:C9"``), or of the used range, a list
        per row - one call into the library, however large."""
        corners = range_index(area) if area else self.dimension
        if corners is None:
            return []
        return self._book.get_range(self.index, *corners)

    def append(self, row: list[Any]) -> None:
        """Writes ``row`` below the last used row, from column A."""
        corners = self.dimension
        self._book.set_range(self.index, corners[2] + 1 if corners else 1, 1, [row])

    def iter_rows(self, values_only: bool = True) -> Iterator[list[Any]]:
        """The rows of the used range, as values or as ``Cell`` objects."""
        corners = self.dimension
        if corners is None:
            return
        row1, column1, row2, column2 = corners
        if values_only:
            yield from self.values()
            return
        for row in range(row1, row2 + 1):
            yield [Cell(self._book, self.index, row, c) for c in range(column1, column2 + 1)]

    @property
    def dimension(self) -> Optional[tuple[int, int, int, int]]:
        """``(row1, column1, row2, column2)`` of the used range, or ``None``."""
        return self._book.dimension(self.index)

    @property
    def max_row(self) -> int:
        corners = self.dimension
        return corners[2] if corners else 0

    @property
    def max_column(self) -> int:
        corners = self.dimension
        return corners[3] if corners else 0

    def to_pandas(self, area: Optional[str] = None, header: bool = True) -> Any:
        """The sheet, or ``area``, as a ``pandas.DataFrame``; the first row
        names the columns unless ``header`` is false. Needs pandas."""
        import pandas as pd

        rows = self.values(area)
        if not header or not rows:
            return pd.DataFrame(rows)
        names = [str(n) if n is not None else f"Unnamed: {i}" for i, n in enumerate(rows[0])]
        return pd.DataFrame(rows[1:], columns=names)

    def __repr__(self) -> str:
        return f"<Sheet {self.title!r}>"


class Cell:
    """One cell: its value, formula and the text it shows."""

    __slots__ = ("_book", "_sheet", "row", "column")

    def __init__(self, book: Book, sheet: int, row: int, column: int) -> None:
        self._book = book
        self._sheet = sheet
        self.row = row
        self.column = column

    @property
    def value(self) -> Any:
        """``None``, ``bool``, ``float``, ``str``, ``datetime`` or
        ``CellError``; a formula gives its last computed result."""
        return self._book.get(self._sheet, self.row, self.column)

    @value.setter
    def value(self, value: Any) -> None:
        self._book.set(self._sheet, self.row, self.column, value)

    @property
    def formula(self) -> Optional[str]:
        """The formula with its ``=``, or ``None`` for a value."""
        return self._book.formula(self._sheet, self.row, self.column)

    @property
    def text(self) -> str:
        """What the cell shows: the value through its number format."""
        return self._book.text(self._sheet, self.row, self.column)

    def __repr__(self) -> str:
        return f"<Cell R{self.row}C{self.column} {self.value!r}>"
