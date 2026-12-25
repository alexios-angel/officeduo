"""Cell addresses and colours, as people write them."""

from __future__ import annotations

import re
from collections.abc import Sequence
from typing import NamedTuple

from officeduo.errors import OfficeError

ROWS, COLUMNS = 1_048_576, 16_384  # the most that both programs can have
_ADDRESS = re.compile(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})")


def letters(column: int) -> str:
    """The letters of a column, counted from 1: 28 is "AB"."""
    made = ""
    while column > 0:
        column, rest = divmod(column - 1, 26)
        made = chr(65 + rest) + made
    return made


def column_of(text: str) -> int:
    """The number of a column, counted from 1: "AB" is 28."""
    number = 0
    for letter in text.upper():
        number = number * 26 + ord(letter) - 64
    return number


def cell(text: str) -> tuple[int, int]:
    """Row and column of an address, counted from 1: "B2" is (2, 2)."""
    match = _ADDRESS.fullmatch(text)
    if match:
        row, column = int(match[2]), column_of(match[1])
        if row <= ROWS and column <= COLUMNS:
            return row, column
    raise OfficeError(f"{text!r} is not a cell like B2")


def address(row: int, column: int) -> str:
    """The address of a cell: (2, 2) is "B2"."""
    return f"{letters(column)}{row}"


class Area(NamedTuple):
    """Cells on a sheet, counted from 1, the last ones included."""

    sheet: str
    top: int
    left: int
    bottom: int
    right: int

    def holds(self, row: int, column: int) -> bool:
        """Whether a cell is one of these."""
        return self.top <= row <= self.bottom and self.left <= column <= self.right

    @property
    def cells(self) -> str:
        """The cells without their sheet: "B2:C3", or "B2"."""
        first, last = address(self.top, self.left), address(self.bottom, self.right)
        return first if first == last else f"{first}:{last}"


def split(at: str) -> tuple[str, str]:
    """The sheet and the cells of a place: "Data!B2:C3" is ("Data", "B2:C3")."""
    if at.startswith("'") and "'!" in at:
        sheet, _, cells = at[1:].rpartition("'!")
        return sheet.replace("''", "'"), cells
    sheet, mark, cells = at.rpartition("!")
    return (sheet, cells) if mark else ("", at)


def area(at: str) -> Area:
    """The cells that "Data!B2:C3", "B2" or "'My sheet'!A1" name."""
    sheet, cells = split(at)
    first, _, last = cells.partition(":")
    try:
        (top, left), (bottom, right) = cell(first), cell(last or first)
    except OfficeError:
        raise OfficeError(f"{at!r} is not a cell or a range like B2, A1:C9 or Data!B2") from None
    return Area(sheet, min(top, bottom), min(left, right), max(top, bottom), max(left, right))


def find(at: str, sheets: Sequence[str]) -> tuple[str, Area | None]:
    """The sheet and the cells that a place names, and None for the whole sheet.

    "Data" is a sheet, "Data!B2:C3" are cells on it, and "B2" is a cell on the first sheet.
    """
    name, cells = (at, "") if at in sheets else split(at)
    if not name and sheets:
        name = sheets[0]
    return sheet(name, sheets), area(cells) if cells else None


def sheet(name: str, sheets: Sequence[str]) -> str:
    """The name of a sheet as the file writes it: "data" finds "Data"."""
    folded = {known.casefold(): known for known in reversed(sheets)}
    if name in sheets:
        return name
    if name.casefold() not in folded:
        raise OfficeError(f"there is no sheet {name!r}; the sheets are {', '.join(sheets)}")
    return folded[name.casefold()]


def colour(text: str) -> tuple[int, int, int]:
    """Red, green and blue of "#1F6FB2"."""
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", text):
        raise OfficeError(f"{text!r} is not a colour like #1F6FB2")
    return int(text[1:3], 16), int(text[3:5], 16), int(text[5:7], 16)
