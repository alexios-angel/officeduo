"""What the two kinds of spreadsheet files share: checking values, and giving rows."""

from __future__ import annotations

import math
from collections.abc import Iterable, Mapping, Sequence
from typing import TypeVar

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Value
from officeduo.formats.xml import fit

T = TypeVar("T")
_MOST = 20_000_000  # cells in one answer: about what 2 GB of memory can hold


def check(rows: Sequence[Sequence[Value]], area: places.Area) -> None:
    """Raise OfficeError when these rows cannot be written from the first cell of an area."""
    width = max(map(len, rows), default=0)
    if area.top + len(rows) - 1 > places.ROWS or area.left + width - 1 > places.COLUMNS:
        raise OfficeError(f"{len(rows):,} rows of {width:,} cells do not fit on the sheet there")
    for value in (value for row in rows for value in row):
        if value is not None and not isinstance(value, (str, int, float, bool)):
            kind = type(value).__name__
            raise OfficeError(f"a cell holds a number, text, True, False or None, not a {kind}")
        if isinstance(value, float) and not math.isfinite(value):
            raise OfficeError(f"a cell cannot hold {value}")
        if isinstance(value, str):
            fit(value)


def refuse_hidden(
    rows: Sequence[Sequence[Value]],
    area: places.Area,
    merged: Iterable[places.Area] = (),
    arrays: Iterable[places.Area] = (),
) -> None:
    """Raise OfficeError when a value would vanish: behind a merged cell, or in an array formula."""
    for block, array in (*((m, False) for m in merged), *((a, True) for a in arrays)):
        for row in range(max(area.top, block.top), min(area.top + len(rows), block.bottom + 1)):
            values = rows[row - area.top]
            last = min(area.left + len(values), block.right + 1)
            for column in range(max(area.left, block.left), last):
                where = places.address(row, column)
                if array:
                    raise OfficeError(
                        f"{where} belongs to the array formula in {block.cells}; "
                        "change it in a program"
                    )
                if (row, column) != block[1:3] and values[column - area.left] is not None:
                    raise OfficeError(
                        f"{where} is hidden behind the merged cells {block.cells}, where nobody "
                        f"sees what it holds; write to {places.address(*block[1:3])}"
                    )


def reread(text: str) -> int | float | str:
    """A number that is written as text. What is no number stays text."""
    try:
        number = float(text)
    except ValueError:
        return text
    if not math.isfinite(number):  # float() also reads "nan" and "infinity"
        return text
    return int(number) if number.is_integer() and abs(number) < 1e15 else number


def used(rows: Sequence[Sequence[Value]], formulas: Mapping[tuple[int, int], str]) -> places.Area:
    """The part of a sheet with values or formulas. A formula may have no result yet."""
    bottom = max((row for row, _ in formulas), default=0)
    right = max((column for _, column in formulas), default=0)
    return places.Area("", 1, 1, max(len(rows), bottom), max(right, *map(len, rows), 0))


def grid(found: Mapping[tuple[int, int], T], area: places.Area | None, empty: T) -> list[list[T]]:
    """Cells by place as a list of rows. Without an area it ends with the last one that is used."""
    if area is None:
        filled = [place for place, value in found.items() if value not in (None, "")]
        bottom = max((row for row, _ in filled), default=0)
        area = places.Area("", 1, 1, bottom, max((column for _, column in filled), default=0))
    height, width = area.bottom - area.top + 1, area.right - area.left + 1
    if height * width > _MOST:
        raise OfficeError(f"{height:,} rows of {width:,} cells are too many; ask for a range")
    return [
        [found.get((row, column), empty) for column in range(area.left, area.right + 1)]
        for row in range(area.top, area.bottom + 1)
    ]
