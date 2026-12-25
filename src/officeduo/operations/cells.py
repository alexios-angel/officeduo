"""What a spreadsheet can do in a program."""

from __future__ import annotations

import os
from collections.abc import Sequence
from dataclasses import dataclass
from itertools import groupby
from pathlib import Path
from typing import ClassVar

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Value
from officeduo.formats.files import make_folder
from officeduo.formats.values import check
from officeduo.operations.table import HELPER, Operations

CHARTS = ("column", "bar", "line", "pie", "scatter", "area")
ALIGN = ("left", "center", "right")


@dataclass
class Chart:
    """A chart: its sheet, name, kind ("column", ..., or "other"), title, and the cells it shows."""

    sheet: str
    name: str
    kind: str
    title: str
    cells: str
    """Where the program can tell: "Data!A1:B9"."""


class SpreadsheetOperations(Operations):
    """The rows for spreadsheets. A place is "Data!B2:C9", or "B2" on the first sheet."""

    kind: ClassVar = "spreadsheet"
    helpers: ClassVar = {
        "libreoffice": HELPER / "libreoffice" / "cells.py",
        "msoffice": HELPER / "msoffice" / "cells.py",
    }

    @property
    def sheet_names(self) -> list[str]:
        """The names of the sheets, in order."""
        return self.ask("sheet_names")

    def add_sheet(self, name: str) -> None:
        """Add an empty sheet at the end."""
        if name.casefold() in (known.casefold() for known in self.sheet_names):
            raise OfficeError(f"there is a sheet {name!r} already")
        self.ask("add_sheet", name=name)

    def remove_sheet(self, name: str) -> None:
        """Remove a sheet and what is on it."""
        self.ask("remove_sheet", name=places.sheet(name, self.sheet_names))

    def read(self, at: str) -> list[list[Value]]:
        """What the cells hold, row by row: a sheet ("Data"), a range or a cell.

        The program has worked the formulas out. A date is the number of days that it counts.
        """
        return self.ask("read", at=self._area(at))

    def formulas(self, at: str) -> list[list[str]]:
        """The formulas of the cells, row by row; an empty text where there is none."""
        return self.ask("formulas", at=self._area(at))

    def write(self, at: str, rows: Sequence[Sequence[Value]]) -> None:
        """Fill cells, from the cell `at` to the right and down. The look of a cell stays.

        Text that starts with "=" is a formula, as in English versions of the programs. None
        empties a cell.
        """
        sheet, top, left, *_ = area = self._cells(at)
        check(rows, area)
        for width, block in groupby(rows, key=len):  # a short row leaves the cells behind it alone
            same = [list(row) for row in block]
            end = top + len(same)
            if width:
                self.ask("write", at=[sheet, top, left, end - 1, left + width - 1], rows=same)
            top = end

    def format(
        self,
        at: str,
        *,
        number: str | None = None,
        bold: bool | None = None,
        color: str | None = None,
        fill: str | None = None,
        align: str | None = None,
        width: float | None = None,
    ) -> None:
        """Change how cells look. What is not given stays.

        `number` is a format such as "0.00" or "#,##0"; `color` (of the words) and `fill` are like
        "#1F6FB2"; `align` is "left", "center" or "right"; `width` is for each column, in inches.
        """
        if align is not None and align not in ALIGN:
            raise OfficeError(f"cells are aligned {', '.join(ALIGN)}, not {align!r}")
        look = {
            "number": number,
            "bold": bold,
            "color": color and places.colour(color),
            "fill": fill and places.colour(fill),
            "align": align,
            "width": width,
        }
        given = {name: value for name, value in look.items() if value is not None}
        self.ask("format", at=self._cells(at), **given)

    def recalculate(self) -> None:
        """Work out every formula again."""
        self.ask("recalculate")

    def add_chart(
        self,
        cells: str,
        kind: str = "column",
        *,
        title: str = "",
        x_title: str = "",
        y_title: str = "",
        at: str = "",
        size: tuple[float, float] = (6.0, 3.5),
    ) -> str:
        """Draw a chart of some cells, whose first row and column are names; gives its name.

        `kind` is "column", "bar", "line", "pie", "scatter" or "area". `at` is the cell under its
        upper left corner; without it, the chart is beside its cells. `size` is in inches.
        """
        if kind not in CHARTS:
            raise OfficeError(f"a chart is one of {', '.join(CHARTS)}, not {kind!r}")
        return self.ask(
            "add_chart",
            cells=self._cells(cells),
            kind=kind,
            title=title,
            x_title=x_title,
            y_title=y_title,
            at=self._cells(at) if at else "",
            size=size,
        )

    @property
    def charts(self) -> list[Chart]:
        """The charts, sheet by sheet."""
        return [Chart(**facts) for facts in self.ask("charts")]

    def chart_images(self, folder: str | os.PathLike[str], width: int = 1600) -> list[Path]:
        """Draw every chart as a PNG file in a folder, `width` dots wide; gives the files."""
        place = Path(folder).absolute()
        make_folder(place)
        return [place / name for name in self.ask("chart_images", folder=place, width=width)]

    def _area(self, at: str) -> places.Area | tuple[str]:
        """A place as the helpers want it: the sheet, then top, left, bottom, right, from 1."""
        sheet, area = places.find(at, self.sheet_names)
        return (sheet,) if area is None else area._replace(sheet=sheet)

    def _cells(self, at: str) -> places.Area:
        area = self._area(at)
        if not isinstance(area, places.Area):
            raise OfficeError(f"{at!r} is a whole sheet; say which cells, like {at}!A1:B9")
        return area

    def _place(self, at: str) -> places.Area:
        area = self._cells(at)
        if area[1:3] != area[3:]:
            raise OfficeError(f"{at!r} is not one cell")
        return area
