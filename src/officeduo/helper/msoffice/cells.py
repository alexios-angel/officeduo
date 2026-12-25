"""What a spreadsheet can do, in Excel."""

from __future__ import annotations

import re
from collections.abc import Iterator
from pathlib import Path
from typing import Any

from officeduo.helper.msoffice.office import INCH
from officeduo.helper.msoffice.words import as_text
from officeduo.helper.serve import Problem, Target, refuse_hidden

_CHARTS = {"column": 51, "bar": 57, "line": 4, "pie": 5, "scatter": -4169, "area": 1}
_KINDS = {**{number: kind for kind, number in _CHARTS.items()}, 65: "line"}  # 65: with markers
_ALIGN = {"left": -4131, "center": -4108, "right": -4152}
_ERRORS = {
    2000: "#NULL!",
    2007: "#DIV/0!",
    2015: "#VALUE!",
    2023: "#REF!",
    2029: "#NAME?",
    2036: "#NUM!",
    2042: "#N/A",
}
_WIDEST = 255  # letters


def _cells(document: Any, at: list[Any]) -> Any:
    """The cells of a place: a sheet, then top, left, bottom, right. A sheet alone: what is used."""
    sheet = document.Worksheets(at[0])
    if len(at) > 1:
        top, left, bottom, right = at[1:]
    else:
        used, top, left = sheet.UsedRange, 1, 1
        bottom, right = used.Row + used.Rows.Count - 1, used.Column + used.Columns.Count - 1
    return sheet.Range(sheet.Cells(top, left), sheet.Cells(bottom, right))


def _rows(held: Any) -> list[list[Any]]:
    """What a range gives: rows, or for one cell only its value."""
    return [list(row) for row in held] if isinstance(held, tuple) else [[held]]


def sheet_names(it: Target) -> list[str]:
    """The names of the sheets."""
    return [sheet.Name for sheet in it.document.Worksheets]


def add_sheet(it: Target, name: str) -> None:
    """A sheet at the end."""
    sheets = it.document.Worksheets
    sheets.Add(None, sheets(sheets.Count)).Name = name


def remove_sheet(it: Target, name: str) -> None:
    """Remove a sheet."""
    if it.document.Worksheets.Count == 1:
        raise Problem(f"{name!r} is the only sheet, and a spreadsheet must have one")
    it.document.Worksheets(name).Delete()


def read(it: Target, at: list[Any]) -> list[list[Any]]:
    """What the cells hold."""
    rows = [[_value(v) for v in row] for row in _rows(_cells(it.document, at).Value2)]
    return [] if rows == [[None]] and len(at) == 1 else rows


def _value(value: Any) -> Any:
    if value == "" or isinstance(value, bool):
        return value if value != "" else None
    if isinstance(value, int):  # a number is always a float; this is the code of an error
        return _ERRORS.get(value & 0xFFFF, "#ERROR!")
    whole = isinstance(value, float) and value.is_integer() and abs(value) < 1e15
    return int(value) if whole else value


def formulas(it: Target, at: list[Any]) -> list[list[str]]:
    """The formulas, as they are in an .xlsx file."""
    rows = _rows(_cells(it.document, at).Formula)
    return [[f if isinstance(f, str) and f[:1] == "=" else "" for f in row] for row in rows]


def write(it: Target, at: list[Any], rows: list[list[Any]]) -> None:
    """Fill cells. Text stays text ("007"), and what starts with "=" is a formula."""
    given = [[_given(value) for value in row] for row in rows]
    area = _cells(it.document, at)
    refuse_hidden(rows, at, _merged(area))
    _refuse_part_of_array(area, at)
    area.Value2 = given if area.Count > 1 else given[0][0]


def _refuse_part_of_array(area: Any, at: list[Any]) -> None:
    """Excel, which may ask nothing here, would leave such cells as they are without a word."""
    if area.HasArray is False:  # None when some have one and some have not
        return
    top, left, bottom, right = at[1:]
    for number in range(1, area.Count + 1):
        cell = area.Cells(number)
        if cell.HasArray:
            block = cell.CurrentArray
            low = block.Row + block.Rows.Count - 1
            wide = block.Column + block.Columns.Count - 1
            if block.Row < top or block.Column < left or low > bottom or wide > right:
                where = block.Address.replace("$", "")
                raise Problem(
                    f"these cells have a part of the array formula in {where}; write to all of it"
                )


def _merged(area: Any) -> Iterator[tuple[int, int, int, int]]:
    """The four sides of the merged cells that these cells touch."""
    if area.MergeCells is False:  # None when some are and some are not
        return
    seen = set()
    for number in range(1, area.Count + 1):
        block = area.Cells(number).MergeArea
        place = block.Row, block.Column
        if block.Count > 1 and place not in seen:
            seen.add(place)
            yield (
                *place,
                block.Row + block.Rows.Count - 1,
                block.Column + block.Columns.Count - 1,
            )


def _given(value: Any) -> Any:
    if isinstance(value, str):
        return value if value[:1] == "=" else as_text(value) if value else None
    whole = isinstance(value, int) and not isinstance(value, bool)
    return float(value) if whole else value  # COM has no room for large whole numbers


def format(
    it: Target,
    at: list[Any],
    *,
    number: str | None = None,
    bold: bool | None = None,
    color: list[int] | None = None,
    fill: list[int] | None = None,
    align: str | None = None,
    width: float | None = None,
) -> None:
    """Change how cells look."""
    area = _cells(it.document, at)
    if number is not None:
        area.NumberFormat = number
    if bold is not None:
        area.Font.Bold = bold
    if color is not None:
        area.Font.Color = _number(color)
    if fill is not None:
        area.Interior.Color = _number(fill)
    if align is not None:
        area.HorizontalAlignment = _ALIGN[align]
    if width is not None:
        for column in area.Columns:
            _widen(column, width * INCH)


def _number(color: list[int]) -> int:
    red, green, blue = color
    return blue << 16 | green << 8 | red


def _widen(column: Any, points: float) -> None:
    """Excel takes a width in letters and gives it in points; a few steps bring them together."""
    column.ColumnWidth = 10
    for _ in range(3):
        column.ColumnWidth = min(_WIDEST, column.ColumnWidth * points / column.Width)


def recalculate(it: Target) -> None:
    """Work out every formula."""
    it.document.Application.CalculateFull()


# charts


def add_chart(
    it: Target,
    cells: list[Any],
    kind: str = "column",
    *,
    title: str = "",
    x_title: str = "",
    y_title: str = "",
    at: Any = "",
    size: tuple[float, float] = (6.0, 3.5),
) -> str:
    """Draw a chart."""
    data = _cells(it.document, cells)
    if at:
        spot = _cells(it.document, at)
    else:
        spot = data.Worksheet.Cells(data.Row, data.Column + data.Columns.Count + 1)
    wide, high = (side * INCH for side in size)
    shape = spot.Worksheet.Shapes.AddChart2(-1, _CHARTS[kind], spot.Left, spot.Top, wide, high)
    chart = shape.Chart
    _fill(chart, data)
    _name(chart, title)
    if kind != "pie":
        for number, words in ((1, x_title), (2, y_title)):
            axis = chart.Axes(number)
            axis.HasTitle = bool(words)
            if words:
                axis.AxisTitle.Text = words
    return shape.Name


def _fill(chart: Any, data: Any) -> None:
    """Excel takes a first column of numbers for data, so say which cells are names."""
    rows, columns = data.Rows.Count, data.Columns.Count
    if rows < 2 or columns < 2:
        chart.SetSourceData(data)
        return
    while chart.SeriesCollection().Count:
        chart.SeriesCollection(1).Delete()
    sheet = data.Worksheet
    names = sheet.Range(data.Cells(2, 1), data.Cells(rows, 1))
    quoted = sheet.Name.replace("'", "''")
    for column in range(2, columns + 1):
        series = chart.SeriesCollection().NewSeries()
        series.Name = f"='{quoted}'!{data.Cells(1, column).Address}"
        series.Values = sheet.Range(data.Cells(2, column), data.Cells(rows, column))
        series.XValues = names


def _name(chart: Any, title: str) -> None:
    chart.HasTitle = bool(title)  # Excel gives a chart of one row of numbers their name
    if title:
        chart.ChartTitle.Text = title


def _charts(document: Any) -> Iterator[tuple[Any, Any]]:
    for sheet in document.Worksheets:
        for number in range(1, sheet.ChartObjects().Count + 1):
            yield sheet, sheet.ChartObjects(number)


def charts(it: Target) -> list[dict[str, Any]]:
    """The charts. Excel does not tell the cells of a whole chart."""
    return [
        {
            "sheet": sheet.Name,
            "name": held.Name,
            "kind": _KINDS.get(held.Chart.ChartType, "other"),
            "title": held.Chart.ChartTitle.Text if held.Chart.HasTitle else "",
            "cells": "",
        }
        for sheet, held in _charts(it.document)
    ]


def chart_images(it: Target, folder: str, width: int = 1600) -> list[str]:
    """A PNG for each chart; gives the names of the files."""
    made = []
    for number, (sheet, held) in enumerate(_charts(it.document), 1):
        name = re.sub(r"[^\w -]", "_", f"{sheet.Name}-{number}") + ".png"
        _draw(held, Path(folder, name), width)
        made.append(name)
    return made


def _draw(held: Any, path: Path, width: int) -> None:
    """Excel draws a chart as large as it is, so it gets the wanted size for a moment."""
    before = held.Width, held.Height
    try:
        scale = width * 0.75 / held.Width  # a dot is three quarters of a point on most screens
        for _ in range(2):
            held.Width, held.Height = before[0] * scale, before[1] * scale
            held.Chart.Export(str(path), "PNG")
            drawn = int.from_bytes(path.read_bytes()[16:20], "big")
            if abs(drawn - width) <= 1:
                break
            scale *= width / drawn
    finally:
        held.Width, held.Height = before
