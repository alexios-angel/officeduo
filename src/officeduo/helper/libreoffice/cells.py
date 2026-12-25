"""What a spreadsheet can do, in LibreOffice."""

from __future__ import annotations

import re
from collections.abc import Iterator
from pathlib import Path
from typing import Any

import uno
from com.sun.star.awt import Rectangle
from com.sun.star.lang import Locale
from com.sun.star.uno import RuntimeException

from officeduo.helper.libreoffice.office import INCH, address, each, options, url
from officeduo.helper.serve import Problem, Target, refuse_hidden

_CHARTS = {
    "column": "Bar",
    "bar": "Bar",
    "line": "Line",
    "pie": "Pie",
    "scatter": "XY",
    "area": "Area",
}
_ALIGN = {"left": "LEFT", "center": "CENTER", "right": "RIGHT"}
_LIKE_XLSX = 3  # com.sun.star.sheet.AddressConvention.XL_OOX: =SUM(Data!A1:A3,2)
_UNKNOWN_NAME = 525


def _cells(document: Any, at: list[Any]) -> Any:
    """The cells of a place: a sheet, then top, left, bottom, right. A sheet alone: what is used."""
    sheet = document.Sheets.getByName(at[0])
    if len(at) > 1:
        top, left, bottom, right = at[1:]
        return sheet.getCellRangeByPosition(left - 1, top - 1, right - 1, bottom - 1)
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last = cursor.RangeAddress
    return sheet.getCellRangeByPosition(0, 0, last.EndColumn, last.EndRow)


def _formula_parser(document: Any) -> Any:
    parser = document.createInstance("com.sun.star.sheet.FormulaParser")
    parser.CompileEnglish, parser.FormulaConvention = True, _LIKE_XLSX
    return parser


def sheet_names(it: Target) -> list[str]:
    """The names of the sheets."""
    return list(it.document.Sheets.ElementNames)


def add_sheet(it: Target, name: str) -> None:
    """A sheet at the end."""
    it.document.Sheets.insertNewByName(name, it.document.Sheets.Count)


def remove_sheet(it: Target, name: str) -> None:
    """Remove a sheet."""
    if it.document.Sheets.Count == 1:
        raise Problem(f"{name!r} is the only sheet, and a spreadsheet must have one")
    it.document.Sheets.removeByName(name)


def read(it: Target, at: list[Any]) -> list[list[Any]]:
    """What the cells hold."""
    area = _cells(it.document, at)
    rows = [[_value(value) for value in row] for row in area.getDataArray()]
    logical = uno.getConstantByName("com.sun.star.util.NumberFormat.LOGICAL")
    corner = area.RangeAddress
    for shown in area.getCellFormatRanges() if any(map(any, rows)) else ():
        if it.document.NumberFormats.getByKey(shown.NumberFormat).Type & logical:
            place = shown.RangeAddress
            for row in rows[place.StartRow - corner.StartRow : place.EndRow - corner.StartRow + 1]:
                for column in range(
                    place.StartColumn - corner.StartColumn, place.EndColumn - corner.StartColumn + 1
                ):
                    row[column] = bool(row[column]) if row[column] in (0, 1) else row[column]
    return [] if rows == [[None]] and len(at) == 1 else rows


def _value(value: Any) -> Any:
    if value == "":
        return None
    whole = isinstance(value, float) and value.is_integer() and abs(value) < 1e15
    return int(value) if whole else value


def formulas(it: Target, at: list[Any]) -> list[list[str]]:
    """The formulas, as they are in an .xlsx file."""
    area, parser = _cells(it.document, at), _formula_parser(it.document)
    rows = [["" for _ in row] for row in area.getDataArray()]
    corner = area.RangeAddress
    kinds = uno.getConstantByName("com.sun.star.sheet.CellFlags.FORMULA")
    for block in each(area.queryContentCells(kinds)):
        place = block.RangeAddress
        for row in range(place.StartRow, place.EndRow + 1):
            for column in range(place.StartColumn, place.EndColumn + 1):
                cell = area.getCellByPosition(column - corner.StartColumn, row - corner.StartRow)
                words = parser.printFormula(cell.getTokens(), cell.CellAddress)
                words = re.sub(r"_xlfn\.(?:_xlws\.)?", "", words)
                rows[row - corner.StartRow][column - corner.StartColumn] = f"={words}"
    return rows


def write(it: Target, at: list[Any], rows: list[list[Any]]) -> None:
    """Fill cells. Text stays text ("007"), and what starts with "=" is a formula."""
    area, parser = _cells(it.document, at), _formula_parser(it.document)
    refuse_hidden(rows, at, _merged(area))
    try:
        area.setDataArray(tuple(tuple("" if _later(v) else v for v in row) for row in rows))
    except RuntimeException:  # it gives no reason
        raise Problem(
            f"{address(area)} cannot be filled: it has a part of an array formula, or is protected"
        ) from None
    for down, row in enumerate(rows):
        for right, value in enumerate(row):
            if isinstance(value, bool):
                area.getCellByPosition(right, down).setFormula(f"={str(value).upper()}()")
            elif _later(value) and value is not None:
                cell = area.getCellByPosition(right, down)
                cell.setTokens(parser.parseFormula(value[1:], cell.CellAddress))
                if cell.getError() == _UNKNOWN_NAME:
                    cell.setFormula(cell.getFormula())  # knows newer functions by their plain names


def _merged(area: Any) -> Iterator[tuple[int, int, int, int]]:
    """The four sides, counted from 1, of the merged cells that these cells touch."""
    sheet = area.Spreadsheet
    around = sheet.createCursorByRange(area)
    around.collapseToMergedArea()  # also of those that begin outside
    for look in each(around.getCellFormatRanges()) if around.IsMerged else ():
        size = look.RangeAddress
        rows = range(size.EndRow - size.StartRow + 1) if look.IsMerged else ()
        for row in rows:
            for column in range(size.EndColumn - size.StartColumn + 1):
                whole = sheet.createCursorByRange(look.getCellByPosition(column, row))
                whole.collapseToMergedArea()
                place = whole.RangeAddress
                yield (
                    place.StartRow + 1,
                    place.StartColumn + 1,
                    place.EndRow + 1,
                    place.EndColumn + 1,
                )


def _later(value: Any) -> bool:
    return value is None or isinstance(value, bool) or (isinstance(value, str) and value[:1] == "=")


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
        formats, english, its_own = it.document.NumberFormats, Locale("en", "US", ""), Locale()
        area.NumberFormat = formats.addNewConverted(number, english, its_own)
    if bold is not None:
        area.CharWeight = 150.0 if bold else 100.0
    if color is not None:
        area.CharColor = _number(color)
    if fill is not None:
        area.CellBackColor = _number(fill)
    if align is not None:
        area.HoriJustify = uno.Enum("com.sun.star.table.CellHoriJustify", _ALIGN[align])
    if width is not None:
        area.Columns.Width = round(width * INCH)


def _number(color: list[int]) -> int:
    red, green, blue = color
    return red << 16 | green << 8 | blue


def recalculate(it: Target) -> None:
    """Work out every formula."""
    it.document.calculateAll()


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
        sheet, spot = it.document.Sheets.getByName(at[0]), _cells(it.document, at)
    else:
        sheet, last = data.Spreadsheet, data.RangeAddress
        spot = sheet.getCellByPosition(last.EndColumn + 2, last.StartRow)
    taken = {name for page in each(it.document.Sheets) for name in page.Charts.ElementNames}
    name = next(f"Chart {n}" for n in range(1, len(taken) + 2) if f"Chart {n}" not in taken)
    wide, high = (round(side * INCH) for side in size)
    place = Rectangle(spot.Position.X, spot.Position.Y, wide, high)
    sheet.Charts.addNewByName(name, place, (data.RangeAddress,), True, True)
    chart = sheet.Charts.getByName(name).EmbeddedObject
    chart.Diagram = chart.createInstance(f"com.sun.star.chart.{_CHARTS[kind]}Diagram")
    if kind in ("column", "bar"):
        chart.Diagram.Vertical = kind == "bar"  # it means the axis of the names
    chart.HasMainTitle = bool(title)
    if title:
        chart.Title.String = title
    if kind != "pie":
        chart.Diagram.HasXAxisTitle, chart.Diagram.HasYAxisTitle = bool(x_title), bool(y_title)
        if x_title:
            chart.Diagram.XAxisTitle.String = x_title
        if y_title:
            chart.Diagram.YAxisTitle.String = y_title
    return name


def _charts(document: Any) -> Iterator[tuple[Any, Any]]:
    for sheet in each(document.Sheets):
        for chart in each(sheet.Charts):
            yield sheet, chart


def charts(it: Target) -> list[dict[str, Any]]:
    """The charts."""
    words = {shape: kind for kind, shape in reversed(_CHARTS.items())}
    found = []
    for sheet, chart in _charts(it.document):
        drawn = chart.EmbeddedObject
        shape = drawn.Diagram.DiagramType.rpartition(".")[2].replace("Diagram", "")
        kind = words.get(shape, "other")
        found.append(
            {
                "sheet": sheet.Name,
                "name": chart.Name,
                "kind": "bar" if kind == "column" and drawn.Diagram.Vertical else kind,
                "title": drawn.Title.String if drawn.HasMainTitle else "",
                "cells": ",".join(_address(it.document, area) for area in chart.Ranges),
            }
        )
    return found


def _address(document: Any, area: Any) -> str:
    sheet = document.Sheets.getByIndex(area.Sheet)
    cells = sheet.getCellRangeByPosition(
        area.StartColumn, area.StartRow, area.EndColumn, area.EndRow
    )
    return f"{sheet.Name}!{address(cells)}"


def chart_images(it: Target, folder: str, width: int = 1600) -> list[str]:
    """A PNG for each chart; gives the names of the files."""
    made = []
    for number, (sheet, chart) in enumerate(_charts(it.document), 1):
        shapes = (s for s in each(sheet.DrawPage) if getattr(s, "PersistName", "") == chart.Name)
        shape = next(shapes, None)
        if shape is None:
            raise Problem(f"the chart {chart.Name!r} cannot be drawn")
        name = re.sub(r"[^\w -]", "_", f"{sheet.Name}-{number}") + ".png"
        dots = options(
            PixelWidth=width, PixelHeight=round(width * shape.Size.Height / shape.Size.Width)
        )
        export = it.office.create("com.sun.star.drawing.GraphicExportFilter")
        export.setSourceDocument(shape)
        given = uno.Any("[]com.sun.star.beans.PropertyValue", dots)
        export.filter(
            options(MediaType="image/png", URL=url(str(Path(folder, name))), FilterData=given)
        )
        made.append(name)
    return made
