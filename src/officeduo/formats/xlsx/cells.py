"""The cells of a workbook: search them, read them, fill them."""

from __future__ import annotations

from collections.abc import Iterator, Sequence
from functools import cached_property
from typing import BinaryIO

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Cells, Value
from officeduo.formats.contract import Span
from officeduo.formats.ooxml import OoxmlFile
from officeduo.formats.values import check, grid, refuse_hidden, used
from officeduo.formats.xlsx.sheets import Sheet, Strings
from officeduo.formats.xml import make, qn

_AFTER_CALC = ("oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes")
_AFTER_CALC += ("webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst")


class BookFile(OoxmlFile):
    """The base of every part of `Xlsx`."""

    folder, kind = "xl", "spreadsheet"

    def load(self, file: BinaryIO) -> None:
        """Read the package. The sheets are looked up when they are first needed."""
        super().load(file)
        self.__dict__.pop("sheets", None)
        self._results = True  # as long as nothing was written, they are right

    @cached_property
    def sheets(self) -> dict[str, Sheet]:
        """The sheets with cells by name, in the order of their tabs."""
        links = self.links()
        shared = links.related("sharedStrings")
        strings = Strings(self.package[shared[0]] if shared else None)
        found = {}
        for element in self.xml(self.main).iter(qn("x:sheet")):
            link = links.target(element.get(qn("r:id"), ""))
            if link.kind == "worksheet":  # a sheet can also be one large chart
                name = element.get("name", "")
                found[name] = Sheet(name, self.package[link.part], strings)
        return found

    @property
    def content(self) -> list[str]:
        """The parts with the sheets."""
        return [sheet.part.name for sheet in self.sheets.values()]


class Cell:
    """The words that one cell shows."""

    __slots__ = ("_file", "_sheet", "column", "fixed", "row", "text")

    def __init__(self, file: XlsxCells, sheet: Sheet, row: int, column: int, value: Value) -> None:
        """`fixed` is set by the one who knows: a number, a date, or a formula's result."""
        self._file, self._sheet, self.row, self.column = file, sheet, row, column
        self.fixed = False
        self.text = str(value).upper() if isinstance(value, bool) else str(value)

    @property
    def where(self) -> str:
        """The place: "Data!B2"."""
        return f"{self._sheet.name}!{places.address(self.row, self.column)}"

    def write(self, spans: Sequence[Span]) -> int:
        """Put new words in. They stay words, also when they read like a number or a formula."""
        if self.fixed:
            return 0
        new = self.text
        for start, end, text in reversed(spans):
            new = new[:start] + text + new[end:]
        value = f"'{new}" if new.startswith("=") else new
        here = places.Area(self._sheet.name, self.row, self.column, self.row, self.column)
        self._file.rename_columns(self._sheet, [[value]], here)
        words = self._sheet.words(self.row, self.column)
        if words is None:
            self._sheet.put(self.row, self.column, value)
        else:
            words.write(spans)
        self._file.recalculate(lost_formula=False)
        return len(spans)


class XlsxCells(BookFile, Cells):
    """The cells of an Excel workbook."""

    def pieces(self) -> Iterator[Cell]:
        """Every cell that shows something, sheet by sheet."""
        for sheet in self.sheets.values():
            for row, column, value, fixed in sheet.pieces():
                cell = Cell(self, sheet, row, column, value)
                cell.fixed = fixed
                yield cell

    @property
    def sheet_names(self) -> list[str]:
        """The names of the sheets with cells, in order."""
        return list(self.sheets)

    def read(self, at: str) -> list[list[Value]]:
        """What the cells hold, row by row: a sheet ("Data"), a range ("Data!A1:C9") or a cell.

        After a change the results of formulas are None, until a program has worked them out.
        """
        sheet, area = self._find(at)
        last = area.bottom if area else places.ROWS
        found = {(r, c): sheet.value(element)[0] for r, c, element in sheet.cells(last)}
        return grid(found, area, None)

    def formulas(self, at: str) -> list[list[str]]:
        """The formulas of the cells, row by row; an empty text where there is none."""
        sheet, area = self._find(at)
        if area is None:
            area = used(self.read(at), {(r, c): f for r, c, f in sheet.formulas(places.ROWS)})
        found = {(row, column): text for row, column, text in sheet.formulas(area.bottom)}
        return grid(found, area, "")

    def _find(self, at: str) -> tuple[Sheet, places.Area | None]:
        name, area = places.find(at, self.sheet_names)
        return self.sheets[name], area

    def write(self, at: str, rows: Sequence[Sequence[Value]]) -> None:
        """Fill cells, from the cell `at` to the right and down. The look of a cell stays.

        The saved results of all formulas go, so that every program works them out again.
        """
        sheet, area = self._find(at)
        if area is None:
            raise OfficeError(f"{at!r} is a whole sheet; say in which cell to begin, like {at}!A1")
        check(rows, area)
        refuse_hidden(rows, area, sheet.merged(), sheet.arrays())
        self.rename_columns(sheet, rows, area)
        lost = False
        for down, row in enumerate(rows):
            for right, value in enumerate(row):
                lost |= sheet.put(area.top + down, area.left + right, value)
        self.recalculate(lost_formula=lost)

    @property
    def waiting(self) -> int:
        """How many formulas have no result, after a change, until a program opens the file."""
        return 0 if self._results else sum(sheet.count() for sheet in self.sheets.values())

    def recalculate(self, *, lost_formula: bool) -> None:
        """Have the program work out every formula when it opens the file, and drop old results.

        The list of formulas is taken out when it may be wrong. Programs make a new one, but call a
        wrong one damage.
        """
        if self._results:
            for sheet in self.sheets.values():
                sheet.forget()
            self._results = False
        book = self.xml(self.main)
        settings = book.find(qn("x:calcPr"))
        if settings is None:
            settings = make("x:calcPr")
            later = {qn(f"x:{name}") for name in _AFTER_CALC}
            after = next((e for e in book if e.tag in later), None)
            if after is None:
                book.append(settings)
            else:
                after.addprevious(settings)
        settings.set("fullCalcOnLoad", "1")
        if lost_formula:
            self.links().drop("calcChain")

    def rename_columns(
        self, sheet: Sheet, rows: Sequence[Sequence[Value]], area: places.Area
    ) -> None:
        """Give the columns of tables the names that their headings get with these rows.

        A heading and its column have one name, and Excel insists on it.
        """
        changed: list[tuple[etree._Element, str]] = []
        for part in self.links(sheet.part.name).related("table"):
            table = self.xml(part)
            place = places.area(table.get("ref", "A1"))
            line = place.top - area.top
            if table.get("headerRowCount") == "0" or not 0 <= line < len(rows):
                continue
            columns = list(table.iter(qn("x:tableColumn")))
            names = [column.get("name", "") for column in columns]
            for number, before in enumerate(names):
                at = place.left + number - area.left
                if 0 <= at < len(rows[line]):
                    names[number] = self._heading(before, rows[line][at])
            changes = [(c, n) for c, n in zip(columns, names, strict=True) if c.get("name") != n]
            if changes and len({name.casefold() for name in names}) < len(names):
                raise OfficeError(f"two columns of the table {place.cells} would have one heading")
            changed += changes
        for column, name in changed:
            column.set("name", name)

    def _heading(self, before: str, value: Value) -> str:
        """The name of a table column whose heading gets this value."""
        if not isinstance(value, str) or not value or (value[0] == "=" and len(value) > 1):
            raise OfficeError(
                f"the heading {before!r} of a table must be a text, not {value!r}: Excel does not "
                "open the file otherwise"
            )
        name = value.removeprefix("'") if value.startswith("'=") else value
        name = name.replace("\n", "_x000a_")
        if before != name and self._mentions(before):
            raise OfficeError(
                f"formulas use the table column {before!r}, so its heading can only be changed in "
                "a program"
            )
        return name

    def _mentions(self, column: str) -> bool:
        """Whether a formula may use a table column with this name."""
        names = [*self.content, *(n for n in self.package.parts if n.startswith("xl/tables/"))]
        return any(f"[{column}]".encode() in self.package[name].output() for name in names)
