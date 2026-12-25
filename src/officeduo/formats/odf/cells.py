"""LibreOffice spreadsheets.

Rows and cells that are the same are stored once, with a count. The count is only split when one of
them is changed.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator, Sequence
from copy import deepcopy
from typing import BinaryIO, NamedTuple, TypeVar

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Cells, Value, signed
from officeduo.formats.contract import Found, Piece, Span
from officeduo.formats.odf.comments import OdfComments
from officeduo.formats.odf.file import fill, words_in
from officeduo.formats.odf.words import HEADING, NOTE, PARAGRAPH, OdfText
from officeduo.formats.values import check, grid, refuse_hidden, reread, used
from officeduo.formats.xml import make, qn

T = TypeVar("T")
TABLE, ROW = qn("table:table"), qn("table:table-row")
_CELLS = (qn("table:table-cell"), qn("table:covered-table-cell"))
_FORMULA, _TYPE = qn("table:formula"), "value-type"
_KIND, _WAYS = qn(f"office:{_TYPE}"), ("rows", "columns")
_ROWS, _COLUMNS = qn("table:number-rows-repeated"), qn("table:number-columns-repeated")
_VALUES = ("value", "boolean-value", "date-value", "time-value", "string-value", "currency")


class Stored(NamedTuple):
    """A run of cells that are the same: the first one, and how many rows and columns there are."""

    row: int
    column: int
    down: int
    right: int
    element: etree._Element


class OdsCell:
    """The words that one cell shows."""

    def __init__(
        self, file: Ods, table: etree._Element, row: int, column: int, value: Value
    ) -> None:
        """`fixed` is set by the one who knows: a number, a date, or a formula's result."""
        self._file, self._table, self.row, self.column = file, table, row, column
        self.fixed = False
        self.text = str(value).upper() if isinstance(value, bool) else str(value)

    @property
    def where(self) -> str:
        """The place: "Data!B2"."""
        return f"{self._table.get(qn('table:name'))}!{places.address(self.row, self.column)}"

    def write(self, spans: Sequence[Span]) -> int:
        """Put new words in. They stay words, also when they read like a number or a formula."""
        if self.fixed:
            return 0
        cell = _element(self._table, self.row, self.column)
        cell.attrib.pop(qn("office:string-value"), None)
        lines = [OdfText(p, self.where) for p in cell.iterchildren(PARAGRAPH, HEADING)]
        for start, end, text in reversed(spans):
            first = self.text.count("\n", 0, start)
            begin = self.text.rfind("\n", 0, start) + 1
            if "\n" in self.text[start:end]:  # lines that become one take one look
                new = self.text[:start] + text + self.text[end:]
                fill(cell, new)
                self.text = new
                lines = [OdfText(p, self.where) for p in cell.iterchildren(PARAGRAPH)]
            else:
                lines[first].write([Span(start - begin, end - begin, text)])
        self._file.forget()
        return len(spans)


class Ods(OdfComments, Cells):
    """A LibreOffice spreadsheet, or a template of one."""

    endings = (".ods", ".ots")
    kind = "spreadsheet"

    def load(self, file: BinaryIO) -> None:
        """Read the package."""
        super().load(file)
        self._results = True  # as long as nothing was written, they are right

    @property
    def sheet_tables(self) -> dict[str, etree._Element]:
        """The elements of the sheets by name, in order."""
        return {table.get(qn("table:name"), ""): table for table in self.body.iterchildren(TABLE)}

    @property
    def sheet_names(self) -> list[str]:
        """The names of the sheets, in order."""
        return list(self.sheet_tables)

    def pieces(self) -> Iterator[Piece]:
        """Every cell that shows something, sheet by sheet."""
        for table in self.sheet_tables.values():
            arrays = _blocks(table, "matrix-")
            held = [(run, _value(run.element), _fixed(run.element)) for run in _stored(table)]
            for run, value, fixed in held:
                if value is None or value == "":
                    continue
                for row in range(run.row, run.row + run.down):
                    for column in range(run.column, run.column + run.right):
                        cell = OdsCell(self, table, row, column, value)
                        cell.fixed = fixed or any(a.holds(row, column) for a in arrays)
                        yield cell

    def where(self, element: etree._Element) -> str:
        """The cell that something is in, or its sheet."""
        table = next(element.iterancestors(TABLE), None)
        if table is None:
            return ""
        inside, name = {element, *element.iterancestors()}, table.get(qn("table:name"), "")
        for run in _stored(table):
            if run.element in inside:
                return f"{name}!{places.address(run.row, run.column)}"
        return name

    # comments

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on a cell: "Data!B2", or what `search` found."""
        name, area = places.find(at if isinstance(at, str) else at.where, self.sheet_names)
        if area is None or (area.top, area.left) != (area.bottom, area.right):
            raise OfficeError(f"{at!r} is not one cell")
        refuse_hidden([[text]], area, _blocks(self.sheet_tables[name]))
        note, cell = (
            self.new(text, signed(author)),
            _element(self.sheet_tables[name], area.top, area.left),
        )
        if cell.find(NOTE) is not None:
            where = f"{name}!{places.address(area.top, area.left)}"
            raise OfficeError(f"{where} already has a comment, and a cell can have only one")
        cell.insert(0, note)

    # cells

    def read(self, at: str) -> list[list[Value]]:
        """What the cells hold, row by row. A date is its text: "2026-01-31".

        After a change the results of formulas are None, until a program has worked them out.
        """
        name, area = places.find(at, self.sheet_names)
        return grid(_spread(self.sheet_tables[name], area, _value), area, None)

    def formulas(self, at: str) -> list[list[str]]:
        """The formulas of the cells, row by row; an empty text where there is none."""
        name, area = places.find(at, self.sheet_names)

        def formula(cell: etree._Element) -> str | None:
            text = cell.get(_FORMULA)
            return typed(text) if text else None

        found = _spread(self.sheet_tables[name], area, formula)
        return grid(found, area or used(self.read(at), found), "")

    def write(self, at: str, rows: Sequence[Sequence[Value]]) -> None:
        """Fill cells, from the cell `at` to the right and down. The look of a cell stays.

        The saved results of all formulas go, so that every program works them out again.
        """
        name, area = places.find(at, self.sheet_names)
        if area is None:
            raise OfficeError(f"{at!r} is a whole sheet; say in which cell to begin, like {at}!A1")
        check(rows, area)
        table = self.sheet_tables[name]
        refuse_hidden(rows, area, _blocks(table), _blocks(table, "matrix-"))
        for down, row in enumerate(rows):
            for right, value in enumerate(row):
                _put(_element(table, area.top + down, area.left + right), value)
        self.forget()

    @property
    def waiting(self) -> int:
        """How many formulas have no result, after a change, until a program opens the file."""
        if self._results:
            return 0
        held = [run for table in self.sheet_tables.values() for run in _stored(table)]
        return sum(run.down * run.right for run in held if run.element.get(_FORMULA))

    def forget(self) -> None:
        """Take out the saved results of the formulas, which LibreOffice would show again."""
        if not self._results:
            return
        self._results = False
        for cell in self.body.iter(*_CELLS):
            if cell.get(_FORMULA) is not None:
                _empty(cell)
        for table in self.sheet_tables.values():
            for block in _blocks(table, "matrix-"):
                for row in range(block.top, block.bottom + 1):
                    for column in range(block.left, block.right + 1):
                        _empty(_element(table, row, column))


def _blocks(table: etree._Element, kind: str = "") -> list[places.Area]:
    """The cells of a sheet that show as one, or, with "matrix-", that one formula fills."""
    found = []
    for row, column, _, _, cell in _stored(table):
        high, wide = (int(cell.get(qn(f"table:number-{kind}{n}-spanned"), "1")) for n in _WAYS)
        if high * wide > 1:
            found.append(places.Area("", row, column, row + high - 1, column + wide - 1))
    return found


def _fixed(cell: etree._Element) -> bool:
    """Whether a cell holds something else than words: a number, a date, a formula's result."""
    return cell.get(_FORMULA) is not None or cell.get(_KIND) not in (None, "string")


def _stored(table: etree._Element) -> Iterator[Stored]:
    """The cells of a sheet as the file has them."""
    row = 1
    for line in table.iter(ROW):
        down, column = int(line.get(_ROWS, "1")), 1
        for cell in line.iterchildren(*_CELLS):
            right = int(cell.get(_COLUMNS, "1"))
            yield Stored(row, column, down, right, cell)
            column += right
        row += down


def _spread(
    table: etree._Element, area: places.Area | None, what: Callable[[etree._Element], T | None]
) -> dict[tuple[int, int], T]:
    """What each cell with something in it has, by its place."""
    bottom, right = (area.bottom, area.right) if area else (places.ROWS, places.COLUMNS)
    found = {}
    for run in _stored(table):
        if run.row > bottom:
            break
        value = what(run.element)
        if value is not None and value != "":
            for row in range(run.row, min(run.row + run.down, bottom + 1)):
                for column in range(run.column, min(run.column + run.right, right + 1)):
                    found[row, column] = value
    return found


def _value(cell: etree._Element) -> Value:
    """What a cell holds."""
    kind = cell.get(qn(f"office:{_TYPE}"))
    if kind in ("float", "percentage", "currency"):
        return reread(cell.get(qn("office:value"), "0"))
    if kind == "boolean":
        return cell.get(qn("office:boolean-value")) == "true"
    if kind in ("date", "time"):
        return cell.get(qn(f"office:{kind}-value"))
    return words_in(cell) or None


def _empty(cell: etree._Element) -> None:
    """Take the value out of a cell, but not its formula, its look or its comment."""
    for name in list(cell.attrib):
        if etree.QName(name).localname in (_TYPE, *_VALUES):
            del cell.attrib[name]
    for paragraph in list(cell.iterchildren(PARAGRAPH)):
        cell.remove(paragraph)


def _put(cell: etree._Element, value: Value) -> None:
    """Give a cell a value."""
    _empty(cell)
    cell.attrib.pop(_FORMULA, None)
    if value is None:
        return
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        cell.set(_FORMULA, stored(value))
        return
    if isinstance(value, str):
        cell.set(qn(f"office:{_TYPE}"), "string")
        fill(cell, value.removeprefix("'") if value.startswith("'=") else value)
        return
    yes_or_no = isinstance(value, bool)
    text = str(value).lower() if yes_or_no else repr(value)
    cell.set(qn(f"office:{_TYPE}"), "boolean" if yes_or_no else "float")
    cell.set(qn("office:boolean-value" if yes_or_no else "office:value"), text)
    fill(cell, text.upper())


def _element(table: etree._Element, row: int, column: int) -> etree._Element:
    """The element of one cell. A run that it is in is split, and what is missing is made."""
    line = _own(table, list(table.iter(ROW)), row, _ROWS, "table:table-row")
    return _own(line, list(line.iterchildren(*_CELLS)), column, _COLUMNS, "table:table-cell")


def _own(
    holder: etree._Element, members: list[etree._Element], number: int, count: str, name: str
) -> etree._Element:
    """The row or the cell with this number, counted from 1, as an element of its own."""
    at = 0
    for member in members:
        times = int(member.get(count, "1"))
        if at + times >= number:
            for behind, many in ((False, number - at - 1), (True, at + times - number)):
                if many:
                    twin = deepcopy(member)
                    twin.tail = None
                    _repeat(twin, count, many)
                    (member.addnext if behind else member.addprevious)(twin)
            _repeat(member, count, 1)
            return member
        at += times
    made = make(name)
    if members:
        members[-1].addnext(made)
    else:
        holder.append(made)
    if number - at > 1:
        gap = make(name)
        if count == _ROWS:
            gap.append(make("table:table-cell"))  # a row must have a cell
        _repeat(gap, count, number - at - 1)
        made.addprevious(gap)
    return made


def _repeat(element: etree._Element, count: str, times: int) -> None:
    if times > 1:
        element.set(count, str(times))
    else:
        element.attrib.pop(count, None)


_CELL = r"\$?[1-9]\d*(?=:)|(?<=:)\$?[1-9]\d*|"
_CELL += r"\$?[A-Za-z]{1,3}\$?[1-9]\d*|\$?[A-Za-z]{1,3}(?=:)|(?<=:)\$?[A-Za-z]{1,3}"
_TYPED = re.compile(
    rf"""(?P<text>"(?:[^"]|"")*")
    | (?P<name>[A-Za-z_\\][\w.]*\()                     # a function
    | (?:(?P<sheet>'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?
      (?P<first>{_CELL})(?::(?P<last>{_CELL}))?(?![\w(!])
    | (?P<word>\w[\w.]*)
    | (?P<sign>[,;{{}}])""",
    re.VERBOSE,
)
_STORED = re.compile(
    r"""(?P<text>"(?:[^"]|"")*")
    | \[(?P<range>(?:'(?:[^']|'')*'|[^\]'])*)\]
    | (?P<sign>[;|{}])""",
    re.VERBOSE,
)
_SIDE = re.compile(r"(?:\$?(?P<sheet>'(?:[^']|'')+'|[^.'\s]+))?\.(?P<cell>.+)")


def stored(formula: str) -> str:
    """A formula as OpenDocument writes it: "=A1+1" is "of:=[.A1]+1"."""
    depth = 0

    def put(match: re.Match[str]) -> str:
        nonlocal depth
        if match["first"]:
            sheet = f"${match['sheet']}" if match["sheet"] else ""
            last = f":.{match['last']}" if match["last"] else ""
            return f"[{sheet}.{match['first']}{last}]"
        if match["sign"]:
            depth += {"{": 1, "}": -1}.get(match["sign"], 0)
            return {",": ";", ";": "|" if depth else ";"}.get(match["sign"], match["sign"])
        return match.group()

    return "of:" + _TYPED.sub(put, formula)


def typed(formula: str) -> str:
    """A formula as people type it: "of:=[.A1]+1" is "=A1+1"."""
    depth = 0

    def put(match: re.Match[str]) -> str:
        nonlocal depth
        if match["range"] is not None:
            return _range(match["range"])
        if match["sign"]:
            depth += {"{": 1, "}": -1}.get(match["sign"], 0)
            return {";": ",", "|": ";"}.get(match["sign"], match["sign"])
        return match.group()

    return "=" + _STORED.sub(put, formula.partition("=")[2])


def _range(text: str) -> str:
    """A range between square brackets: "$Data.B2:.B9" is "Data!B2:B9"."""
    sides = re.split(r":(?=\$?(?:'(?:[^']|'')+'|[^.'\s:]+)?\.)", text)
    made, sheet = [], ""
    for side in sides:
        match = _SIDE.fullmatch(side)
        if match is None:
            return text
        sheet = sheet or match["sheet"] or ""
        made.append(match["cell"])
    return (f"{sheet}!" if sheet else "") + ":".join(made)
