"""The sheets of a workbook, as the file stores them.

A sheet can have a million cells. It is read as a stream, row by row, until somebody changes it or
asks for its XML. Only then its tree is built.
"""

from __future__ import annotations

import re
from collections.abc import Iterator
from string import digits
from typing import NamedTuple

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats import xml
from officeduo.formats.abilities import Value
from officeduo.formats.ooxml.runs import RunText, put_words
from officeduo.formats.package import Part
from officeduo.formats.values import reread
from officeduo.formats.xml import make, qn

ROW, CELL, VALUE = qn("x:row"), qn("x:c"), qn("x:v")
FORMULA, INLINE, WORDS = qn("x:f"), qn("x:is"), qn("x:t")

_BLOCKS = {"array", "dataTable"}
"""The kinds of formulas that fill more cells than their own."""
_TEXTS = {"s", "str", "inlineStr"}
_HAS_FORMULA = re.compile(rb"<(\w+:)?f[\s/>]")


class CellText(RunText):
    """The words of a cell, which may have several looks."""

    TEXT, RUN, LOOK = WORDS, qn("x:r"), qn("x:rPr")
    SKIP = frozenset({qn("x:rPh"), qn("x:rPr"), qn("x:phoneticPr")})  # rPh says how to pronounce it

    def new_run(self, words: str, look: etree._Element | None) -> etree._Element:
        """A cell needs no new runs: a line break is a letter like others."""
        raise NotImplementedError


class Stored(NamedTuple):
    """A cell as the file has it. The element is only good until the next one is asked for."""

    row: int
    column: int
    element: etree._Element


class Sheet:
    """One sheet and its part."""

    def __init__(self, name: str, part: Part, strings: Strings) -> None:
        """`strings` are the texts that the sheets share."""
        self.name, self.part, self.strings = name, part, strings
        self._rows: dict[int, etree._Element] = {}

    # reading

    def cells(self, last_row: int = places.ROWS) -> Iterator[Stored]:
        """The cells that are stored, row by row. A place that is not written is the next one."""
        number = 0
        for row in self._stored_rows():
            number = int(row.get("r") or number + 1)
            if number > last_row:
                return
            column = 0
            for cell in row:
                if cell.tag == CELL:
                    at = cell.get("r")
                    column = places.column_of(at.rstrip(digits)) if at else column + 1
                    yield Stored(number, column, cell)

    def _stored_rows(self) -> Iterator[etree._Element]:
        if self.part.parsed:
            return self.part.root.iter(ROW)
        return xml.stream(self.part.data, self.part.name, ROW)

    def pieces(self) -> Iterator[tuple[int, int, Value, bool]]:
        """Row, column and value of the cells that show something, and whether it is no text."""
        blocks = []
        for row, column, cell in self.cells():
            value, formula = self.value(cell)
            if formula is not None and formula.get("t") in _BLOCKS:
                blocks.append(places.area(formula.get("ref", "A1")))
            if value is not None and value != "":
                fixed = formula is not None or cell.get("t") not in _TEXTS
                yield row, column, value, fixed or any(b.holds(row, column) for b in blocks)

    def value(self, cell: etree._Element) -> tuple[Value, etree._Element | None]:
        """What a cell holds, and the formula that works it out."""
        kind, text, formula = cell.get("t", "n"), None, None
        for child in cell:  # one walk: a million cells take twice as long with two
            if child.tag == VALUE:
                text = child.text
            elif child.tag == FORMULA:
                formula = child
            elif child.tag == INLINE:
                return CellText(child, "").text, formula
        if text is None:
            return None, formula
        if kind == "s":
            return self.strings[int(text)], formula
        if kind == "b":
            return text == "1", formula
        return (reread(text) if kind == "n" else text), formula

    def formulas(self, last_row: int) -> Iterator[tuple[int, int, str]]:
        """Row, column and formula of the cells that have one. A shared one is moved to its cell."""
        shared: dict[str, tuple[int, int, str]] = {}
        for row, column, cell in self.cells(last_row):
            element = cell.find(FORMULA)
            if element is None:
                continue
            text, key = element.text or "", element.get("si", "")
            if element.get("t") == "shared":
                if text:
                    shared[key] = row, column, text
                elif key in shared:
                    first_row, first_column, first = shared[key]
                    text = moved(first, row - first_row, column - first_column)
            if text:
                yield row, column, f"={text}"

    def count(self) -> int:
        """How many cells have a formula."""
        return sum(cell.find(FORMULA) is not None for _, _, cell in self.cells())

    def merged(self) -> list[places.Area]:
        """The cells that show as one."""
        return [places.area(e.get("ref", "A1")) for e in self.part.root.iter(qn("x:mergeCell"))]

    def arrays(self) -> list[places.Area]:
        """The cells that one formula fills together."""
        formulas = (cell.find(FORMULA) for _, _, cell in self.cells())
        found = [f.get("ref", "") for f in formulas if f is not None and f.get("t") in _BLOCKS]
        return [places.area(ref) for ref in found if ":" in ref]

    # writing

    def forget(self) -> None:
        """Take out the saved results of the formulas, which LibreOffice would show again."""
        if not self.part.parsed and not _HAS_FORMULA.search(self.part.data):
            return
        blocks = self.arrays() if self.part.root is not None else []
        for row, column, cell in self.cells():
            if cell.find(FORMULA) is not None or any(b.holds(row, column) for b in blocks):
                cell.attrib.pop("t", None)
                for result in cell.findall(VALUE):
                    cell.remove(result)

    def put(self, row: int, column: int, value: Value) -> bool:
        """Give a cell a value and keep its look; gives whether a formula came or went."""
        cell = self.element(row, column)
        had = cell.find(FORMULA) is not None
        self._free(cell)
        for child in list(cell):
            cell.remove(child)
        cell.attrib.pop("t", None)
        if isinstance(value, str) and value.startswith("=") and len(value) > 1:
            cell.append(make("x:f", text=value[1:]))
            return True
        if isinstance(value, str):
            cell.set("t", "inlineStr")
            words = etree.SubElement(etree.SubElement(cell, INLINE), WORDS)
            put_words(words, value.removeprefix("'") if value.startswith("'=") else value)
        elif value is not None:
            if isinstance(value, bool):
                cell.set("t", "b")
            cell.append(make("x:v", text=repr(value + 0)))
        return had

    def words(self, row: int, column: int) -> CellText | None:
        """The words of a text cell, for changing. A shared text becomes the cell's own first."""
        cell = self.element(row, column)
        if cell.get("t") == "s":
            shared = self.strings.copy(int(cell.findtext(VALUE) or 0))
            for child in list(cell):
                cell.remove(child)
            cell.set("t", "inlineStr")
            cell.append(shared)
        inline = cell.find(INLINE)
        where = f"{self.name}!{places.address(row, column)}"
        return None if inline is None else CellText(inline, where)

    def element(self, row: int, column: int) -> etree._Element:
        """The element of a cell, made in its place when there is none."""
        line = self._rows.get(row)
        if line is None or line.getparent() is None:
            self._rows = self._numbered()
            line = self._rows.get(row)
        if line is None:
            line = self._new_row(row)
        column_before = 0
        for cell in line.iterchildren(CELL):
            at = cell.get("r")
            here = places.column_of(at.rstrip(digits)) if at else column_before + 1
            if here == column:
                return cell
            if here > column:
                break
            column_before = here
        else:
            cell = None
        made = make("x:c", {"r": places.address(row, column)})
        line.attrib.pop("spans", None)  # a hint that is wrong now
        if cell is None:
            line.append(made)
        else:
            cell.addprevious(made)
        return made

    def _numbered(self) -> dict[int, etree._Element]:
        rows, number = {}, 0
        for line in self.part.root.iter(ROW):
            number = int(line.get("r") or number + 1)
            rows[number] = line
        return rows

    def _new_row(self, row: int) -> etree._Element:
        made = make("x:row", {"r": str(row)})
        later = min((n for n in self._rows if n > row), default=None)
        if later is not None:
            self._rows[later].addprevious(made)
        else:
            data = self.part.root.find(qn("x:sheetData"))
            if data is None:
                raise OfficeError(f"the sheet {self.name!r} has no cells")
            data.append(made)
        size = self.part.root.find(qn("x:dimension"))
        if size is not None:
            self.part.root.remove(size)  # it may be too small now; programs work it out
        self._rows[row] = made
        return made

    def _free(self, cell: etree._Element) -> None:
        """Before a formula goes: give the cells that share it their own copy."""
        formula = cell.find(FORMULA)
        if formula is None:
            return
        if formula.get("t") == "shared" and formula.text:
            key = formula.get("si")
            texts = {(row, column): text for row, column, text in self.formulas(places.ROWS)}
            for row, column, other in list(self.cells()):
                element = other.find(FORMULA)
                if element is not None and element.get("si") == key:
                    element.text = texts[row, column][1:]
                    for name in ("t", "si", "ref"):
                        element.attrib.pop(name, None)


class Strings:
    """The texts that the cells of all sheets share."""

    def __init__(self, part: Part | None) -> None:
        """Nothing is read before the first text is asked for."""
        self._part = part
        self._texts: list[str] | None = None

    def __getitem__(self, number: int) -> str:
        """Give a text by its number."""
        if self._texts is None:
            self._texts = [_plain(item) for item in self._items()]
        try:
            return self._texts[number]
        except IndexError:
            raise OfficeError(
                f"a cell points at the shared text {number}, which is not there"
            ) from None

    def _items(self) -> list[etree._Element]:
        return [] if self._part is None else self._part.root.findall(qn("x:si"))

    def copy(self, number: int) -> etree._Element:
        """A text with its looks, as an element that a cell can have for itself."""
        made = etree.Element(INLINE)
        source = etree.fromstring(etree.tostring(self._items()[number]))
        made.extend(list(source))
        return made


def _plain(item: etree._Element) -> str:
    if len(item) == 1 and item[0].tag == WORDS:
        return item[0].text or ""
    return CellText(item, "").text


_TOKEN = re.compile(
    r"""(?P<skip>"(?:[^"]|"")*"|'(?:[^']|'')*'!?|\[[^\[\]]*\])   # texts, sheet names, table columns
    | (?P<rows>\$?[1-9]\d*:\$?[1-9]\d*(?![\w(]))
    | (?P<name>[A-Za-z_\\][\w.]*(?:\(|!)|\d[\w.]*|[A-Za-z_\\][\w.]*[_.][\w.]*)  # functions, numbers
    | (?P<columns>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w(]))
    | (?P<cell>\$?[A-Za-z]{1,3}\$?[1-9]\d*(?![\w(]))
    | (?P<word>\w+)""",
    re.VERBOSE,
)


def moved(formula: str, down: int, right: int) -> str:
    """A formula as it reads that many cells further: moved("A1*$B$1", 1, 0) is "A2*$B$1"."""

    def shift(match: re.Match[str]) -> str:
        if match["cell"]:
            return _cell(match["cell"], down, right)
        if match["columns"]:
            return ":".join(_column(side, right) for side in match["columns"].split(":"))
        if match["rows"]:
            return ":".join(_row(side, down) for side in match["rows"].split(":"))
        return match.group()

    return _TOKEN.sub(shift, formula)


def _column(text: str, right: int) -> str:
    return text if text[0] == "$" else places.letters(places.column_of(text) + right)


def _row(text: str, down: int) -> str:
    return text if text[0] == "$" else str(int(text) + down)


def _cell(text: str, down: int, right: int) -> str:
    match = re.fullmatch(r"(\$?[A-Za-z]+)(\$?)(\d+)", text)
    if match is None:
        return text
    return _column(match[1], right) + _row(match[2] + match[3], down)
