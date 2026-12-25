"""A Word document as a file: its stories and paragraphs, and the words of each.

Here runs are cut apart, and changes in the words are marked.
"""

from __future__ import annotations

import sys
from collections.abc import Iterator, Mapping
from copy import deepcopy
from itertools import groupby
from pathlib import PurePosixPath
from typing import ClassVar

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import now
from officeduo.formats.contract import Span
from officeduo.formats.ooxml import OoxmlFile
from officeduo.formats.ooxml.runs import (
    Held,
    RunText,
    narrowed,
    page_numbers,
    put_words,
    run_content,
    shown,
)
from officeduo.formats.xml import NAMES, make, qn

INSERTED, DELETED = qn("w:ins"), qn("w:del")
RUN, WORDS, LOOK = qn("w:r"), qn("w:t"), qn("w:rPr")
STRUCK = {WORDS: qn("w:delText"), qn("w:instrText"): qn("w:delInstrText")}
"""The tags of words and of field codes, and what they become in a deletion."""
TABLE, ROW, CELL = qn("w:tbl"), qn("w:tr"), qn("w:tc")

BOX = qn("w:txbxContent")
MATH = {qn("m:oMath"), qn("m:oMathPara")}
NOTES = {qn("w:footnoteReference"), qn("w:endnoteReference")}
PICTURES = {qn("w:drawing"), qn("w:pict"), qn("w:object")}
_NO_CONTENT = {
    LOOK,
    qn("w:commentReference"),
    qn("w:annotationRef"),
    qn("w:lastRenderedPageBreak"),
}


class Marks:
    """Makes the marks of tracked changes: one author, the real time, and ids that stay unique."""

    def __init__(self, author: str, first_id: int) -> None:
        """`first_id` is larger than every id that the document has."""
        self.author, self.date = author, now()
        self.first = self._next = first_id

    def new(self, name: str) -> etree._Element:
        """An empty mark: "w:ins", "w:del", "w:cellIns", ..."""
        number, self._next = self._next, self._next + 1
        return make(name, {"w:id": str(number), "w:author": self.author, "w:date": self.date})

    def owns(self, mark: etree._Element) -> bool:
        """Whether these marks include this one."""
        number = mark.get(qn("w:id"), "")
        return number.isdigit() and int(number) >= self.first

    def wrap(self, run: etree._Element, name: str) -> etree._Element:
        """Put a run inside a mark, where the run is. Deleted words get a tag of their own."""
        if name == "w:del":
            for kid in run:
                kid.tag = STRUCK.get(str(kid.tag), kid.tag)
        mark = self.new(name)
        if run.getparent() is not None:
            run.addprevious(mark)
        mark.append(run)
        return mark


class WordText(RunText):
    """The words of one paragraph, without deleted words, field codes and text boxes."""

    TEXT, RUN, LOOK = WORDS, RUN, LOOK
    SIGNS: ClassVar[dict[str, str]] = {
        qn("w:tab"): "\t",
        qn("w:ptab"): "\t",
        qn("w:br"): "\n",
        qn("w:cr"): "\n",
        qn("w:noBreakHyphen"): "-",
    }
    SKIP: ClassVar[frozenset[str]] = frozenset(
        qn(name)
        for name in ("w:del", "w:moveFrom", "w:txbxContent", "w:pPr", "w:rPr", "mc:Fallback")
    )

    def __init__(self, element: etree._Element, where: str, marks: Marks | None = None) -> None:
        """With `marks`, new words are written as tracked changes."""
        super().__init__(element, where)
        self.marks = marks

    def held(self) -> list[Held]:
        """The elements that show text, in order."""
        pages = page_numbers(self.element)
        return [i._replace(ends=pages.get(i.element, i.ends)) for i in super().held()]

    def _change(self, span: Span, *, behind: bool) -> None:
        """Put new words in, as a tracked change when the document is tracking."""
        if self.marks is None:
            self._write_one(span, behind=behind)
        else:
            self._mark(span, self.marks, behind=behind)

    def _put(self, element: etree._Element, words: str) -> None:
        """A tab and a line break are elements of their own."""
        run = element.getparent()
        if run is None or not set(words) & {"\t", "\n"}:
            put_words(element, words)
            return
        for item in run_content(words):
            element.addprevious(item)
        run.remove(element)

    def new_run(self, words: str, look: etree._Element | None) -> etree._Element:
        """A run with these words, and a copy of this look."""
        run = make("w:r")
        if look is not None:
            run.append(deepcopy(look))
        run.extend(run_content(words))
        return run

    def isolate(self, start: int, end: int) -> list[etree._Element]:
        """Cut runs so that whole runs hold the letters from start to end; gives these runs.

        They hold nothing else: a picture or the sign of a footnote gets a run of its own.
        """
        self._sort(start, end)
        self._split(end)
        self._split(start)
        runs: list[etree._Element] = []
        for item in self.held():
            run = self._run(item)
            inside = item.words and start <= item.start and item.end <= end
            if inside and run is not None and run not in runs:
                runs.append(run)
        return runs

    def _run(self, item: Held) -> etree._Element | None:
        """The run that shows this text."""
        return item.element.getparent()

    def _shows(self, tag: object) -> bool:
        """Whether an element of a run belongs to these words."""
        return tag == self.TEXT or tag in self.SIGNS

    def _sort(self, start: int, end: int) -> None:
        """Cut the runs that touch these letters between their words and anything else in them."""
        touched = [self._run(i) for i in self.held() if i.start <= end and start <= i.end]
        for run in dict.fromkeys(touched):
            if run is None or run.tag != RUN:
                continue
            kids = [kid for kid in run if kid.tag != LOOK]
            groups = [list(group) for _, group in groupby(kids, lambda kid: self._shows(kid.tag))]
            for group in reversed(groups[1:]):
                run.addnext(_twin(run, group))

    def _split(self, offset: int) -> None:
        """Make a run end at this letter. Both halves keep the look."""
        for item in self.held():
            if item.start <= offset < item.end:
                self._split_run(item, offset - item.start)
                return

    def _split_run(self, item: Held, inside: int) -> None:
        run = self._run(item)
        if run is None or run.tag != RUN:
            return
        place = run.index(item.element)
        if not inside and all(kid.tag == LOOK for kid in run[:place]):
            return  # the run begins here
        twin = _twin(run, run[place + (1 if inside else 0) :])
        if inside:
            rest = etree.Element(item.element.tag)
            put_words(item.element, item.words[:inside])
            put_words(rest, item.words[inside:])
            twin.insert(0 if twin.find(LOOK) is None else 1, rest)
        run.addnext(twin)

    def _beside(self, item: Held, *, behind: bool) -> etree._Element:
        """A run is cut, so that it ends with what the new run goes behind, or begins with it."""
        edge = super()._beside(item, behind=behind)
        run = edge.getparent()
        if run is None or run.tag != RUN:
            return edge
        kids = [kid for kid in run if kid.tag != LOOK]
        at = kids.index(edge)
        others = kids[at + 1 :] if behind else kids[:at]
        if others:
            (run.addnext if behind else run.addprevious)(_twin(run, others))
        return run

    def _mark(self, span: Span, marks: Marks, *, behind: bool) -> None:
        """Strike out what goes and insert what comes. Letters that stay the same are not marked."""
        start, end, came = narrowed(self.text, span)
        runs = self.isolate(start, end) if start < end else []
        if came:
            if runs:
                look, place, behind = runs[0].find(LOOK), runs[-1], True
            else:
                self._split(start)
                home, behind = self._home(self.held(), start, behind=behind or start > span.start)
                look, place = self._look(home.element), self._beside(home, behind=behind)
            self._insert(self.new_run(came, look), place, marks, behind=behind)
        for run in runs:
            parent = run.getparent()
            if parent is not None and parent.tag == INSERTED and marks.owns(parent):
                parent.remove(run)  # it came in a moment ago, so there is nothing to strike out
                if not len(parent):
                    _drop(parent)
            else:
                marks.wrap(run, "w:del")

    def _insert(
        self, fresh: etree._Element, place: etree._Element, marks: Marks, *, behind: bool
    ) -> None:
        """Insert a new run behind another one or in front of it."""
        mark, around = marks.wrap(fresh, "w:ins"), place.getparent()
        if not behind and around is not None and around.tag == INSERTED:
            first = place.getprevious()
            place, behind = (around, False) if first is None else (first, True)
        if behind:
            _out_of_insertion(place, marks).addnext(mark)
        else:
            place.addprevious(mark)

    def around(self, at: int) -> tuple[etree._Element | None, etree._Element | None]:
        """The run that ends at this letter, and the one that begins there."""
        self._sort(at, at)
        self._split(at)
        before = after = None
        for item in self.held():
            if item.words and item.end <= at:
                before = self._run(item)
            elif item.words and after is None:
                after = self._run(item)
        return before, after


def _twin(run: etree._Element, content: list[etree._Element]) -> etree._Element:
    """A run that looks like this one, and takes this content out of it."""
    twin = etree.Element(run.tag, dict(run.attrib))
    look = run.find(LOOK)
    if look is not None:
        twin.append(deepcopy(look))
    twin.extend(content)
    return twin


_FIRST_SIGN = 0xF0000  # from here on Unicode leaves the letters to everybody's own use


class Signs:
    """Gives everything in a run that is no text a letter: the same thing, the same letter."""

    def __init__(self, pictures: Mapping[etree._Element, object] | None = None) -> None:
        """`pictures`: for two files, which number their parts anew, what each picture shows."""
        self.pictures = pictures
        self.known: dict[object, str] = {}

    def __call__(self, thing: etree._Element) -> str:
        """The letter for this thing."""
        boxes = sum(1 for _ in thing.iter(BOX))
        shows = [self.pictures.get(e) for e in thing.iter()] if self.pictures else []
        key: object = (thing.tag, boxes, *filter(None, shows))
        if self.pictures is None or not points(thing):
            copy = deepcopy(thing)
            copy.tail = None
            for inside in list(copy.iter(BOX, qn("wp:docPr"), qn("pic:cNvPr"))):
                inside.clear()  # text boxes are compared as stories, and names are no content
            key = etree.tostring(copy, method="c14n", exclusive=True)
        return self.known.setdefault(key, chr(_FIRST_SIGN + len(self.known)))


def points(thing: etree._Element) -> bool:
    """Whether a thing points to another part of its document, as a picture or a note does."""
    links, all_in_it = "{" + NAMES["r"] + "}", thing.iter(etree.Element)
    return any(e.tag in NOTES or any(n.startswith(links) for n in e.attrib) for e in all_in_it)


class FullText(WordText):
    """The words of a paragraph, and a letter for everything else that its runs show."""

    def __init__(self, element: etree._Element, signs: Signs) -> None:
        super().__init__(element, "")
        self.signs = signs

    def _walk(self, element: etree._Element) -> Iterator[tuple[etree._Element, str]]:
        for child in element.iterchildren(etree.Element):
            if child.tag == self.TEXT:
                yield child, child.text or ""
            elif child.tag in self.SIGNS:
                yield child, self.SIGNS[str(child.tag)]
            elif child.tag in MATH or (element.tag == RUN and child.tag not in _NO_CONTENT):
                yield child, self.signs(child)
            elif child.tag not in self.SKIP:
                yield from self._walk(child)

    def _run(self, item: Held) -> etree._Element | None:
        """An equation stands beside the runs, and is marked like one."""
        return item.element if item.element.tag in MATH else super()._run(item)

    def _shows(self, tag: object) -> bool:
        return tag not in _NO_CONTENT

    def cuts(self, start: int, end: int) -> bool:
        """Whether a field begins or ends between two letters, but not both."""
        inside = (i.element for i in self.held() if start <= i.start and i.end <= end)
        kinds = [k for e in inside if (k := e.get(qn("w:fldCharType"))) in ("begin", "end")]
        return kinds[:1] == ["end"] or kinds.count("begin") != kinds.count("end")

    def boxes(self, start: int = 0, end: int = sys.maxsize) -> list[etree._Element]:
        """The texts of the text boxes between two letters."""
        things = [i.element for i in self.held() if start <= i.start and i.end <= end]
        return [
            box
            for thing in things
            for box in thing.iter(BOX)
            if next(box.iterancestors(BOX), None) not in set(thing.iter(BOX))
        ]


def _drop(element: etree._Element) -> None:
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _out_of_insertion(run: etree._Element, marks: Marks) -> etree._Element:
    """What a new insertion goes behind. They cannot be nested: one around it is cut here."""
    around = run.getparent()
    if around is None or around.tag != INSERTED:
        return run
    later = list(run.itersiblings())
    if later:
        rest = marks.new("w:ins")
        for name, value in around.attrib.items():
            if name != qn("w:id"):
                rest.set(name, value)
        rest.extend(later)
        around.addnext(rest)
        if not marks.owns(around):  # an id of ours would make somebody else's insertion ours
            rest.set(qn("w:id"), around.get(qn("w:id"), "0"))
    return around


PARAGRAPH, BODY = qn("w:p"), qn("w:body")
_STORIES = ("footnotes", "endnotes", "header", "footer")


class WordFile(OoxmlFile):
    """The base of every part of `Docx`."""

    folder, kind = "word", "text"
    marks: Marks | None = None
    """What tracked changes are made with, while the document is tracking."""

    @property
    def body(self) -> etree._Element:
        """The element that holds the main text."""
        body = self.xml(self.main).find(BODY)
        if body is None:
            raise OfficeError(f"{self.path.name} has no text part that can be read")
        return body

    @property
    def content(self) -> list[str]:
        """The main text, then notes, headers and footers."""
        links = self.links()
        return [self.main, *(name for kind in _STORIES for name in links.related(kind))]

    def numbered(self, part: str | None = None) -> Iterator[tuple[str, etree._Element]]:
        """The paragraphs of a part and their places: "paragraph 3", "header1 paragraph 1"."""
        root = self.body if part in (None, self.main) else self.xml(part or "")
        label = "" if part in (None, self.main) else f"{PurePosixPath(part or '').stem} "
        for number, element in enumerate(paragraphs(root), 1):
            yield f"{label}paragraph {number}", element

    def pieces(self) -> Iterator[WordText]:
        """Every paragraph: the main text with tables and text boxes, notes, headers, footers."""
        for part in self.content:
            for where, element in self.numbered(part):
                yield WordText(element, where, self.marks)


def paragraphs(root: etree._Element) -> list[etree._Element]:
    """The paragraphs under an element. The copy of a text box for old programs is left out."""
    return shown(root, PARAGRAPH)
