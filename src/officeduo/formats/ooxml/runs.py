"""Words that are split over runs, the stretches of text that share one look."""

from __future__ import annotations

import re
import warnings
from abc import ABC, abstractmethod
from collections.abc import Iterable, Iterator, Sequence
from copy import copy, deepcopy
from difflib import SequenceMatcher
from itertools import accumulate
from typing import ClassVar, NamedTuple, Self

from lxml import etree

from officeduo.errors import CopyWarning, OfficeError
from officeduo.formats.contract import Span
from officeduo.formats.xml import SPACE, fit, make, qn

Place = tuple[int, int]
NEW_WAY, OLD_WAY = qn("mc:Choice"), qn("mc:Fallback")
"""Office stores some things twice: as they are, and again for programs that do not know them."""


def shown(root: etree._Element, tag: str) -> list[etree._Element]:
    """The elements with this tag under another one, without those in a copy for old programs."""
    around = {root, *root.iterancestors()}
    copies = ((element, next(element.iterancestors(OLD_WAY), None)) for element in root.iter(tag))
    return [element for element, copy in copies if copy is None or copy in around]


class Held(NamedTuple):
    """An element that shows some text, and where that text begins in the whole."""

    element: etree._Element
    words: str
    start: int
    ends: tuple[etree._Element, etree._Element] | None = None
    """The first and the last element of a sign or a page number: new words go beside these."""

    @property
    def end(self) -> int:
        """Where its text ends in the whole."""
        return self.start + len(self.words)


class Stay(NamedTuple):
    """A sign or a page number that a change should leave where it is."""

    start: int
    end: int
    words: str
    always: bool
    """A page number: programs work it out, so nobody can change it."""


class Part(NamedTuple):
    """A piece of a change. It stands `behind` the letter before it, not in front of the next."""

    span: Span
    behind: bool


def parts(span: Span, held: Iterable[Stay]) -> list[Part] | None:
    """A change without the signs in it that stay; None when a page number cannot stay.

    A page break is more than the "\n" it reads as, so it is not made anew.
    """
    stays = [stay for stay in held if stay.start < span.end and span.start < stay.end]
    if any(stay.start < span.start or span.end < stay.end for stay in stays):
        return None  # nobody can go into a page number
    found, start, new, behind = [], span.start, span.new, False
    for number, stay in enumerate(stays):
        at = _place(new, stay, [later.words for later in stays[number + 1 :]], stay.start - start)
        if at is not None:
            found.append(Part(Span(start, stay.start, new[:at]), behind))
            start, new, behind = stay.end, new[at + len(stay.words) :], True
        elif stay.always:
            return None
    found.append(Part(Span(start, span.end, new), behind))
    return [part for part in found if part.span.new or part.span.start < part.span.end]


def _place(new: str, stay: Stay, later: list[str], before: int) -> int | None:
    """Where a sign is in the new words: where the later ones fit too, and as far in as it was."""
    places = [at for at in range(len(new)) if new.startswith(stay.words, at)]

    def fits(at: int) -> bool:
        at += len(stay.words)
        for words in later:
            at = new.find(words, at) + len(words)
            if at < len(words):
                return False
        return True

    fitting = [at for at in places if fits(at)] or places
    return min(fitting, key=lambda at: abs(at - before), default=None)


class RunText(ABC):
    """The words of a paragraph, a cell or a shape. A subclass says which elements hold them."""

    TEXT: ClassVar[str]
    RUN: ClassVar[str]
    LOOK: ClassVar[str]
    """The tag of the element in a run that says how it looks."""
    SIGNS: ClassVar[dict[str, str]] = {}
    """Elements that stand for one character."""
    SKIP: ClassVar[frozenset[str]] = frozenset()
    """Elements whose text is not part of these words."""

    def __init__(self, element: etree._Element, where: str) -> None:
        """`where` is the place, for people."""
        self.element, self.where = element, where

    def held(self) -> list[Held]:
        """The elements that show text, in order."""
        found, at = [], 0
        for element, words in self._walk(self.element):
            found.append(Held(element, words, at, self._ends(element)))
            at += len(words)
        return found

    def _ends(self, element: etree._Element) -> tuple[etree._Element, etree._Element] | None:
        """The first and the last element of a sign, or of the page number that this text is."""
        return (element, element) if element.tag in self.SIGNS else None

    def _walk(self, element: etree._Element) -> Iterator[tuple[etree._Element, str]]:
        for child in element.iterchildren(etree.Element):
            if child.tag == self.TEXT:
                yield child, child.text or ""
            elif child.tag in self.SIGNS:
                yield child, self.SIGNS[str(child.tag)]
            elif child.tag not in self.SKIP:
                yield from self._walk(child)

    @property
    def text(self) -> str:
        """The words that show, a tab as "\\t" and a line break as "\\n"."""
        return "".join(words for _, words in self._walk(self.element))

    def write(self, spans: Sequence[Span]) -> int:
        """Put new words in, also in a copy of this paragraph for old programs.

        They stand exactly where the old ones stood, and get the look of the first letter that
        they replace. A change that a page number would not survive is left out.
        """
        copies, done = self._copies(), 0
        for span in reversed(spans):
            if self._parts(span) is None:
                continue
            done += 1
            for words in (self, *copies):
                for part in reversed(words._parts(span) or []):
                    words._change(part.span, behind=part.behind)
        return done

    def _parts(self, span: Span) -> list[Part] | None:
        signs = (item for item in self.held() if item.ends)
        return parts(
            span, [Stay(i.start, i.end, i.words, i.element.tag == self.TEXT) for i in signs]
        )

    def _change(self, span: Span, *, behind: bool) -> None:
        self._write_one(span, behind=behind)

    def _copies(self) -> list[Self]:
        """The same words in the copies that Office keeps of a text box for old programs."""
        made, tag = [], str(self.element.tag)
        for box in self.element.iterancestors(NEW_WAY):
            block = box.getparent()
            old = None if block is None else block.find(OLD_WAY)
            mine, others = shown(box, tag), [] if old is None else shown(old, tag)
            if not others:
                continue
            twin = copy(self)
            twin.element = others[min(mine.index(self.element), len(others) - 1)]
            if len(mine) == len(others) and twin.text == self.text:
                made.append(twin)
            else:
                warnings.warn(
                    f"{self.where} is in a text box whose copy for old programs says something "
                    "else; the copy was not changed",
                    CopyWarning,
                    stacklevel=4,
                )
        return made

    def _write_one(self, span: Span, *, behind: bool) -> None:
        held = self.held()
        home = None
        if span.new:
            home, behind = self._home(held, span.start, behind=behind and span.start == span.end)
            if home.ends:
                self._add(span.new, home, behind=behind)
                home = None
        for item in held:
            low = max(span.start, item.start) - item.start
            high = min(span.end, item.end) - item.start
            if item is home:
                low, high = min(max(low, 0), len(item.words)), max(high, 0)
                self._put(item.element, item.words[:low] + span.new + item.words[max(low, high) :])
            elif low < high:
                self._cut(item, low, high)

    def _home(self, held: list[Held], start: int, *, behind: bool) -> tuple[Held, bool]:
        """What new words go into or beside, and whether they go behind it.

        It holds the letter before them or the one after them, so nothing can be in between.
        """
        before = [(item, True) for item in held if item.start < start <= item.end]
        after = [(item, False) for item in held if item.start <= start < item.end]
        empty = [(item, False) for item in held if not item.words]
        for found in (*before, *after, *empty) if behind else (*after, *before, *empty):
            return found
        raise OfficeError(f"{self.where} has no words that others could go beside")

    def _add(self, words: str, item: Held, *, behind: bool) -> None:
        """Put words beside a sign, in its look: no element for text can be there."""
        run = self.new_run(words, self._look(item.element))
        place = self._beside(item, behind=behind)
        (place.addnext if behind else place.addprevious)(run)
        for text in run.findall(self.TEXT):
            self._put(text, text.text or "")

    def _beside(self, item: Held, *, behind: bool) -> etree._Element:
        """What a new run can stand behind or in front of."""
        return (item.ends or (item.element, item.element))[behind]

    def _look(self, element: etree._Element) -> etree._Element | None:
        """How a text or a sign looks."""
        run = element.getparent()
        return None if run is None else run.find(self.LOOK)

    def _cut(self, item: Held, low: int, high: int) -> None:
        """Take out the letters low to high of one element, and a run that is then empty."""
        run = item.element.getparent()
        left = item.words[:low] + item.words[high:]
        if item.element.tag == self.TEXT and left:
            self._put(item.element, left)
        elif run is not None:
            run.remove(item.element)
            parent = run.getparent()
            if run.tag == self.RUN and parent is not None and all(k.tag == self.LOOK for k in run):
                parent.remove(run)

    def _put(self, element: etree._Element, words: str) -> None:
        """Give a text element other words; a tab or a line break may need an element of its own."""
        put_words(element, words)

    @abstractmethod
    def new_run(self, words: str, look: etree._Element | None) -> etree._Element:
        """A run with these words, and a copy of this look."""


def alike(one: str, other: str) -> int:
    """How many letters two texts share at the start."""
    pairs = enumerate(zip(one, other, strict=False))
    return next((n for n, (a, b) in pairs if a != b), min(len(one), len(other)))


def narrowed(text: str, span: Span) -> Span:
    """The same change without the letters that stay as they are at both ends."""
    old = text[span.start : span.end]
    head = alike(old, span.new)
    tail = alike(old[head:][::-1], span.new[head:][::-1])
    return Span(span.start + head, span.end - tail, span.new[head : len(span.new) - tail])


def differences(
    old: str, new: str, tokens: re.Pattern[str]
) -> tuple[float, list[tuple[str, Place, Place]]]:
    """How alike two texts are, from 0 to 1, and the steps from one to the other, in letters."""
    was, now = tokens.findall(old), tokens.findall(new)
    a, b = ([0, *accumulate(len(token) for token in side)] for side in (was, now))
    matcher = SequenceMatcher(None, was, now, autojunk=False)
    steps: list[tuple[str, Place, Place]] = [
        (step, (a[a1], a[a2]), (b[b1], b[b2])) for step, a1, a2, b1, b2 in matcher.get_opcodes()
    ]
    return matcher.ratio(), steps


def put_words(element: etree._Element, words: str) -> None:
    """Set the text of an element, and keep the blanks at its ends."""
    element.text = fit(words)
    if words != words.strip():
        element.set(SPACE, "preserve")


class SlideText(RunText):
    """The words of one paragraph on a slide."""

    TEXT, RUN, LOOK = qn("a:t"), qn("a:r"), qn("a:rPr")
    SIGNS: ClassVar[dict[str, str]] = {qn("a:br"): "\n"}
    SKIP: ClassVar[frozenset[str]] = frozenset({OLD_WAY})

    def _ends(self, element: etree._Element) -> tuple[etree._Element, etree._Element] | None:
        field = element.getparent()  # the number of the slide, or the date
        if field is not None and field.tag == qn("a:fld"):
            return field, field
        return super()._ends(element)

    def _look(self, element: etree._Element) -> etree._Element | None:
        """A line break beside the runs has a look of its own, or none; then its neighbour's."""
        if element.tag == self.TEXT:
            return super()._look(element)
        beside = (*element.itersiblings(self.RUN, preceding=True), *element.itersiblings(self.RUN))
        looks = (e.find(self.LOOK) for e in (element, *beside))
        return next((look for look in looks if look is not None), None)

    def _put(self, element: etree._Element, words: str) -> None:
        """A line break is an element between two runs."""
        run = element.getparent()
        first, *more = words.split("\n")
        element.text = first
        if run is None:
            return
        look = run.find(self.LOOK)
        for line in more:
            stop = etree.Element(qn("a:br"))
            after = self.new_run(line, look)
            run.addnext(stop)
            stop.addnext(after)
            run = after

    def new_run(self, words: str, look: etree._Element | None) -> etree._Element:
        """A run with these words, and a copy of this look."""
        run = etree.Element(self.RUN)
        if look is not None:
            run.append(deepcopy(look))
        etree.SubElement(run, self.TEXT).text = words
        return run


def run_content(words: str) -> list[etree._Element]:
    """Words as the elements of a run: text, tabs and line breaks."""
    made: list[etree._Element] = []
    for number, line in enumerate(words.split("\n")):
        if number:
            made.append(make("w:br"))
        for place, piece in enumerate(line.split("\t")):
            if place:
                made.append(make("w:tab"))
            if piece:
                made.append(make("w:t"))
                put_words(made[-1], piece)
    return made


_PAGES = {"PAGE", "NUMPAGES", "SECTIONPAGES", "PAGEREF"}


def page_numbers(
    paragraph: etree._Element,
) -> dict[etree._Element, tuple[etree._Element, etree._Element]]:
    """The texts in a Word paragraph that are page numbers, and the ends of the field of each."""
    found, begun = {}, []
    names = ("w:fldSimple", "w:fldChar", "w:instrText", "w:t")
    simple, sign, code, text = (qn(name) for name in names)
    for element in paragraph.iter(simple, sign, code, text):
        kind = element.get(qn("w:fldCharType"))
        if element.tag == simple:
            if _is_page(element.get(qn("w:instr"), "")):
                found |= dict.fromkeys(element.iter(text), (element, element))
        elif kind == "begin":
            begun.append((element, [], []))
        elif begun and kind == "end":
            begin, codes, texts = begun.pop()
            if _is_page("".join(codes)):
                found |= dict.fromkeys(texts, (begin, element))
        elif begun and element.tag == code:
            begun[-1][1].append(element.text or "")
        elif begun and element.tag == text:
            begun[-1][2].append(element)
    return found


def _is_page(code: str) -> bool:
    return bool(_PAGES.intersection(code.upper().split()[:1]))
