"""The words of a paragraph in an OpenDocument file.

Text there is not in elements of its own: it is in front of, inside and behind others. More than one
blank, a tab and a line break are elements.
"""

from __future__ import annotations

import re
from collections.abc import Iterator, Sequence
from copy import deepcopy
from itertools import pairwise
from typing import NamedTuple

from lxml import etree

from officeduo.formats.abilities import now
from officeduo.formats.contract import Span
from officeduo.formats.ooxml.runs import Part, Stay, narrowed, parts
from officeduo.formats.xml import NAMES, SPACE, drop, fit, make, qn

PARAGRAPH, HEADING = qn("text:p"), qn("text:h")
NOTE, NOTE_END = qn("office:annotation"), qn("office:annotation-end")
_BLANKS, _TAB, _BREAK = qn("text:s"), qn("text:tab"), qn("text:line-break")
_CHANGES = tuple(qn(f"text:{name}") for name in ("change", "change-start", "change-end"))
_OTHERS = frozenset(  # what has words of its own
    (PARAGRAPH, HEADING, NOTE, NOTE_END, qn("text:note"), qn("svg:title"), qn("svg:desc"))
)
_PAGES = tuple(qn(f"text:page-{name}") for name in ("number", "count", "variable-get"))
_LOOKS = (qn("text:span"), qn("text:a"))
_HOLDERS = (PARAGRAPH, HEADING, *_LOOKS)
_SHOWN = (*_LOOKS, _BLANKS, _TAB, _BREAK)
_SIGNS = re.compile(r"(\t|\n|^ +| {2,})")


class Held(NamedTuple):
    """Some words: `inside` an element, behind it, or the element itself (a tab, a line break)."""

    element: etree._Element
    slot: str
    words: str
    start: int

    @property
    def end(self) -> int:
        """Where the words end in the whole."""
        return self.start + len(self.words)

    @property
    def is_page(self) -> bool:
        """Whether this is a page number, which programs work out."""
        return self.slot == "text" and self.element.tag in _PAGES


def _walk(element: etree._Element) -> Iterator[tuple[etree._Element, str, str]]:
    """The words of a paragraph, and where they are. The place of anything else is a "mark"."""
    if element.text:
        yield element, "text", element.text
    for child in element:
        if child.tag == _BLANKS:
            yield child, "", " " * int(child.get(qn("text:c"), "1"))
        elif child.tag in (_TAB, _BREAK):
            yield child, "", "\t" if child.tag == _TAB else "\n"
        elif child.tag in _LOOKS:
            yield from _walk(child)
        elif isinstance(child.tag, str):
            yield child, "mark", ""
            if child.tag not in (*_OTHERS, *_CHANGES):
                yield from _walk(child)
        if child.tail:
            yield child, "tail", child.tail


class Marks:
    """Makes the marks of tracked changes: one author, and the real time."""

    def __init__(self, body: etree._Element, author: str) -> None:
        """The changes are listed at the start of the body, or of a header or footer."""
        self.body, self.author, self.date = body, author, now().rstrip("Z")

    def region(self, kind: str) -> tuple[str, etree._Element]:
        """A new entry in the list, made when it is missing; gives its id and the change."""
        holder = self.body.find(qn("text:tracked-changes"))
        if holder is None:
            holder = make("text:tracked-changes")
            forms = len(self.body) and self.body[0].tag == qn("office:forms")
            self.body.insert(1 if forms else 0, holder)
        regions = self.body.getroottree().iter(qn("text:changed-region"))
        taken = {region.get(qn("text:id")) for region in regions}
        name = next(f"ct{n}" for n in range(1, len(taken) + 2) if f"ct{n}" not in taken)
        region = make("text:changed-region", {"text:id": name})
        region.set(SPACE.replace("space", "id"), name)
        holder.append(region)
        change = etree.SubElement(region, qn(kind))
        about = etree.SubElement(change, qn("office:change-info"))
        etree.SubElement(about, qn("dc:creator"), nsmap={"dc": NAMES["dc"]}).text = self.author
        etree.SubElement(about, qn("dc:date")).text = self.date
        return name, change


class OdfText:
    """The words of one paragraph."""

    def __init__(self, element: etree._Element, where: str, marks: Marks | None = None) -> None:
        """With `marks`, new words are written as tracked changes."""
        self.element, self.where, self.marks = element, where, marks

    def held(self) -> list[Held]:
        """The places that show words, in order."""
        found, at = [], 0
        for element, slot, words in _walk(self.element):
            if slot != "mark":
                found.append(Held(element, slot, words, at))
            at += len(words)
        return found

    def offset(self, mark: etree._Element) -> int | None:
        """How many letters are in front of a comment or a change; None when it is not in here."""
        at = 0
        for element, slot, words in _walk(self.element):
            if slot == "mark" and element is mark:
                return at
            at += len(words)
        return None

    @property
    def text(self) -> str:
        """The words that show, a tab as "\\t" and a line break as "\\n"."""
        return "".join(words for _, _, words in _walk(self.element))

    def write(self, spans: Sequence[Span]) -> int:
        """Put new words in, exactly where the old ones stood.

        They get the look of the first letter that they replace. A change that a page number would
        not survive is left out.
        """
        done = 0
        for span in reversed(spans):
            self._cut(span.start)
            self._cut(span.end)
            stays = (i for i in self.held() if i.is_page or (not i.slot and i.words.strip(" ")))
            found = parts(span, [Stay(i.start, i.end, i.words, i.is_page) for i in stays])
            for part in reversed(found or []):
                if self.marks is None:
                    self._write_one(part)
                else:
                    self._mark(part, self.marks)
            done += found is not None
        return done

    def _write_one(self, part: Part) -> None:
        """Put new words in place of others, or `behind` the letter before them."""
        span, home, behind = part.span, None, False
        if span.new:
            self._cut(span.start)
            behind = part.behind and span.start == span.end
            home, behind = _home(self.held(), span.start, behind=behind)
        if span.new and (home is None or home.is_page or not home.slot):
            self._set_beside(home, span.new, behind=behind)
            moved = 0 if behind else len(span.new)  # what goes comes after the new words now
            span, home = Span(span.start + moved, span.end + moved, ""), None
        gone = []
        for item in reversed(self.held()):  # a new element must not move what is still to come
            low = min(max(span.start - item.start, 0), len(item.words))
            high = min(max(span.end - item.start, 0), len(item.words))
            if item == home:
                self._set(item.element, item.slot, item.words[:low] + span.new + item.words[high:])
            elif low < high and item.slot:
                left = item.words[:low] + item.words[high:]
                setattr(item.element, item.slot, left)
                if item.slot == "text" and not left and item.element.tag not in _HOLDERS:
                    gone.append(item.element)  # an empty field would get its words back
            elif low < high:
                left = item.words[:low] + item.words[high:]
                if left:
                    item.element.set(qn("text:c"), str(len(left)))
                else:
                    gone.append(item.element)
        for element in gone:  # last, because the words behind them join those in front
            drop(element)

    def _cut(self, offset: int) -> None:
        """Make two elements of one that stands for some blanks, when this place is inside it."""
        for item in self.held():
            if not item.slot and item.start < offset < item.end:
                rest = make("text:s", {"text:c": str(item.end - offset)})
                rest.tail, item.element.tail = item.element.tail, None
                item.element.set(qn("text:c"), str(offset - item.start))
                item.element.addnext(rest)

    def _set_beside(self, item: Held | None, words: str, *, behind: bool) -> None:
        """Put words directly behind a sign or a page number, in front of it, or where none are."""
        if item is None:
            self._set(self.element, "text", words)
            return
        element = item.element
        before, parent = element.getprevious(), element.getparent()
        if behind:
            self._set(element, "tail", words + (element.tail or ""))
        elif before is not None:
            self._set(before, "tail", (before.tail or "") + words)
        elif parent is not None:
            self._set(parent, "text", (parent.text or "") + words)

    def _set(self, element: etree._Element, slot: str, words: str) -> None:
        """Put words in a slot. Blanks that would be lost, tabs and line breaks become elements."""
        first, *more = _SIGNS.split(fit(words))
        setattr(element, slot, first)
        parent = element.getparent()
        holder, place = (element, 0) if slot == "text" or parent is None else (parent, 0)
        if holder is not element:
            place = holder.index(element) + 1
        for number, (sign, after) in enumerate(zip(more[::2], more[1::2], strict=True)):
            made = make({"\t": "text:tab", "\n": "text:line-break"}.get(sign, "text:s"))
            if made.tag == _BLANKS:
                made.set(qn("text:c"), str(len(sign)))
            made.tail = after
            holder.insert(place + number, made)

    def insert(self, offset: int, element: etree._Element, *, front: bool = False) -> None:
        """Put an element behind the letter before an offset; `front`: before the one behind it.

        Between the two can be a picture, or another place that is no text.
        """
        element.tail = None
        self._cut(offset)
        held = [item for item in self.held() if item.start <= offset <= item.end]
        if front:
            held = [item for item in held if offset < item.end] or held
        if held:
            self._divide(held[0], offset - held[0].start, element)
        else:
            self.element.append(element)

    def _divide(self, item: Held, at: int, element: etree._Element) -> None:
        """Put an element between the letters of one place, or beside a sign or a page number."""
        whole = item.is_page or not item.slot
        if item.slot == "text" and not whole:
            item.element.text = item.words[:at]
            element.tail = item.words[at:]
            item.element.insert(0, element)
            return
        if whole and not at:
            item.element.addprevious(element)
            return
        if whole:
            element.tail, item.element.tail = item.element.tail, None
        else:
            item.element.tail = item.words[:at]
            element.tail = item.words[at:]
        parent = item.element.getparent()
        if parent is not None:
            parent.insert(parent.index(item.element) + 1, element)

    def _mark(self, part: Part, marks: Marks) -> None:
        """Strike out what goes and insert what comes. Letters that stay the same are not marked."""
        start, end, came = narrowed(self.text, part.span)
        behind = start == end and (part.behind or start > part.span.start)
        places = [start, *self._things(start, end), end]
        for low, high in reversed(list(pairwise(places))):  # a picture between them stays there
            if low == start:
                self._exchange(Span(low, high, came), marks, behind=behind)
            else:
                self._exchange(Span(low, high, ""), marks)

    def _things(self, start: int, end: int) -> list[int]:
        """The places between two letters where something is that is no text."""
        found, at = [], 0
        for element, slot, words in _walk(self.element):
            if slot == "mark" and start < at < end and element.tag not in _CHANGES:
                found.append(at)
            at += len(words)
        return sorted(set(found))

    def _exchange(self, span: Span, marks: Marks, *, behind: bool = False) -> None:
        """Strike out some letters, and insert others."""
        start, end, came = span
        if start < end:
            name, change = marks.region("text:deletion")
            change.append(_struck(self.element, start, end))
            self.insert(start, make("text:change", {"text:change-id": name}), front=True)
        self._write_one(Part(span, behind))
        if came:
            name, _ = marks.region("text:insertion")
            begin, last = (
                make(f"text:change-{t}", {"text:change-id": name}) for t in ("start", "end")
            )
            self.insert(start + len(came), last)
            self.insert(start, begin, front=not behind)


def _home(held: list[Held], start: int, *, behind: bool) -> tuple[Held | None, bool]:
    """What new words go into or beside, and whether they go behind it.

    It holds the letter before them or the one after them, so nothing can be in between.
    """
    before = [(item, True) for item in held if item.start < start <= item.end]
    after = [(item, False) for item in held if item.start <= start < item.end]
    return next(iter((*before, *after) if behind else (*after, *before)), (None, False))


def _struck(paragraph: etree._Element, start: int, end: int) -> etree._Element:
    """A copy of some words of a paragraph with their looks, and with nothing else in it."""
    copy = deepcopy(paragraph)
    copy.attrib.pop(SPACE.replace("space", "id"), None)
    for element in list(copy.iterdescendants()):
        name = etree.QName(element) if isinstance(element.tag, str) else None
        if name is None or name.namespace != NAMES["text"] or element.tag in (*_OTHERS, *_CHANGES):
            drop(element)
        elif element.tag not in _SHOWN:
            etree.strip_tags(copy, str(element.tag))
    words = OdfText(copy, "")
    words.write([Span(0, start, ""), Span(end, len(words.text), "")])
    for look in reversed(list(copy.iterdescendants(*_LOOKS))):
        if not len(look) and not look.text:
            drop(look)
    return copy
