"""Compare a story with its earlier version, and mark what differs as tracked changes.

A story is the main text, a header, a footer, the notes, or the text in a text box. Paragraphs are
aligned by their words. A picture, the sign of a footnote and everything else in them that is no
word counts as one letter there, so that it is marked when it came or went, and only then.
"""

from __future__ import annotations

import re
from collections import defaultdict, deque
from collections.abc import Callable, Iterable, Iterator
from copy import deepcopy
from difflib import SequenceMatcher

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.docx.words import (
    BODY,
    BOX,
    CELL,
    DELETED,
    INSERTED,
    LOOK,
    MATH,
    PARAGRAPH,
    ROW,
    RUN,
    STRUCK,
    TABLE,
    FullText,
    Marks,
    Signs,
    WordText,
    points,
)
from officeduo.formats.ooxml.runs import differences, shown
from officeduo.formats.xml import make, qn

_TOKENS = re.compile(r"\s+|\w+|[^\w\s]")  # words, blanks, and single marks
_STRETCHES = re.compile("[\U000f0000-\U000ffffd]|[^\U000f0000-\U000ffffd]+")
_UNSTRUCK = {struck: tag for tag, struck in STRUCK.items()}
_FIELD = qn("w:fldSimple")
Pairs = dict[etree._Element, etree._Element]
"""For an element of the new version, the one of the old version."""


class StoryChanges:
    """Marks what differs between two versions of one story."""

    def __init__(
        self,
        marks: Marks,
        old: etree._Element,
        new: etree._Element,
        pairs: Pairs | None = None,
        *,
        signs: Signs | None = None,
    ) -> None:
        """`old` is a copy that may be taken apart. For one of another file, `signs` knows pictures.

        Without `pairs`, tables, rows and cells are paired by their words.
        """
        self.marks, self.old, self.new = marks, old, new
        self.pairs = _by_words(new, old) if pairs is None else _in_place(new, old, pairs)
        self.signs = signs or Signs()
        self.back = {was: now for now, was in self.pairs.items()}
        self.done: set[etree._Element] = set()  # paragraphs marked with their table, row or cell

    def mark(self) -> None:
        """Mark tables first, then paragraphs. Raise OfficeError when an edit cannot be marked."""
        gone = self._tables()
        before = [p for p in _here(self.old) if p not in self.done]
        after = [p for p in _here(self.new) if p not in self.done]
        homes = self._homes(self.old, self.back)
        homes |= self._homes(self.new, {table: table for table in self.pairs})
        was = [(homes[p], FullText(p, self.signs).text) for p in before]
        now = [(homes[p], self._without_marks(p)) for p in after]
        steps = SequenceMatcher(None, was, now, autojunk=False).get_opcodes()
        still: Pairs = {}  # each old paragraph that is still there in some way, and the new one
        for step, a1, a2, b1, b2 in steps:
            pairs = _pairs(before[a1:a2], after[b1:b2], homes)
            still |= pairs
            there = set(pairs.values())
            for old, new in pairs.items():
                if step == "equal":
                    self._boxes(
                        FullText(old, self.signs).boxes(), FullText(new, self.signs).boxes()
                    )
                else:
                    self._paragraph(old, new)
            gone += [self._whole(p, "w:del") for p in before[a1:a2] if p not in pairs]
            for new in after[b1:b2]:
                if new not in there:
                    self._whole(new, "w:ins")
        self._put_all_back(gone, still)

    def _homes(self, root: etree._Element, known: Pairs) -> Pairs:
        """For each paragraph its cell, or the table that it comes after, as the new version has it.

        Only paragraphs with the same home are compared: a table that is still there is a border.
        """
        found, before = {}, self.new
        for element in root.iter(PARAGRAPH, TABLE):
            cell = next(element.iterancestors(CELL, BOX), None)
            inside = cell is not None and cell.tag == CELL
            if element.tag == PARAGRAPH:
                found[element] = known.get(cell, cell) if inside else before
            elif not inside:
                before = known.get(element, before)
        return found

    def _put_all_back(self, gone: list[etree._Element], still: Pairs) -> None:
        """Put back the paragraphs and tables that went, in the order that they had."""
        went, places, following = set(gone), [], None
        for element in reversed(list(self.old.iter(PARAGRAPH, TABLE))):
            if element in went:
                places.append((element, element.getparent(), following))
            following = still.get(element, following)
        for element, holder, behind in reversed(places):
            self._put_back(element, holder, behind)

    # paragraphs

    def _without_marks(self, paragraph: etree._Element) -> str:
        """The words of a paragraph as if the marks of this block had been rejected."""
        if not any(self.marks.owns(e) for e in paragraph.iter(INSERTED, DELETED)):
            return FullText(paragraph, self.signs).text
        copy = deepcopy(paragraph)
        for mark in list(copy.iter(INSERTED, DELETED)):
            parent = mark.getparent()
            if parent is None or not self.marks.owns(mark):
                continue
            if mark.tag == DELETED:
                for run in list(mark):
                    for kid in run:
                        kid.tag = _UNSTRUCK.get(str(kid.tag), kid.tag)
                    mark.addprevious(run)
            parent.remove(mark)
        return FullText(copy, self.signs).text

    def _whole(self, paragraph: etree._Element, name: str) -> etree._Element:
        """Mark a whole paragraph as inserted or deleted, its end included."""
        for run in list(paragraph.iter(RUN, *MATH)):
            if next(run.iterancestors(PARAGRAPH, *MATH), None) is not paragraph:
                continue  # in a text box, or in an equation that is marked as one
            if name == "w:del":
                self._refuse_foreign(run, paragraph)
            parent = run.getparent()
            if parent is not None and parent.tag not in (INSERTED, DELETED):
                self.marks.wrap(run, name)
        settings = _child(paragraph, "w:pPr", first=True)
        look = settings.find(LOOK)
        if look is None:
            look = make("w:rPr")
            later = [e for e in settings if e.tag in (qn("w:sectPr"), qn("w:pPrChange"))]
            settings.insert(settings.index(later[0]) if later else len(settings), look)
        look.insert(0, self.marks.new(name))
        return paragraph

    def _paragraph(self, old: etree._Element, new: etree._Element) -> None:
        """Mark the words of one paragraph that differ."""
        marked = new.iter(INSERTED, DELETED)  # those in a text box are another story
        if any(next(mark.iterancestors(PARAGRAPH), None) is new for mark in marked):
            raise OfficeError(
                f"the paragraph {_begin(new)!r} already had tracked changes, so this edit cannot "
                "be marked; accept or reject the tracked changes first"
            )
        before, after = FullText(old, self.signs), FullText(new, self.signs)
        alike, steps = differences(before.text, after.text, _TOKENS)
        if alike < 0.5:  # too little in common to read well word by word
            _, steps = differences(before.text, after.text, _STRETCHES)
        if any(s != "equal" and (before.cuts(*a) or after.cuts(*b)) for s, a, b in steps):
            steps = [("replace", (0, len(before.text)), (0, len(after.text)))]
        for step, (a1, a2), (b1, b2) in reversed(steps):
            if step == "equal":
                self._boxes(before.boxes(a1, a2), after.boxes(b1, b2))
                continue
            gone = before.isolate(a1, a2) if a1 < a2 else []
            came = after.isolate(b1, b2) if b1 < b2 else []
            for run in gone:
                self._refuse_foreign(run, old)
            behind, ahead = (None, came[0]) if came else after.around(b1)
            if ahead is None and behind is None:
                behind = _child(new, "w:pPr", first=True)
            self._strike(gone, behind, ahead)
            for run in came:
                self.marks.wrap(run, "w:ins")

    def _strike(
        self,
        gone: list[etree._Element],
        behind: etree._Element | None,
        ahead: etree._Element | None,
    ) -> None:
        """Put runs of the old version in front of a new one or behind it, as deleted."""
        if any(next(run.iterancestors(), run).tag != _FIELD for run in gone):
            behind, ahead = _out_of_field(behind, -1), _out_of_field(ahead, 0)
        for run in gone if ahead is not None else reversed(gone):
            struck = self.marks.wrap(run, "w:del")
            if ahead is not None:
                ahead.addprevious(struck)
            elif behind is not None:
                behind.addnext(struck)

    def _boxes(self, old: list[etree._Element], new: list[etree._Element]) -> None:
        """Compare the text boxes of what is the same in both versions."""
        for was, now in zip(old, new, strict=False):
            StoryChanges(self.marks, was, now, signs=self.signs).mark()

    def _refuse_foreign(self, run: etree._Element, paragraph: etree._Element) -> None:
        """What another file has in a part of its own cannot be put back from there."""
        if self.signs.pictures is not None and points(run):
            raise OfficeError(
                f"a picture or a note of the paragraph {_begin(paragraph)!r} is gone, and it "
                "cannot be brought back from another file; let a program compare the two files: "
                "officeduo.live(...).mark_changes(...)"
            )

    def _put_back(
        self,
        gone: etree._Element,
        holder: etree._Element | None,
        following: etree._Element | None,
    ) -> None:
        """Put back what was taken out: into what held it, before what follows."""
        home = self.back.get(holder) if holder is not None else None
        if home is None or (home is not self.new and self.new not in home.iterancestors()):
            home = self._top()
        while following is not None and following.getparent() is not home:
            following = following.getparent()
        if following is None and len(home) and home[-1].tag == qn("w:sectPr"):
            following = home[-1]
        if following is not None:
            following.addprevious(gone)
        else:
            home.append(gone)

    def _top(self) -> etree._Element:
        """What holds the outermost paragraphs of this story."""
        body = self.new.find(BODY)
        return self.new if body is None else body

    # tables

    def _tables(self) -> list[etree._Element]:
        """Mark what came and went. Gives each table that went."""
        old_tables, new_tables = _here(self.old, TABLE), _here(self.new, TABLE)
        for table in new_tables:
            if table in self.pairs:
                self._table(self.pairs[table], table)
            else:
                for row in table.iterchildren(ROW):
                    self._row(row, "w:ins")
        kept = {self.pairs.get(table) for table in new_tables}
        gone: list[etree._Element] = []
        for table in old_tables:
            if table in kept or _inside(table, TABLE):
                continue  # a table inside a table comes back as its paragraphs
            for row in table.iterchildren(ROW):
                self._row(row, "w:del")
            gone.append(table)
        return gone

    def _table(self, old: etree._Element, new: etree._Element) -> None:
        """Mark the rows and cells of a table that came or went."""
        self._members(old, new, ROW, self._row)
        for row in list(new.iterchildren(ROW)):
            if row in self.pairs:
                self._members(self.pairs[row], row, CELL, self._cell)

    def _members(
        self,
        old: etree._Element,
        new: etree._Element,
        tag: str,
        mark: Callable[[etree._Element, str], None],
    ) -> None:
        was, now = list(old.iterchildren(tag)), list(new.iterchildren(tag))
        origins = [self.pairs.get(member) for member in now]
        for member, origin in zip(now, origins, strict=True):
            if origin is None:
                mark(member, "w:ins")
        for place, member in enumerate(was):
            if member in origins:
                continue
            behind = set(was[place + 1 :])
            later = next((n for n, o in zip(now, origins, strict=True) if o in behind), None)
            mark(member, "w:del")
            if later is None:
                new.append(member)
            else:
                later.addprevious(member)

    def _row(self, row: etree._Element, name: str) -> None:
        self._all(row, name)
        settings = row.find(qn("w:trPr"))
        if settings is None:
            settings = make("w:trPr")
            row.insert(1 if len(row) and row[0].tag == qn("w:tblPrEx") else 0, settings)
        settings.append(self.marks.new(name))

    def _cell(self, cell: etree._Element, name: str) -> None:
        self._all(cell, name)
        mark = self.marks.new("w:cellIns" if name == "w:ins" else "w:cellDel")
        _child(cell, "w:tcPr", first=True).append(mark)

    def _all(self, holder: etree._Element, name: str) -> None:
        """Mark the paragraphs of a row or a cell with it."""
        for paragraph in _here(holder):
            self._whole(paragraph, name)
            self.done.add(paragraph)


def _here(root: etree._Element, tag: str = PARAGRAPH) -> list[etree._Element]:
    """The elements with this tag in one story, without those in its text boxes."""
    box = root if root.tag == BOX else next(root.iterancestors(BOX), None)
    return [e for e in shown(root, tag) if next(e.iterancestors(BOX), None) is box]


def _inside(element: etree._Element, tag: str) -> bool:
    """Whether an element is inside another one of the same story."""
    around = next(element.iterancestors(tag, BOX), None)
    return around is not None and around.tag == tag


def _out_of_field(run: etree._Element | None, end: int) -> etree._Element | None:
    """The field that a run is at the start or end of. A program would write over what is in it."""
    field = None if run is None else run.getparent()
    return field if field is not None and field.tag == _FIELD and field[end] is run else run


def _begin(paragraph: etree._Element) -> str:
    return WordText(paragraph, "").text[:50]


def _child(element: etree._Element, name: str, *, first: bool) -> etree._Element:
    """A child element, made when it is missing."""
    found = element.find(qn(name))
    if found is None:
        found = make(name)
        element.insert(0 if first else len(element), found)
    return found


def _pairs(old: list[etree._Element], new: list[etree._Element], homes: Pairs) -> Pairs:
    """For each old paragraph the one that took its place, with the same home, in their order."""
    waiting: dict[etree._Element, deque[etree._Element]] = defaultdict(deque)
    for paragraph in new:
        waiting[homes[paragraph]].append(paragraph)
    return {p: waiting[homes[p]].popleft() for p in old if waiting[homes[p]]}


def _outer(root: etree._Element) -> list[etree._Element]:
    """The paragraphs and tables of a story that are in no other table."""
    here = {*_here(root), *_here(root, TABLE)}
    return [e for e in root.iter(PARAGRAPH, TABLE) if e in here and not _inside(e, TABLE)]


def _in_place(new: etree._Element, old: etree._Element, pairs: Pairs) -> Pairs:
    """Pairs without the tables that were moved: they went from one place and came to another."""
    now, was = _outer(new), _outer(old)
    # A paragraph has no pair, so its words must do.
    names = [[_words(e) if e.tag == PARAGRAPH else pairs.get(e, e) for e in s] for s in (was, now)]
    matcher = SequenceMatcher(None, *names, autojunk=False)
    still = {now[b + n] for _, b, size in matcher.get_matching_blocks() for n in range(size)}
    moved = {e for e in now if e.tag == TABLE and e in pairs and e not in still}
    return {e: o for e, o in pairs.items() if not moved.intersection((e, *e.iterancestors(TABLE)))}


def _by_words(new: etree._Element, old: etree._Element) -> Pairs:
    """Pairs for two versions that were edited apart: tables, rows and cells that read alike."""
    pairs = {new: old}
    nested = ([t for t in _here(root, TABLE) if _inside(t, TABLE)] for root in (new, old))
    outer = [(n, o) for n, o in _paired(_outer(new), _outer(old)) if n.tag == o.tag == TABLE]
    for table, old_table in (*outer, *_paired(*nested)):
        pairs[table] = old_table
        for row, old_row in _paired(table.iterchildren(ROW), old_table.iterchildren(ROW)):
            pairs[row] = old_row
            for cell, old_cell in _paired(row.iterchildren(CELL), old_row.iterchildren(CELL)):
                pairs[cell] = old_cell
    return pairs


def _words(element: etree._Element) -> str:
    return "".join(element.itertext(qn("w:t")))


def _paired(
    new: Iterable[etree._Element], old: Iterable[etree._Element]
) -> Iterator[tuple[etree._Element, etree._Element]]:
    """Pair the elements with the same words, and between these the others in their order."""
    now, was = list(new), list(old)
    words = [[(e.tag, _words(e)) for e in side] for side in (was, now)]
    for _, a1, a2, b1, b2 in SequenceMatcher(None, *words, autojunk=False).get_opcodes():
        for tag in (PARAGRAPH, TABLE, ROW, CELL):
            sides = ([e for e in side if e.tag == tag] for side in (now[b1:b2], was[a1:a2]))
            yield from zip(*sides, strict=False)
