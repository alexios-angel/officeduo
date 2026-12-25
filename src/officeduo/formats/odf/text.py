"""LibreOffice text documents."""

from __future__ import annotations

from collections.abc import Generator, Iterator
from contextlib import contextmanager
from copy import deepcopy

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Change, Changes, Outline, Paragraph, Table, signed
from officeduo.formats.contract import Found, Piece
from officeduo.formats.odf.comments import NAME, OdfComments
from officeduo.formats.odf.file import words_in
from officeduo.formats.odf.words import HEADING, NOTE_END, Marks, OdfText
from officeduo.formats.xml import NAMES, local, qn

TABLE, ROW, CELL = qn("table:table"), qn("table:table-row"), qn("table:table-cell")
_PAGES = tuple(
    qn(f"style:{name}{which}") for name in ("header", "footer") for which in ("", "-left", "-first")
)
_STYLES = "styles.xml"
_REGION = qn("text:changed-region")
_MARKS = (qn("text:change-start"), qn("text:change-end"))
_KINDS = {"insertion": "inserted", "deletion": "deleted", "format-change": "formatted"}


class Odt(OdfComments, Changes, Outline):
    """A LibreOffice text document, or a template of one."""

    endings = (".odt", ".ott")
    kind = "text"

    def numbered(self) -> Iterator[tuple[str, etree._Element]]:
        """The paragraphs of the main text and their places; those of notes are not counted."""
        number = 0
        for element in self.paragraphs_in(self.body):
            if next(element.iterancestors(qn("text:note")), None) is not None:
                yield "note", element
                continue
            number += 1
            yield f"paragraph {number}", element

    def where(self, element: etree._Element) -> str:
        """The paragraph that something is in, or "header", "footer" or "note"."""
        for holder in element.iterancestors(*_PAGES):
            return local(holder).partition("-")[0]
        inside = {element, *element.iterancestors()}
        return next((where for where, paragraph in self.numbered() if paragraph in inside), "")

    def pieces(self) -> Iterator[Piece]:
        """Every paragraph: the main text with its tables and notes, then headers and footers."""
        for where, element in list(self.numbered()):
            yield OdfText(element, where, self.marks)
        for holder in self._margins():
            marks = Marks(holder, self.marks.author) if self.marks else None
            for element in self.paragraphs_in(holder):
                yield OdfText(element, self.where(element), marks)

    def _margins(self) -> list[etree._Element]:
        """The headers and footers."""
        return list(self.xml(_STYLES).iter(*_PAGES)) if _STYLES in self.package else []

    # comments

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on the first place with some words, or on what `search` found."""
        for where, element in self.numbered():
            words = OdfText(element, where)
            if isinstance(at, str):
                start = words.text.find(at) if at else -1
                end = start + len(at)
            else:
                start, end = at.match.span() if where == at.where else (-1, -1)
            if start >= 0:
                note = self.new(text, signed(author))
                words.insert(end, etree.Element(NOTE_END, {NAME: self.name(note)}))
                words.insert(start, note)
                return
        wanted = at if isinstance(at, str) else at.match.group()
        raise OfficeError(f"{self.path.name} has no words {wanted!r} to comment on")

    # tracked changes

    @property
    def changes(self) -> list[Change]:
        """The tracked changes in the order of the text."""
        return [change for root in (self.body, *self._margins()) for change in self._changes(root)]

    def _changes(self, root: etree._Element) -> Iterator[Change]:
        regions = {region.get(qn("text:id"), ""): region for region in root.iter(_REGION)}
        for mark in root.iter(qn("text:change"), qn("text:change-start")):
            region = regions.get(mark.get(qn("text:change-id"), ""))
            if region is None or not len(region):
                continue
            kind = _KINDS.get(local(region[0]), "formatted")
            words = words_in(region[0]) if kind == "deleted" else self._between(root, mark)
            path = f"{qn('office:change-info')}/{{{NAMES['dc']}}}"
            author, date = (region[0].findtext(path + name) or "" for name in ("creator", "date"))
            yield Change(self.where(mark), kind, words, author, date)

    def _between(self, root: etree._Element, start: etree._Element) -> str:
        """The words between the two marks of an insertion, which may be in different paragraphs."""
        name, lines, inside = start.get(qn("text:change-id")), [], False
        for paragraph in self.paragraphs_in(root):
            marks = [m for m in paragraph.iter(*_MARKS) if m.get(qn("text:change-id")) == name]
            if not marks and not inside:
                continue
            words = OdfText(paragraph, "")
            first = next((words.offset(m) for m in marks if m.tag == _MARKS[0]), None)
            last = next((words.offset(m) for m in marks if m.tag == _MARKS[1]), None)
            lines.append(words.text[first or 0 : last])
            inside = last is None
            if not inside:
                break
        return "\n".join(lines)

    @contextmanager
    def tracking(self, author: str = "") -> Generator[None]:
        """Show the words that `replace` changes inside this block as tracked changes.

        Other edits are not marked. After an error the document is as it was before the block.
        """
        if self.marks is not None:
            raise OfficeError("this document is already tracking")
        roots = [self.body, *self._margins()]
        before = [deepcopy(root) for root in roots]
        self.marks = Marks(self.body, signed(author))
        try:
            yield
        except BaseException:
            for root, old in zip(roots, before, strict=True):
                root[:] = old[:]
            raise
        finally:
            self.marks = None

    # outline

    @property
    def paragraphs(self) -> list[Paragraph]:
        """The paragraphs of the main text, those in tables included."""
        found = []
        for where, element in self.numbered():
            if where != "note":
                level = (
                    int(element.get(qn("text:outline-level"), "1")) if element.tag == HEADING else 0
                )
                style = element.get(qn("text:style-name"), "")
                found.append(Paragraph(where, OdfText(element, where).text, style, level))
        return found

    @property
    def tables(self) -> list[Table]:
        """The tables of the main text."""
        return [
            Table(
                f"table {number}",
                [
                    [words_in(cell) for cell in row.iterchildren(CELL)]
                    for row in table.iter(ROW)
                    if next(row.iterancestors(TABLE)) is table
                ],
            )
            for number, table in enumerate(self.body.iter(TABLE), 1)
        ]
