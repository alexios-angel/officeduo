"""Comments in OpenDocument files, which the standard calls annotations.

An answer names the comment that it belongs to, and a resolved comment has a mark. Both are
LibreOffice's own additions to the standard.
"""

from __future__ import annotations

from abc import abstractmethod

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Comments, FileComment, now, signed
from officeduo.formats.contract import Found
from officeduo.formats.odf.file import OdfFile, fill, words_in
from officeduo.formats.odf.words import HEADING, NOTE, NOTE_END, PARAGRAPH, OdfText
from officeduo.formats.xml import NAMES, drop, qn

NAME, PARENT, RESOLVED = qn("office:name"), qn("loext:parent-name"), qn("loext:resolved")


class OdfComment(FileComment):
    """An annotation."""

    file: OdfComments
    element: etree._Element

    def reword(self, text: str) -> None:
        """Give it other words."""
        fill(self.element, text)
        self.text = text

    def remove(self) -> None:
        """Take it out, with its answers. The words that it is on stay."""
        for comment in (self, *self.replies):
            if isinstance(comment, OdfComment):
                for end in self.file.ends(comment.element):
                    drop(end)
                drop(comment.element)

    def reply(self, text: str, author: str = "") -> None:
        """Answer it. An answer to an answer belongs to the first comment."""
        first, name = self.element, self.file.name(self.element)
        element = self.file.new(text, signed(author))
        element.set(PARENT, first.get(PARENT) or name)
        first.addprevious(element)  # LibreOffice writes an answer in front of its comment
        for end in self.file.ends(first):
            mine = etree.Element(NOTE_END, {NAME: self.file.name(element)})
            end.addprevious(mine)
        made = OdfComment(self.where, text, signed(author), now().rstrip("Z"), self.anchor)
        made.file, made.element = self.file, element
        self.replies.append(made)

    def resolve(self, done: bool = True) -> None:
        """Mark it as resolved, or as open again."""
        self.element.set(RESOLVED, "true" if done else "false")
        self.resolved = done


class OdfComments(OdfFile, Comments):
    """The comments of an OpenDocument file."""

    @property
    def comments(self) -> list[FileComment]:
        """The comments in the order of the file."""
        made: list[OdfComment] = []
        for element in self.body.iter(NOTE):
            comment = OdfComment(
                self.where(element),
                words_in(element),
                element.findtext(qn("dc:creator")) or "",
                element.findtext(qn("dc:date")) or "",
                self._anchor(element),
                element.get(RESOLVED) == "true",
            )
            comment.file, comment.element = self, element
            made.append(comment)
        named = {c.element.get(NAME): c for c in made if c.element.get(NAME)}
        top: list[FileComment] = []
        for comment in made:
            first = named.get(comment.element.get(PARENT, ""))
            (top if first is None else first.replies).append(comment)
        return top

    def _anchor(self, note: etree._Element) -> str:
        """The words between a comment and its end, those of its first paragraph."""
        ends = self.ends(note)
        holder = next(note.iterancestors(PARAGRAPH, HEADING), None)
        if not ends or holder is None:
            return ""
        words = OdfText(holder, "")
        return words.text[words.offset(note) : words.offset(ends[0])]

    def ends(self, note: etree._Element) -> list[etree._Element]:
        """The mark at the end of the words that a comment is on, if it is on more than a point."""
        name = note.get(NAME)
        return [end for end in self.body.iter(NOTE_END) if name and end.get(NAME) == name]

    def name(self, note: etree._Element) -> str:
        """The name that joins a comment with its end and its answers, given when it has none."""
        if not note.get(NAME):
            taken = {other.get(NAME) for other in self.body.iter(NOTE)}
            free = (f"__Annotation__{n}" for n in range(1, len(taken) + 2))
            note.set(NAME, next(name for name in free if name not in taken))
        return note.get(NAME, "")

    def new(self, text: str, author: str) -> etree._Element:
        """An annotation that is not in the document yet."""
        if not text.strip():
            raise OfficeError("a comment needs some words")
        spaces = {prefix: NAMES[prefix] for prefix in ("office", "text", "dc", "loext")}
        element = etree.Element(NOTE, nsmap=spaces)
        etree.SubElement(element, qn("dc:creator")).text = author
        etree.SubElement(element, qn("dc:date")).text = now().rstrip("Z")
        fill(element, text)
        return element

    @abstractmethod
    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on some words, a cell or a slide, or on what `search` found."""
