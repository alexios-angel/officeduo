"""Tracked changes in a Word document: list them, and record what a block of code changes."""

from __future__ import annotations

import os
from collections.abc import Generator
from contextlib import contextmanager
from copy import deepcopy

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Change, Changes, signed
from officeduo.formats.docx.tracking import Pairs, StoryChanges
from officeduo.formats.docx.words import PICTURES, Marks, Signs, WordFile
from officeduo.formats.ooxml.runs import OLD_WAY
from officeduo.formats.xml import drop, qn

_KINDS = {
    "w:ins": "inserted",
    "w:del": "deleted",
    "w:moveFrom": "moved from",
    "w:moveTo": "moved to",
    "w:cellIns": "inserted",
    "w:cellDel": "deleted",
    "w:rPrChange": "formatted",
    "w:pPrChange": "formatted",
}
_TAGS = {qn(name): kind for name, kind in _KINDS.items()}
_MARKED = {qn("w:trPr"): "(row)", qn("w:tcPr"): "(cell)", qn("w:rPr"): "(paragraph mark)"}


class DocxChanges(WordFile, Changes):
    """The tracked changes of a Word document."""

    @property
    def changes(self) -> list[Change]:
        """The tracked changes in reading order."""
        found = []
        for part in self.content:
            places = {element: where for where, element in self.numbered(part)}
            where = ""
            for element in self.xml(part).iter(etree.Element):
                where = places.get(element, where)
                if element.tag in _TAGS and not _is_copy(element):
                    found.append(self._change(where, element))
        return found

    def _change(self, where: str, element: etree._Element) -> Change:
        words = "".join(e.text or "" for e in element.iter(qn("w:t"), qn("w:delText")))
        parent = element.getparent()
        if not words and parent is not None:
            picture = next(element.iter(*PICTURES), None) is not None
            words = _MARKED.get(str(parent.tag), "(picture)" if picture else "(no words)")
        author, date = element.get(qn("w:author"), ""), element.get(qn("w:date"), "")
        return Change(where, _TAGS[str(element.tag)], words, author, date)

    @contextmanager
    def tracking(self, author: str = "") -> Generator[None]:
        """Show what is changed inside this block as tracked changes.

        `replace` marks each place at once. Other edits of the text, however they are made, are
        found at the end: paragraphs, table rows, pictures, notes and other things that came or
        went, and words that differ. A new look is not marked. After an error the document is as it
        was before the block.
        """
        if self.marks is not None:
            raise OfficeError("this document is already tracking")
        stories = {name: self.xml(name) for name in self.content}
        before = {name: deepcopy(root) for name, root in stories.items()}
        pairs = {name: _by_identity(root, before[name]) for name, root in stories.items()}
        self.marks = marks = Marks(signed(author), self._free_id())
        try:
            yield
            for name, root in stories.items():
                StoryChanges(marks, before[name], root, pairs[name]).mark()
        except BaseException:
            for name, root in stories.items():
                root[:] = before[name][:]
            raise
        finally:
            self.marks = None

    def mark_changes(self, since: str | os.PathLike[str], author: str = "") -> int:
        """Mark what differs from an earlier version of this document as tracked changes.

        Gives how many marks were made. Only the main text is compared, by its words and by what
        stands between them. Rejecting the changes brings back the old words, not a look or a link
        that they had. Raise OfficeError when a picture or a note is gone: another file cannot give
        it back.
        """
        earlier, body = type(self)(since), self.body
        old = _without_links(earlier.body)
        signs = Signs(earlier._shown_by(old) | self._shown_by(body))
        spare = deepcopy(body)
        marks = Marks(signed(author), self._free_id())
        try:
            StoryChanges(marks, old, body, signs=signs).mark()
        except BaseException:
            body[:] = spare[:]
            raise
        return sum(1 for e in body.iter(*_TAGS) if marks.owns(e) and not _is_copy(e))

    def _shown_by(self, body: etree._Element) -> dict[etree._Element, object]:
        """The elements that show a picture, and the picture."""
        links = {link.id: link for link in self.links().all() if link.kind == "image"}
        found: dict[etree._Element, object] = {}
        for element in body.iter(etree.Element):
            for link in (links[i] for i in map(str, element.attrib.values()) if i in links):
                there = not link.external and link.part in self.package
                found[element] = self.package[link.part].data if there else link.part
        return found

    def _free_id(self) -> int:
        """A number above every id of a mark."""
        ids = {i for name in self.content for i in self.xml(name).xpath("//@*[local-name()='id']")}
        return max((int(i) for i in ids if i.isascii() and i.isdigit()), default=0) + 1


_HOLDERS = tuple(
    qn(f"w:{name}")
    for name in (
        "body",
        "hdr",
        "ftr",
        "footnote",
        "endnote",
        "tbl",
        "tr",
        "tc",
        "txbxContent",
        "sdtContent",
    )
)


def _by_identity(new: etree._Element, copy: etree._Element) -> Pairs:
    """Pairs for a tree and a fresh copy of it. They hold when the tree is edited afterwards."""
    return dict(zip(new.iter(*_HOLDERS), copy.iter(*_HOLDERS), strict=True))


def _is_copy(change: etree._Element) -> bool:
    """Whether a change is in the copy of a text box for old programs, and so was counted."""
    return next(change.iterancestors(OLD_WAY), None) is not None


def _without_links(body: etree._Element) -> etree._Element:
    """A copy of a text without comments, bookmarks and links, which point into its own document."""
    copy = deepcopy(body)
    gone = ["commentRangeStart", "commentRangeEnd", "commentReference"]
    gone += ["bookmarkStart", "bookmarkEnd", "sectPr"]
    for element in list(copy.iter(*(qn(f"w:{name}") for name in gone))):
        drop(element)
    for link in list(copy.iter(qn("w:hyperlink"))):
        for child in list(link):
            link.addprevious(child)
        drop(link)
    return copy
