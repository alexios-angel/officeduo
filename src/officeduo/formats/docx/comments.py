"""Comments in a Word document.

The words are in word/comments.xml, their place is marked in the text, and three more lists, which
newer versions of Word write, say which comment answers which and which are resolved. A comment is
known there by the id of its last paragraph.
"""

from __future__ import annotations

from collections.abc import Iterator

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Comments, FileComment, now, signed
from officeduo.formats.contract import Found
from officeduo.formats.docx.words import LOOK, PARAGRAPH, RUN, WordFile, WordText
from officeduo.formats.ooxml.relations import OFFICE
from officeduo.formats.ooxml.runs import run_content
from officeduo.formats.xml import NAMES, fit, local, make, qn

START, END, MARK = (
    qn(f"w:{name}") for name in ("commentRangeStart", "commentRangeEnd", "commentReference")
)
ID, COMMENT = qn("w:id"), qn("w:comment")
PARA_ID, PARENT, DONE = qn("w14:paraId"), qn("w15:paraIdParent"), qn("w15:done")
THREAD_ID = qn("w15:paraId")
_WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml."
_LISTS = ("comments", "commentsExtended", "commentsIds", "commentsExtensible")


class WordComment(FileComment):
    """A comment, and where the file keeps it."""

    file: DocxComments
    element: etree._Element

    @property
    def id(self) -> str:
        """The number that joins it to its place in the text."""
        return self.element.get(ID, "")

    def reword(self, text: str) -> None:
        """Give it other words. Its thread is found by its last paragraph, whose id stays."""
        self.file.fill(self.element, text)
        self.text = text

    def remove(self) -> None:
        """Take it out, with its replies."""
        self.file.take_out([self, *self.replies])

    def reply(self, text: str, author: str = "") -> None:
        """Answer it. In Word a reply to a reply belongs to the first comment."""
        self.replies.append(self.file.answer(self, text, signed(author)))

    def resolve(self, done: bool = True) -> None:
        """Mark it as resolved, or as open again."""
        self.file.thread(self.element).set(DONE, "1" if done else "0")
        self.resolved = done


class DocxComments(WordFile, Comments):
    """The comments of a Word document."""

    @property
    def comments(self) -> list[FileComment]:
        """The comments in the order of the text."""
        places = self._places()
        order = {number: index for index, number in enumerate(places)}
        made = {}
        for element in self._stored():
            where, anchor = places.get(element.get(ID, ""), ("not in the text", ""))
            comment = WordComment(
                where,
                "\n".join(WordText(p, "").text for p in element.iter(PARAGRAPH)),
                element.get(qn("w:author"), ""),
                element.get(qn("w:date"), ""),
                anchor,
            )
            comment.file, comment.element = self, element
            made[_para_id(element) or comment.id] = comment
        top = self._threaded(made)
        top.sort(key=lambda comment: order.get(comment.id, len(order)))
        return [*top]

    def _threaded(self, made: dict[str, WordComment]) -> list[WordComment]:
        """Hang the replies on their comments; gives the others."""
        entries = {e.get(THREAD_ID): e for e in self._entries()}
        top = []
        for key, comment in made.items():
            entry = entries.get(key)
            comment.resolved = entry is not None and entry.get(DONE) == "1"
            first = made.get(entry.get(PARENT, "")) if entry is not None else None
            (top if first is None else first.replies).append(comment)
        return top

    def _places(self) -> dict[str, tuple[str, str]]:
        """For each comment id, in the order of the text: the place, and the words that it is on."""
        found: dict[str, tuple[str, str]] = {}
        still_open: set[str] = set()
        for where, paragraph in self.numbered():
            for element in paragraph.iter(START, END, MARK, qn("w:t")):
                number = element.get(ID, "")
                if element.tag == START:
                    still_open.add(number)
                    found.setdefault(number, (where, ""))
                elif element.tag == END:
                    still_open.discard(number)
                elif element.tag == MARK:
                    found.setdefault(number, (where, ""))
                else:
                    for key in still_open:
                        found[key] = (found[key][0], found[key][1] + (element.text or ""))
        return found

    def _stored(self) -> list[etree._Element]:
        parts = self.links().related("comments")
        return [e for part in parts for e in self.xml(part).iter(COMMENT)]

    def _entries(self) -> list[etree._Element]:
        parts = self.links().related("commentsExtended")
        return [e for part in parts for e in self.xml(part).iter(qn("w15:commentEx"))]

    # adding

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on the first place with some words, or on what `search` found."""
        fit(text)
        paragraph, start, end = self._target(at)
        runs = paragraph.isolate(start, end)
        if not text.strip() or not runs:
            raise OfficeError("a comment needs some words, and some words to be on")
        element = self._new(text, signed(author))
        number = {"w:id": element.get(ID, "")}
        runs[0].addprevious(make("w:commentRangeStart", number))
        runs[-1].addnext(make("w:commentRangeEnd", number))
        mark = make("w:r")
        mark.append(make("w:commentReference", number))
        behind = runs[-1].getnext()
        while behind is not None and (parent := behind.getparent()) is not None:
            if parent.tag == PARAGRAPH:
                behind.addnext(mark)
                return
            behind = parent  # the mark goes behind a link or a tracked change, not into it

    def _target(self, at: str | Found) -> tuple[WordText, int, int]:
        """The paragraph and the letters that a new comment is on."""
        words = at if isinstance(at, str) else at.match.group()
        for where, element in self.numbered():
            if next(element.iterancestors(qn("w:txbxContent")), None) is not None:
                continue  # Word has no comments in text boxes
            paragraph = WordText(element, where)
            if isinstance(at, str):
                start = paragraph.text.find(at) if at else -1
                if start >= 0:
                    return paragraph, start, start + len(at)
            elif where == at.where:
                return paragraph, *at.match.span()
        raise OfficeError(f"the main text of {self.path.name} has no words {words!r} to comment on")

    def _new(self, text: str, author: str) -> etree._Element:
        """Write a comment into the list of comments, which is made when it is missing."""
        links = self.links()
        if not links.related("comments"):
            data = f'<w:comments xmlns:w="{NAMES["w"]}" xmlns:w14="{NAMES["w14"]}"/>'.encode()
            links.add_part("word/comments.xml", data, _WORD + "comments+xml", OFFICE + "comments")
        root = self.xml(links.related("comments")[0])
        taken = [int(e.get(ID, "")) for e in root.iter(COMMENT) if e.get(ID, "").isdigit()]
        number = str(max(taken, default=-1) + 1)
        initials = "".join(word[0] for word in author.split()).upper()
        names = {"w:id": number, "w:author": author, "w:date": now(), "w:initials": initials}
        element = make("w:comment", names)
        self.fill(element, text)
        root.append(element)
        return element

    def fill(self, element: etree._Element, text: str) -> None:
        """Give a stored comment these words, a paragraph for each line."""
        old = element.findall(PARAGRAPH)
        kept = dict(old[-1].attrib) if old else {}
        for paragraph in list(element):
            element.remove(paragraph)
        for line in text.split("\n"):
            paragraph, run = make("w:p"), make("w:r")
            run.extend(run_content(line))
            paragraph.append(run)
            element.append(paragraph)
        element[-1].attrib.update(kept)

    # threads

    def answer(self, comment: WordComment, text: str, author: str) -> WordComment:
        """Write a reply. It is on the same words as its comment."""
        entry = self.thread(comment.element)
        first = entry.get(PARENT) or entry.get(THREAD_ID, "")
        element = self._new(text, author)
        self.thread(element).set(PARENT, first)
        number = {"w:id": element.get(ID, "")}
        for mark in list(self.body.iter(START, END, MARK)):
            if mark.get(ID) != comment.id:
                continue
            fresh = make(f"w:{local(mark)}", number)
            parent = mark.getparent()
            if mark.tag == MARK and parent is not None:
                run = make("w:r")
                run.append(fresh)
                parent.addnext(run)
            else:
                mark.addnext(fresh)
        made = WordComment(
            comment.where, text, author, element.get(qn("w:date"), ""), comment.anchor
        )
        made.file, made.element = self, element
        return made

    def thread(self, comment: etree._Element) -> etree._Element:
        """The entry of a comment in the list of threads. Both are made when they are missing."""
        paragraph = comment.findall(PARAGRAPH)[-1]
        if not paragraph.get(PARA_ID):
            taken = {p.get(PARA_ID) for part in self._stored() for p in part.iter(PARAGRAPH)}
            free = (f"{n:08X}" for n in range(0x10000001, 0x7FFFFFFF))
            paragraph.set(PARA_ID, next(name for name in free if name not in taken))
        key, links = paragraph.get(PARA_ID, ""), self.links()
        for entry in self._entries():
            if entry.get(THREAD_ID) == key:
                return entry
        if not links.related("commentsExtended"):
            links.add_part(
                "word/commentsExtended.xml",
                f'<w15:commentsEx xmlns:w15="{NAMES["w15"]}"/>'.encode(),
                _WORD + "commentsExtended+xml",
                "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
            )
        entry = make("w15:commentEx", {"w15:paraId": key, "w15:done": "0"})
        self.xml(links.related("commentsExtended")[0]).append(entry)
        return entry

    # removing

    def take_out(self, gone: list[WordComment] | list[FileComment]) -> None:
        """Take comments out of the text and out of every list."""
        elements = [comment.element for comment in gone if isinstance(comment, WordComment)]
        numbers = {element.get(ID) for element in elements}
        for mark in list(self.body.iter(START, END, MARK)):
            if mark.get(ID) in numbers:
                _remove_mark(mark)
        keys = {_para_id(element) for element in elements}
        for element in elements:
            _remove(element)
        if not self._stored():
            for kind in _LISTS:
                self.links().drop(kind)
            return
        durable = {
            e.get(qn_local(e, "durableId")) for e in self._side("commentsIds", "paraId", keys)
        }
        for kind, name, values in (
            ("commentsExtended", "paraId", keys),
            ("commentsIds", "paraId", keys),
            ("commentsExtensible", "durableId", durable),
        ):
            for entry in list(self._side(kind, name, values)):
                _remove(entry)

    def _side(self, kind: str, name: str, values: set[str | None]) -> Iterator[etree._Element]:
        """The entries of a side list whose attribute has one of these values."""
        for part in self.links().related(kind):
            for entry in self.xml(part):
                if isinstance(entry.tag, str) and entry.get(qn_local(entry, name)) in values:
                    yield entry


def qn_local(element: etree._Element, name: str) -> str:
    """The name of an attribute in the namespace of its element."""
    return f"{{{etree.QName(element).namespace}}}{name}"


def _para_id(comment: etree._Element) -> str | None:
    paragraphs = comment.findall(PARAGRAPH)
    return paragraphs[-1].get(PARA_ID) if paragraphs else None


def _remove(element: etree._Element) -> None:
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _remove_mark(mark: etree._Element) -> None:
    """Take out a mark, and the run that held nothing else."""
    run = mark.getparent()
    _remove(mark)
    if run is not None and run.tag == RUN and all(kid.tag == LOOK for kid in run):
        _remove(run)
