"""Comments on slides. The old kind has no answers, the new one has threads."""

from __future__ import annotations

import uuid

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Comments, FileComment, now, signed
from officeduo.formats.contract import Found
from officeduo.formats.ooxml.relations import OFFICE
from officeduo.formats.ooxml.runs import SlideText
from officeduo.formats.pptx.slides import DeckFile
from officeduo.formats.xml import NAMES, fit, make, qn

OLD, NEW, REPLY = qn("p:cm"), qn("p188:cm"), qn("p188:reply")
_TYPE = "application/vnd.openxmlformats-officedocument.presentationml."


class OldComment(FileComment):
    """A comment in the old format."""

    file: PptxComments
    part: str
    element: etree._Element

    def reword(self, text: str) -> None:
        """Give it other words."""
        words = self.element.find(qn("p:text"))
        if words is None:
            words = etree.SubElement(self.element, qn("p:text"))
        words.text = self.text = fit(text)

    def remove(self) -> None:
        """Take it out."""
        self.file.take_out(self.part, self.element)

    def reply(self, text: str, author: str = "") -> None:
        """Raise OfficeError: the old format has no answers."""
        raise OfficeError(
            f"{text!r} cannot answer the comment on {self.where}{author and ' for '}"
            f"{author}: it is in PowerPoint's old format, which keeps no answers"
        )

    def resolve(self, done: bool = True) -> None:
        """Raise OfficeError: the old format has no such mark."""
        raise OfficeError(
            f"the comment on {self.where} is in PowerPoint's old format, so it cannot be "
            f"{'resolved' if done else 'opened again'}"
        )


class NewComment(FileComment):
    """A comment of the new format, or an answer to one."""

    file: PptxComments
    part: str
    element: etree._Element

    def reword(self, text: str) -> None:
        """Give it other words."""
        _fill(self.element, text)
        self.text = text

    def remove(self) -> None:
        """Take it out, with its answers."""
        self.file.take_out(self.part, self.element)

    def reply(self, text: str, author: str = "") -> None:
        """Answer it. An answer to an answer belongs to the first comment."""
        top, name = self._top(), signed(author)
        answers = top.find(qn("p188:replyLst"))
        if answers is None:  # its place is before the words of the comment
            answers = make("p188:replyLst")
            words = top.find(qn("p188:txBody"))
            if words is None:
                top.append(answers)
            else:
                words.addprevious(answers)
        date = now().rstrip("Z") + ".000"
        element = make(
            "p188:reply", {"id": _guid(), "authorId": self.file.author(name), "created": date}
        )
        _fill(element, text)
        answers.append(element)
        made = NewComment(self.where, text, name, date)
        made.file, made.part, made.element = self.file, self.part, element
        self.replies.append(made)

    def resolve(self, done: bool = True) -> None:
        """Mark it as resolved, or as open again."""
        top = self._top()
        top.attrib.pop("status", None)
        if done:
            top.set("status", "resolved")
        self.resolved = done

    def _top(self) -> etree._Element:
        """The first comment of the thread."""
        return next(self.element.iterancestors(NEW), self.element)


class PptxComments(DeckFile, Comments):
    """The comments of a PowerPoint presentation."""

    @property
    def comments(self) -> list[FileComment]:
        """The comments slide by slide."""
        authors = {
            element.get("id", ""): element.get("name", "")
            for kind, tag in (("commentAuthors", "p:cmAuthor"), ("authors", "p188:author"))
            for part in self.links().related(kind)
            for element in self.xml(part).iter(qn(tag))
        }
        found: list[FileComment] = []
        for number, slide in enumerate(self.content, 1):
            for part in self.links(slide).related("comments"):
                for element in self.xml(part).iter(OLD, NEW):
                    found.append(self._comment(f"slide {number}", part, element, authors))
        return found

    def _comment(
        self, where: str, part: str, element: etree._Element, authors: dict[str, str]
    ) -> OldComment | NewComment:
        author = authors.get(element.get("authorId", ""), "")
        made: OldComment | NewComment
        if element.tag == OLD:
            words = element.findtext(qn("p:text")) or ""
            made = OldComment(where, words, author, element.get("dt", ""))
        else:
            body = element.find(qn("p188:txBody"))
            lines = [] if body is None else [SlideText(p, "").text for p in body.iter(qn("a:p"))]
            made = NewComment(where, "\n".join(lines), author, element.get("created", ""))
            made.resolved = element.get("status") == "resolved"
            made.replies = [
                self._comment(where, part, r, authors) for r in element.iterdescendants(REPLY)
            ]
        made.file, made.part, made.element = self, part, element
        return made

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on a slide: "slide 3", or the slide of what `search` found."""
        slide = self.slide_part(at if isinstance(at, str) else at.where)
        if not fit(text).strip():
            raise OfficeError("a comment needs some words")
        if self.links().related("authors"):  # PowerPoint shows either old comments or new ones
            raise OfficeError(
                f"{self.path.name} has comments in the new format; add this one in PowerPoint"
            )
        person = self._person(signed(author))
        links = self.links(slide)
        if not links.related("comments"):
            data = f'<p:cmLst xmlns:p="{NAMES["p"]}"/>'.encode()
            links.add_part(
                "ppt/comments/comment{}.xml", data, _TYPE + "comments+xml", OFFICE + "comments"
            )
        root = self.xml(links.related("comments")[0])
        date, place = now().rstrip("Z") + ".000", {"x": "10", "y": str(10 + 100 * len(root))}
        names = {"authorId": person.get("id", ""), "dt": date, "idx": person.get("lastIdx", "")}
        element = make("p:cm", names)
        element.append(make("p:pos", place))
        element.append(make("p:text", text=text))
        root.append(element)

    def _person(self, name: str) -> etree._Element:
        """The entry of an author in the old list, with the number of the new comment."""
        links = self.links()
        if not links.related("commentAuthors"):
            data = f'<p:cmAuthorLst xmlns:p="{NAMES["p"]}"/>'.encode()
            kind = _TYPE + "commentAuthors+xml"
            links.add_part("ppt/commentAuthors.xml", data, kind, OFFICE + "commentAuthors")
        people = self.xml(links.related("commentAuthors")[0])
        person = next((p for p in people if p.get("name") == name), None)
        if person is None:
            number = str(max((int(p.get("id", "0")) for p in people), default=-1) + 1)
            entry = {"id": number, "name": name, "initials": _initials(name), "lastIdx": "0"}
            person = make("p:cmAuthor", entry | {"clrIdx": number})
            people.append(person)
        person.set("lastIdx", str(int(person.get("lastIdx", "0")) + 1))
        return person

    def author(self, name: str) -> str:
        """The id of an author in the new list, who is added when missing."""
        for part in self.links().related("authors"):
            people = self.xml(part)
            for person in people.iter(qn("p188:author")):
                if person.get("name") == name:
                    return person.get("id", "")
            entry = {"id": _guid(), "name": name, "initials": _initials(name)}
            people.append(make("p188:author", entry | {"userId": name, "providerId": "None"}))
            return entry["id"]
        raise OfficeError(f"{self.path.name} has threads but no list of the people in them")

    def take_out(self, part: str, element: etree._Element) -> None:
        """Take out a comment or an answer, and the parts and lists that are empty after that."""
        holder = element.getparent()
        if holder is None:
            return
        holder.remove(element)
        if holder.tag == qn("p188:replyLst"):
            if not len(holder) and (comment := holder.getparent()) is not None:
                comment.remove(holder)
            return
        left = 0
        for slide in self.content:
            links = self.links(slide)
            for name in links.related("comments"):
                if name == part and not len(holder):
                    links.drop_part(name)
                else:
                    left += 1
        if not left:
            self.links().drop("commentAuthors")
            self.links().drop("authors")


def _fill(element: etree._Element, text: str) -> None:
    """Give a comment of the new format these words."""
    fit(text)
    body = element.find(qn("p188:txBody"))
    if body is None:
        body = etree.SubElement(element, qn("p188:txBody"))
        etree.SubElement(body, qn("a:bodyPr"))
        etree.SubElement(body, qn("a:lstStyle"))
    for paragraph in body.findall(qn("a:p")):
        body.remove(paragraph)
    for line in text.split("\n"):
        paragraph = etree.SubElement(body, qn("a:p"))
        paragraph.append(SlideText(paragraph, "").new_run(line, None))


def _initials(name: str) -> str:
    return "".join(word[0] for word in name.split()).upper()


def _guid() -> str:
    return f"{{{uuid.uuid4()}}}".upper()
