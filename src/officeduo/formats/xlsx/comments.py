"""Comments in a workbook: notes, which stand alone, and threads, which have answers.

A note is in a list of its sheet, and its yellow box is in an old kind of drawing beside it. A
thread is in a list of its own. For old programs, a thread also leaves a note.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Iterator

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Comments, FileComment, now, signed
from officeduo.formats.contract import Found
from officeduo.formats.ooxml.relations import OFFICE
from officeduo.formats.ooxml.runs import put_words
from officeduo.formats.values import refuse_hidden
from officeduo.formats.xlsx.cells import BookFile
from officeduo.formats.xlsx.sheets import CellText, Sheet
from officeduo.formats.xml import NAMES, drop, fit, make, qn

NOTE, THREAD, TEXT = qn("x:comment"), qn("xtc:threadedComment"), qn("xtc:text")
_TYPE = "application/vnd.openxmlformats-officedocument."
_SPACES = (
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:x="urn:schemas-microsoft-com:office:excel"'
)
_BOXES = (
    f'<xml {_SPACES}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" '
    'path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>'
    '<v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>'
)
_BOX = (
    f"<v:shape {_SPACES} "
    'id="_x0000_s{id}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;'
    'margin-top:5pt;width:108pt;height:60pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" '
    'o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/>'
    '<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto">'
    '<div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/>'
    "<x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row>"
    "<x:Column>{column}</x:Column></x:ClientData></v:shape>"
)
_AFTER_BOXES = {  # what follows <legacyDrawing> in a sheet
    qn(f"x:{name}")
    for name in [
        "legacyDrawingHF",
        "drawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "tableParts",
        "extLst",
    ]
}


class Note(FileComment):
    """A note on a cell."""

    file: XlsxComments
    sheet: Sheet
    element: etree._Element

    def reword(self, text: str) -> None:
        """Give it other words, in the look of the program."""
        words = self.element.find(qn("x:text"))
        if words is None:
            words = etree.SubElement(self.element, qn("x:text"))
        words[:] = []
        put_words(etree.SubElement(etree.SubElement(words, qn("x:r")), qn("x:t")), text)
        self.text = text

    def remove(self) -> None:
        """Take it out, with its box."""
        self.file.clear(self.sheet, self.element.get("ref", ""))

    def reply(self, text: str, author: str = "") -> None:  # noqa: ARG002 the contract has it
        """Raise OfficeError: a note has no answers."""
        raise OfficeError(
            f"{self.where} has a note, not a thread, so nobody can answer {text!r} there"
        )

    def resolve(self, done: bool = True) -> None:  # noqa: ARG002 the contract has it
        """Raise OfficeError: a note cannot be resolved."""
        raise OfficeError(f"{self.where} has a note, not a thread, so it cannot be resolved")


class Thread(FileComment):
    """A comment with answers, or one of the answers."""

    file: XlsxComments
    sheet: Sheet
    element: etree._Element

    def reword(self, text: str) -> None:
        """Give it other words."""
        words = self.element.find(TEXT)
        if words is None:
            words = etree.SubElement(self.element, TEXT)
        words.text = fit(text)
        self.text = text

    def remove(self) -> None:
        """Take it out. The first one goes with its answers and the note that stands in for it."""
        if self.element.get("parentId"):
            parent = self.element.getparent()
            if parent is not None:
                parent.remove(self.element)
        else:
            self.file.clear(self.sheet, self.element.get("ref", ""))

    def reply(self, text: str, author: str = "") -> None:
        """Answer it. An answer to an answer belongs to the first comment."""
        first, name = self.element, signed(author)
        attributes = {
            "ref": first.get("ref", ""),
            "dT": now().rstrip("Z") + ".00",
            "personId": self.file.person(name),
            "id": _guid(),
            "parentId": first.get("parentId") or first.get("id", ""),
        }
        element = make("xtc:threadedComment", attributes)
        etree.SubElement(element, TEXT).text = fit(text)
        parent = first.getparent()
        if parent is not None:
            parent.append(element)
        made = Thread(self.where, text, name, attributes["dT"])
        made.file, made.sheet, made.element = self.file, self.sheet, element
        self.replies.append(made)

    def resolve(self, done: bool = True) -> None:
        """Mark it as resolved, or as open again."""
        self.element.set("done", "1" if done else "0")
        self.resolved = done


class XlsxComments(BookFile, Comments):
    """The comments of an Excel workbook."""

    @property
    def comments(self) -> list[FileComment]:
        """The comments sheet by sheet, and on a sheet row by row."""
        found: list[FileComment] = []
        for sheet in self.sheets.values():
            here: list[Note | Thread] = [*self._threads(sheet)]
            threaded = {comment.where for comment in here}
            here += [note for note in self._notes(sheet) if note.where not in threaded]
            here.sort(key=lambda comment: places.cell(comment.element.get("ref", "A1")))
            found += here
        return found

    def _threads(self, sheet: Sheet) -> list[Thread]:
        people = {
            person.get("id", ""): person.get("displayName", "")
            for part in self.links().related("person")
            for person in self.xml(part).iter(qn("xtc:person"))
        }
        by_id: dict[str, Thread] = {}
        top = []
        for element in self._elements(sheet, "threadedComment", THREAD):
            comment = Thread(
                f"{sheet.name}!{element.get('ref')}",
                element.findtext(TEXT) or "",
                people.get(element.get("personId", ""), ""),
                element.get("dT", ""),
                resolved=element.get("done") == "1",
            )
            comment.file, comment.sheet, comment.element = self, sheet, element
            by_id[element.get("id", "")] = comment
            first = by_id.get(element.get("parentId", ""))
            (top if first is None else first.replies).append(comment)
        return top

    def _notes(self, sheet: Sheet) -> Iterator[Note]:
        for part in self.links(sheet.part.name).related("comments"):
            authors = [e.text or "" for e in self.xml(part).iter(qn("x:author"))]
            for element in self.xml(part).iter(NOTE):
                words, number = element.find(qn("x:text")), int(element.get("authorId", "0"))
                note = Note(
                    f"{sheet.name}!{element.get('ref')}",
                    "" if words is None else CellText(words, "").text,
                    authors[number] if number < len(authors) else "",
                )
                note.file, note.sheet, note.element = self, sheet, element
                yield note

    def _elements(self, sheet: Sheet, kind: str, tag: str) -> list[etree._Element]:
        parts = self.links(sheet.part.name).related(kind)
        return [element for part in parts for element in self.xml(part).iter(tag)]

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Put a note on a cell: "Data!B2", or what `search` found. A note keeps no date."""
        name, area = places.find(at if isinstance(at, str) else at.where, list(self.sheets))
        if area is None or (area.top, area.left) != (area.bottom, area.right):
            raise OfficeError(f"{at!r} is not one cell")
        if not fit(text).strip():
            raise OfficeError("a comment needs some words")
        sheet, ref = self.sheets[name], places.address(area.top, area.left)
        refuse_hidden([[text]], area, sheet.merged())
        taken = self._elements(sheet, "comments", NOTE)
        taken += self._elements(sheet, "threadedComment", THREAD)
        if any(element.get("ref") == ref for element in taken):
            raise OfficeError(f"{name}!{ref} already has a comment, and a cell can have only one")
        links = self.links(sheet.part.name)
        if not links.related("comments"):
            data = f'<comments xmlns="{NAMES["x"]}"><authors/><commentList/></comments>'.encode()
            kind = _TYPE + "spreadsheetml.comments+xml"
            links.add_part("xl/comments{}.xml", data, kind, OFFICE + "comments")
        root = self.xml(links.related("comments")[0])
        authors, notes = root.find(qn("x:authors")), root.find(qn("x:commentList"))
        if authors is None or notes is None:
            raise OfficeError(f"the notes of the sheet {name!r} cannot be read")
        names, author = [e.text or "" for e in authors], signed(author)
        if author not in names:
            etree.SubElement(authors, qn("x:author")).text = author
            names.append(author)
        element = make("x:comment", {"ref": ref, "authorId": str(names.index(author))})
        notes.append(element)
        note = Note(f"{name}!{ref}", "", author)
        note.file, note.sheet, note.element = self, sheet, element
        note.reword(text)
        self._draw(sheet, area.top, area.left)

    def _draw(self, sheet: Sheet, row: int, column: int) -> None:
        """Add the box of a note to the old drawing of a sheet, which is made when it is missing."""
        links = self.links(sheet.part.name)
        if not links.related("vmlDrawing"):
            kind, name = _TYPE + "vmlDrawing", "xl/drawings/vmlDrawing{}.vml"
            _, link = links.add_part(name, _BOXES.encode(), kind, OFFICE + "vmlDrawing")
            pointer, root = make("x:legacyDrawing", {"r:id": link}), sheet.part.root
            after = next((child for child in root if child.tag in _AFTER_BOXES), None)
            if after is None:
                root.append(pointer)
            else:
                after.addprevious(pointer)
        drawing = self.xml(links.related("vmlDrawing")[0])
        ids = [re.fullmatch(r"_x0000_s(\d+)", e.get("id", "")) for e in drawing.iter(qn("v:shape"))]
        number = max((int(match[1]) for match in ids if match), default=1024) + 1
        drawing.append(etree.fromstring(_BOX.format(id=number, row=row - 1, column=column - 1)))

    def clear(self, sheet: Sheet, ref: str) -> None:
        """Take out the note and the thread of a cell, and the parts that are empty after that."""
        links = self.links(sheet.part.name)
        for kind, tag in (("threadedComment", THREAD), ("comments", NOTE)):
            for part in links.related(kind):
                root = self.xml(part)
                for element in list(root.iter(tag)):
                    if element.get("ref") == ref:
                        drop(element)
                if next(root.iter(tag), None) is None:
                    links.drop_part(part)
        for part in links.related("vmlDrawing"):
            self._clear_box(sheet, part, places.cell(ref))

    def _clear_box(self, sheet: Sheet, part: str, cell: tuple[int, int]) -> None:
        """Take out the box of a note, and its drawing when nothing is left on it."""
        drawing = self.xml(part)
        for shape in drawing.findall(qn("v:shape")):
            if _place_of(shape) == cell:
                drawing.remove(shape)
        if drawing.find(qn("v:shape")) is None:  # one with buttons stays
            for pointer in sheet.part.root.findall(qn("x:legacyDrawing")):
                sheet.part.root.remove(pointer)
            self.links(sheet.part.name).drop_part(part)

    def person(self, name: str) -> str:
        """The id of somebody in the list of people, who is added when missing."""
        for part in self.links().related("person"):
            people = self.xml(part)
            for person in people.iter(qn("xtc:person")):
                if person.get("displayName") == name:
                    return person.get("id", "")
            made = {"displayName": name, "id": _guid(), "userId": name, "providerId": "None"}
            people.append(make("xtc:person", made))
            return made["id"]
        raise OfficeError(f"{self.path.name} has threads but no list of the people in them")


def _guid() -> str:
    return f"{{{uuid.uuid4()}}}".upper()


def _place_of(shape: etree._Element) -> tuple[int, int] | None:
    """The cell, counted from 1, of the box of a note; None for another shape."""
    data = shape.find(qn("xvml:ClientData"))
    if data is None or data.get("ObjectType") != "Note":
        return None
    row, column = data.findtext(qn("xvml:Row")), data.findtext(qn("xvml:Column"))
    return int(row or -1) + 1, int(column or -1) + 1
