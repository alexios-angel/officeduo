"""LibreOffice presentations."""

from __future__ import annotations

import re

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Slide, Slides, signed
from officeduo.formats.contract import Found
from officeduo.formats.odf.comments import OdfComments
from officeduo.formats.odf.file import fill
from officeduo.formats.odf.words import OdfText
from officeduo.formats.xml import NAMES, make, qn

PAGE, FRAME, NOTES = qn("draw:page"), qn("draw:frame"), qn("presentation:notes")
CLASS, BOX = qn("presentation:class"), qn("draw:text-box")


class Odp(OdfComments, Slides):
    """A LibreOffice presentation, or a template of one."""

    endings = (".odp", ".otp")
    kind = "presentation"

    def where(self, element: etree._Element) -> str:
        """The slide that something is on, or its notes."""
        inside = [element, *element.iterancestors()]
        page = next((e for e in inside if e.tag == PAGE), None)
        if page is None:
            return ""
        number = list(self.body.iter(PAGE)).index(page) + 1
        return f"slide {number}{' notes' if any(e.tag == NOTES for e in inside) else ''}"

    @property
    def slides(self) -> list[Slide]:
        """The slides in order, with the words of each shape."""
        return [self._slide(n, page) for n, page in enumerate(self.body.iter(PAGE), 1)]

    def _slide(self, number: int, page: etree._Element) -> Slide:
        texts: dict[etree._Element, list[str]] = {}
        for paragraph in self.paragraphs_in(page):
            shape = next(
                e
                for e in paragraph.iterancestors()
                if e.tag != BOX and etree.QName(e).namespace == NAMES["draw"]
            )
            texts.setdefault(shape, []).append(OdfText(paragraph, "").text)
        notes = _notes(page)
        said = "\n".join(texts.pop(notes, [])) if notes is not None else ""
        shown = {shape: "\n".join(lines) for shape, lines in texts.items() if any(lines)}
        title = next((words for s, words in shown.items() if s.get(CLASS) == "title"), "")
        return Slide(number, title, list(shown.values()), said)

    def _page(self, at: str) -> etree._Element:
        match, pages = re.fullmatch(r"(?:slide )?(\d+)(?: notes)?", at), list(self.body.iter(PAGE))
        if match is None or not 1 <= int(match[1]) <= len(pages):
            raise OfficeError(f"{at!r} is not a slide; there are slide 1 to slide {len(pages)}")
        return pages[int(match[1]) - 1]

    def set_notes(self, slide: int, text: str) -> None:
        """Give a slide, counted from 1, other speaker's notes."""
        page = self._page(f"slide {slide}")
        frame, holder = _notes(page), page.find(NOTES)
        if holder is None:
            holder = etree.SubElement(page, NOTES)
        if frame is None:
            place = {"svg:x": "2cm", "svg:y": "14cm", "svg:width": "17cm", "svg:height": "12cm"}
            frame = make("draw:frame", {"presentation:class": "notes", **place})
            holder.append(frame)
        box = frame.find(BOX)
        if box is None:
            box = etree.SubElement(frame, BOX)
        box[:] = []
        fill(box, text)

    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on a slide: "slide 3", or the slide of what `search` found."""
        page = self._page(at if isinstance(at, str) else at.where)
        note = self.new(text, signed(author))
        for name in ("svg:x", "svg:y"):
            note.set(qn(name), "1cm")
        page.insert(0, note)


def _notes(page: etree._Element) -> etree._Element | None:
    """The frame with the notes of a slide."""
    holder = page.find(NOTES)
    frames = [] if holder is None else list(holder.iter(FRAME))
    return next((frame for frame in frames if frame.get(CLASS) == "notes"), None)
