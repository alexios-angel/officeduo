"""The slides of a PowerPoint file: their words and the speaker's notes."""

from __future__ import annotations

import re
from collections.abc import Iterator

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Slide, Slides
from officeduo.formats.ooxml import OoxmlFile
from officeduo.formats.ooxml.runs import SlideText, shown
from officeduo.formats.xml import qn

PARAGRAPH, SHAPE, PLACE = qn("a:p"), qn("p:sp"), qn("p:ph")
_TITLES = ("title", "ctrTitle")


class DeckFile(OoxmlFile):
    """The base of every part of `Pptx`."""

    folder, kind = "ppt", "presentation"

    @property
    def content(self) -> list[str]:
        """The parts with the slides, in their order."""
        links = self.links()
        slides = self.xml(self.main).iter(qn("p:sldId"))
        return [links.target(slide.get(qn("r:id"), "")).part for slide in slides]

    def slide_part(self, at: str) -> str:
        """The part of a slide that is named like "slide 3"."""
        match, parts = re.fullmatch(r"(?:slide )?(\d+)(?: notes)?", at), self.content
        if match is None or not 1 <= int(match[1]) <= len(parts):
            raise OfficeError(f"{at!r} is not a slide; there are slide 1 to slide {len(parts)}")
        return parts[int(match[1]) - 1]


class PptxSlides(DeckFile, Slides):
    """The slides of a PowerPoint presentation."""

    def pieces(self) -> Iterator[SlideText]:
        """Every paragraph of the shapes and tables of each slide, then of its notes."""
        for number, part in enumerate(self.content, 1):
            for element in shown(self.xml(part), PARAGRAPH):
                yield SlideText(element, f"slide {number}")
            body = self._notes(part)
            for element in [] if body is None else shown(body, PARAGRAPH):
                yield SlideText(element, f"slide {number} notes")

    @property
    def slides(self) -> list[Slide]:
        """The slides in order, with the words of each shape and table."""
        found = []
        for number, part in enumerate(self.content, 1):
            title, texts = "", []
            for holder in self.xml(part).iter(SHAPE, qn("a:tbl")):
                if next(holder.iterancestors(qn("mc:Fallback")), None) is not None:
                    continue
                words = _words(holder)
                place = holder.find(f".//{PLACE}") if holder.tag == SHAPE else None
                if place is not None and place.get("type") in _TITLES and not title:
                    title = words
                if words:
                    texts.append(words)
            body = self._notes(part)
            found.append(Slide(number, title, texts, "" if body is None else _words(body)))
        return found

    def set_notes(self, slide: int, text: str) -> None:
        """Give a slide, counted from 1, other speaker's notes. A page for notes must be there."""
        body = self._notes(self.slide_part(f"slide {slide}"))
        holder = None if body is None else body.find(qn("p:txBody"))
        if holder is None:
            raise OfficeError(
                f"slide {slide} has no page for notes, and only a program can make one: open it "
                "with officeduo.live and set the notes there"
            )
        for paragraph in holder.findall(PARAGRAPH):
            holder.remove(paragraph)
        for line in text.split("\n"):
            paragraph = etree.SubElement(holder, PARAGRAPH)
            if line:
                paragraph.append(SlideText(paragraph, "").new_run(line, None))

    def _notes(self, part: str) -> etree._Element | None:
        """The shape with the notes of a slide."""
        for page in self.links(part).related("notesSlide"):
            for shape in self.xml(page).iter(SHAPE):
                place = shape.find(f".//{PLACE}")
                if place is not None and place.get("type") == "body":
                    return shape
        return None


def _words(holder: etree._Element) -> str:
    return "\n".join(SlideText(p, "").text for p in shown(holder, PARAGRAPH)).strip("\n")
