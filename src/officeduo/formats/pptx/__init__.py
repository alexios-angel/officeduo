"""PowerPoint presentations."""

from __future__ import annotations

from officeduo.formats.abilities import Picture, Pictures
from officeduo.formats.ooxml.pictures import pictures_in
from officeduo.formats.pptx.comments import PptxComments
from officeduo.formats.pptx.slides import DeckFile, PptxSlides


class PptxPictures(DeckFile, Pictures):
    """The pictures of a PowerPoint presentation."""

    @property
    def pictures(self) -> list[Picture]:
        """The pictures slide by slide."""
        found: list[Picture] = []
        for number, part in enumerate(self.content, 1):
            where = f"slide {number}"
            found += pictures_in(self.xml(part), self.links(part), lambda _, where=where: where)
        return found


class Pptx(PptxSlides, PptxComments, PptxPictures):
    """A PowerPoint presentation, a template or a show, or one with macros."""

    endings = (".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm")
