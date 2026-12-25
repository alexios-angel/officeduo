"""Word documents."""

from __future__ import annotations

from officeduo.formats.abilities import Picture, Pictures
from officeduo.formats.docx.changes import DocxChanges
from officeduo.formats.docx.comments import DocxComments
from officeduo.formats.docx.outline import DocxOutline
from officeduo.formats.docx.styles import DocxStyles
from officeduo.formats.docx.words import PARAGRAPH, WordFile
from officeduo.formats.ooxml.pictures import pictures_in


class DocxPictures(WordFile, Pictures):
    """The pictures of a Word document."""

    @property
    def pictures(self) -> list[Picture]:
        """The pictures of the text, the notes, the headers and the footers."""
        found: list[Picture] = []
        for part in self.content:
            places = {element: where for where, element in self.numbered(part)}
            found += pictures_in(
                self.xml(part),
                self.links(part),
                lambda picture, places=places: places[next(picture.iterancestors(PARAGRAPH))],
            )
        return found


class Docx(DocxComments, DocxChanges, DocxOutline, DocxStyles, DocxPictures):
    """A Word document, a template of one, or one with macros."""

    endings = (".docx", ".docm", ".dotx", ".dotm")
