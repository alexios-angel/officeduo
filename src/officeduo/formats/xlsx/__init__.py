"""Excel workbooks."""

from __future__ import annotations

from lxml import etree

from officeduo import places
from officeduo.formats.abilities import Picture, Pictures
from officeduo.formats.ooxml.pictures import pictures_in
from officeduo.formats.xlsx.cells import BookFile, XlsxCells
from officeduo.formats.xlsx.comments import XlsxComments
from officeduo.formats.xml import qn

_ANCHORS = (qn("xdr:twoCellAnchor"), qn("xdr:oneCellAnchor"))


class XlsxPictures(BookFile, Pictures):
    """The pictures of an Excel workbook."""

    @property
    def pictures(self) -> list[Picture]:
        """The pictures sheet by sheet. Their place is the cell under their first corner."""
        found: list[Picture] = []
        for sheet in self.sheets.values():
            for part in self.links(sheet.part.name).related("drawing"):
                found += pictures_in(
                    self.xml(part),
                    self.links(part),
                    lambda picture, name=sheet.name: f"{name}{_corner(picture)}",
                )
        return found


def _corner(picture: etree._Element) -> str:
    anchor = next(picture.iterancestors(*_ANCHORS), None)
    start = None if anchor is None else anchor.find(qn("xdr:from"))
    if start is None:
        return ""
    row, column = start.findtext(qn("xdr:row")), start.findtext(qn("xdr:col"))
    return f"!{places.address(int(row or 0) + 1, int(column or 0) + 1)}"


class Xlsx(XlsxCells, XlsxComments, XlsxPictures):
    """An Excel workbook, a template of one, or one with macros."""

    endings = (".xlsx", ".xlsm", ".xltx", ".xltm")
