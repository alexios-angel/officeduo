"""Pictures in Word, Excel and PowerPoint files, and their alternative text."""

from __future__ import annotations

from collections.abc import Callable, Iterator

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Picture
from officeduo.formats.ooxml.relations import Links
from officeduo.formats.xml import fit, local, qn

_FRAMES = (qn("wp:inline"), qn("wp:anchor"))


class OoxmlPicture(Picture):
    """A picture. Its name and alternative text are attributes of one element."""

    def __init__(self, where: str, about: etree._Element, part: str) -> None:
        """`about` is the element that names the picture."""
        self.where, self.part, self._about = where, part, about
        self.name = about.get("name", "")

    @property
    def alt(self) -> str:
        """The words that a screen reader says instead of the picture. They can be set."""
        return self._about.get("descr", "")

    @alt.setter
    def alt(self, words: str) -> None:
        self._about.set("descr", fit(words))


def pictures_in(
    root: etree._Element, links: Links, where: Callable[[etree._Element], str]
) -> Iterator[OoxmlPicture]:
    """Every picture under an element. `where` says the place of one."""
    for blip in root.iter(qn("a:blip")):
        fill = blip.getparent()
        holder = None if fill is None else fill.getparent()
        if holder is None or local(holder) != "pic":  # the background of a shape is no picture
            continue
        if next(blip.iterancestors(qn("mc:Fallback")), None) is not None:  # the same picture again
            continue
        about = _about(holder)
        if about is not None:
            yield OoxmlPicture(where(holder), about, _source(blip, links))


def _about(picture: etree._Element) -> etree._Element | None:
    """The element with the name. In Word it belongs to the frame around the picture."""
    frame = next(picture.iterancestors(*_FRAMES), None)
    if frame is not None:
        return frame.find(qn("wp:docPr"))
    return next((e for e in picture.iter(etree.Element) if local(e) == "cNvPr"), None)


def _source(blip: etree._Element, links: Links) -> str:
    link_id = blip.get(qn("r:embed")) or blip.get(qn("r:link")) or ""
    try:
        return links.target(link_id).part
    except OfficeError:
        return ""
