"""What every OpenDocument file has: a package, properties, and paragraphs."""

from __future__ import annotations

import warnings
from abc import abstractmethod
from collections.abc import Iterator, MutableMapping
from typing import Any, BinaryIO

from lxml import etree

from officeduo.errors import OfficeError, SignatureWarning
from officeduo.formats import xml
from officeduo.formats.abilities import Picture, Pictures, Properties, PropertyView, Xml
from officeduo.formats.contract import Format, Piece, Span
from officeduo.formats.odf.words import HEADING, NOTE, PARAGRAPH, Marks, OdfText
from officeduo.formats.package import Package
from officeduo.formats.xml import NAMES, fit, make, qn

CONTENT, META = "content.xml", "meta.xml"
_PROPERTIES = {  # in OpenDocument, dc:creator is who saved the file last
    "title": "dc:title",
    "subject": "dc:subject",
    "author": "meta:initial-creator",
    "keywords": "meta:keyword",
    "description": "dc:description",
    "last_modified_by": "dc:creator",
    "revision": "meta:editing-cycles",
    "created": "meta:creation-date",
    "modified": "dc:date",
}
_HIDDEN = (NOTE, qn("text:tracked-changes"))


class OdfPicture(Picture):
    """A picture in a frame. LibreOffice shows its two texts as title and description."""

    def __init__(self, where: str, frame: etree._Element, part: str) -> None:
        """`frame` is the `draw:frame` around it."""
        self.where, self.part, self._frame = where, part, frame
        self.name = frame.get(qn("draw:name"), "")

    @property
    def alt(self) -> str:
        """The words that a screen reader says instead of the picture. They can be set."""
        texts = (self._frame.findtext(qn(name)) for name in ("svg:desc", "svg:title"))
        return next(filter(None, texts), "")

    @alt.setter
    def alt(self, words: str) -> None:
        element = self._frame.find(qn("svg:desc"))
        if element is None:
            element = etree.SubElement(self._frame, qn("svg:desc"))
        element.text = fit(words)


class OdfFile(Format, Pictures, Properties, Xml):
    """The base of `Odt`, `Ods` and `Odp`."""

    marks: Marks | None = None
    """What tracked changes are made with, while the document is tracking."""

    def load(self, file: BinaryIO) -> None:
        """Read the package. Raise OfficeError when it holds another kind of document."""
        self.package = Package(file)
        if CONTENT not in self.package:
            raise OfficeError("it is not an OpenDocument file")
        manifest = "META-INF/manifest.xml"
        locked = qn("manifest:encryption-data")
        if manifest in self.package and self.xml(manifest).find(f".//{locked}") is not None:
            raise OfficeError("it is locked with a password; remove the password first")
        body = self.xml(CONTENT).find(qn("office:body"))
        found = None if body is None else body.find(qn(f"office:{self.kind}"))
        if found is None:
            raise OfficeError(f"it is not a {self.kind} document")

    def dump(self, file: BinaryIO) -> None:
        """Write the package, and warn when that makes a signature void."""
        if "META-INF/documentsignatures.xml" in self.package and self.package.changed:
            warnings.warn(
                f"{self.path.name} was signed; the signature is void after this change",
                SignatureWarning,
                stacklevel=4,
            )
        self.package.write(file)

    @property
    def body(self) -> etree._Element:
        """The element that holds the text, the sheets or the slides."""
        return next(self.xml(CONTENT).iter(qn(f"office:{self.kind}")))

    @property
    def parts(self) -> list[str]:
        """The names of the files inside the document."""
        return list(self.package.parts)

    def xml(self, part: str) -> etree._Element:
        """The XML of a part. Changes to it are saved."""
        return self.package[part].root

    def xpath(self, path: str, part: str | None = None, **variables: Any) -> list[Any]:
        """What an XPath finds in one part, or in the one with the document itself."""
        return xml.xpath(self.xml(part or CONTENT), path, **variables)

    @property
    def properties(self) -> MutableMapping[str, str]:
        """Title, author and so on. They can be set and deleted."""
        names = {name: qn(tag) for name, tag in _PROPERTIES.items()}
        root = self.xml(META).find(qn("office:meta")) if META in self.package else None
        return PropertyView(names, root, self._new_meta)

    def _new_meta(self) -> etree._Element:
        """The element for the properties, in a part of its own when that is missing."""
        if META not in self.package:
            spaces = " ".join(f'xmlns:{p}="{NAMES[p]}"' for p in ("office", "meta", "dc"))
            root = f'<office:document-meta {spaces} office:version="1.2"/>'
            self.package.add(META, root.encode())
            about = {"manifest:full-path": META, "manifest:media-type": "text/xml"}
            self.xml("META-INF/manifest.xml").append(make("manifest:file-entry", about))
        return etree.SubElement(self.xml(META), qn("office:meta"))

    @abstractmethod
    def where(self, element: etree._Element) -> str:
        """The place of something in the document, in words."""

    def paragraphs_in(self, root: etree._Element) -> Iterator[etree._Element]:
        """The paragraphs under an element that show, without those of comments."""
        for element in root.iter(PARAGRAPH, HEADING):
            if next(element.iterancestors(*_HIDDEN), None) is None:
                yield element

    def pieces(self) -> Iterator[Piece]:
        """Every paragraph, in the order of the file."""
        for element in self.paragraphs_in(self.body):
            yield OdfText(element, self.where(element), self.marks)

    @property
    def pictures(self) -> list[Picture]:
        """The pictures in the order of the file."""
        found: list[Picture] = []
        for frame in self.body.iter(qn("draw:frame")):
            image = frame.find(qn("draw:image"))
            if (
                image is not None and frame.find(qn("draw:object")) is None
            ):  # a chart has a picture too
                source = image.get(qn("xlink:href"), "").removeprefix("./")
                found.append(OdfPicture(self.where(frame), frame, source))
        return found


def words_in(holder: etree._Element) -> str:
    """The words of the paragraphs directly in a cell, a box or a comment, a line for each."""
    return "\n".join(OdfText(p, "").text for p in holder.iterchildren(PARAGRAPH, HEADING))


def fill(holder: etree._Element, text: str) -> None:
    """Give a cell, a box or a comment these words, a paragraph for each line."""
    fit(text)
    for paragraph in list(holder.iterchildren(PARAGRAPH, HEADING)):
        holder.remove(paragraph)
    for line in text.split("\n"):
        paragraph = etree.SubElement(holder, PARAGRAPH)
        OdfText(paragraph, "").write([Span(0, 0, line)])
