"""What Word, Excel and PowerPoint files share."""

from __future__ import annotations

import warnings
from abc import abstractmethod
from collections.abc import MutableMapping
from typing import Any, BinaryIO, ClassVar

from lxml import etree

from officeduo.errors import OfficeError, SignatureWarning
from officeduo.formats import xml
from officeduo.formats.abilities import Properties, PropertyView, Xml
from officeduo.formats.contract import Format
from officeduo.formats.ooxml.relations import Links
from officeduo.formats.package import Package

_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
_CORE_TYPE = "application/vnd.openxmlformats-package.core-properties+xml"
_PROPERTIES = {
    "title": "dc:title",
    "subject": "dc:subject",
    "author": "dc:creator",
    "keywords": "cp:keywords",
    "description": "dc:description",
    "category": "cp:category",
    "last_modified_by": "cp:lastModifiedBy",
    "revision": "cp:revision",
    "created": "dcterms:created",
    "modified": "dcterms:modified",
}


class _CoreProperties(PropertyView):
    """The properties in docProps/core.xml."""

    def made(self, name: str, element: etree._Element) -> None:
        """Say that a new date is a date, as the standard wants."""
        if name in ("created", "modified"):
            element.set(xml.qn("xsi:type"), "dcterms:W3CDTF")


class OoxmlFile(Format, Properties, Xml):
    """A package of XML parts that point at each other."""

    folder: ClassVar[str]
    """The folder of the main part: "word", "xl" or "ppt"."""

    def load(self, file: BinaryIO) -> None:
        """Read the package and find its main part."""
        self.package = Package(file)
        links = Links(self.package, "").all() if "[Content_Types].xml" in self.package else []
        main = [link for link in links if link.kind == "officeDocument"]
        if main and "purl.oclc.org" in main[0].type:
            raise OfficeError(
                'it is in the "Strict" variant, which is not supported; save it as a normal file'
            )
        self.main = main[0].part if main else ""
        if not self.main.startswith(self.folder + "/") or self.main not in self.package:
            raise OfficeError(f"it is not a {self.kind} document")

    def dump(self, file: BinaryIO) -> None:
        """Write the package, and warn when that makes a signature void."""
        signed = any(name.startswith("_xmlsignatures/") for name in self.package.parts)
        if signed and self.package.changed:
            warnings.warn(
                f"{self.path.name} was signed; the signature is void after this change",
                SignatureWarning,
                stacklevel=4,
            )
        self.package.write(file)

    def links(self, source: str | None = None) -> Links:
        """The links of a part; of the main one when none is given."""
        return Links(self.package, self.main if source is None else source)

    @property
    @abstractmethod
    def content(self) -> list[str]:
        """The parts that a reader sees: the text, the sheets, the slides."""

    @property
    def properties(self) -> MutableMapping[str, str]:
        """Title, author and so on. They can be set and deleted."""
        found = self.links("").related("core-properties")
        names_of = {name: xml.qn(tag) for name, tag in _PROPERTIES.items()}
        root = self.package[found[0]].root if found else None

        def new_root() -> etree._Element:
            names = " ".join(f'xmlns:{p}="{xml.NAMES[p]}"' for p in ("cp", "dc", "dcterms", "xsi"))
            data = f"<cp:coreProperties {names}/>".encode()
            part, _ = self.links("").add_part("docProps/core.xml", data, _CORE_TYPE, _CORE)
            return part.root

        return _CoreProperties(names_of, root, new_root)

    @property
    def parts(self) -> list[str]:
        """The names of the files inside the document."""
        return list(self.package.parts)

    def xml(self, part: str) -> etree._Element:
        """The XML of a part. Changes to it are saved."""
        return self.package[part].root

    def xpath(self, path: str, part: str | None = None, **variables: Any) -> list[Any]:
        """What an XPath finds in one part, or in those with the text, the sheets or the slides."""
        names = self.content if part is None else [part]
        return [found for name in names for found in xml.xpath(self.xml(name), path, **variables)]
