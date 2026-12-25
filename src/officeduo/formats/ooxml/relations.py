"""How the parts of a package point at each other, and what kind of data each part holds."""

from __future__ import annotations

import posixpath
from dataclasses import dataclass

from lxml import etree

from officeduo.errors import OfficeError
from officeduo.formats.package import Package, Part
from officeduo.formats.xml import NAMES, make, qn

OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_TYPES = "[Content_Types].xml"


@dataclass(frozen=True)
class Link:
    """One relationship: from its owner to a part, or to an address outside."""

    element: etree._Element
    base: str

    @property
    def id(self) -> str:
        """The name that the owner uses for it: "rId3"."""
        return self.element.get("Id", "")

    @property
    def type(self) -> str:
        """The kind of link, as a long address."""
        return self.element.get("Type", "")

    @property
    def kind(self) -> str:
        """The last word of the type: "comments", "image"."""
        return self.type.rpartition("/")[2]

    @property
    def external(self) -> bool:
        """Whether it leads out of the file."""
        return self.element.get("TargetMode") == "External"

    @property
    def part(self) -> str:
        """The part it leads to, or the address when it leads out of the file."""
        target = self.element.get("Target", "")
        if self.external:
            return target
        return posixpath.normpath(posixpath.join("/" + self.base, target)).lstrip("/")


class Links:
    """The links of one part. The source "" stands for the package itself."""

    def __init__(self, package: Package, source: str) -> None:
        """Nothing is read or made before it is asked for."""
        self.package, self.source = package, source
        self.base, name = posixpath.split(source)
        self.name = posixpath.join(self.base, "_rels", f"{name}.rels")

    def all(self) -> list[Link]:
        """Every link, in the order of the file."""
        if self.name not in self.package:
            return []
        return [
            Link(e, self.base) for e in self.package[self.name].root.iter(qn("rel:Relationship"))
        ]

    def related(self, kind: str) -> list[str]:
        """The parts that links of this kind lead to: related("comments")."""
        return [
            link.part
            for link in self.all()
            if link.kind == kind and not link.external and link.part in self.package
        ]

    def target(self, link_id: str) -> Link:
        """The link with this id. Raise OfficeError when there is none."""
        for link in self.all():
            if link.id == link_id:
                return link
        raise OfficeError(f"{self.source} points at {link_id!r}, which it does not define")

    def add(self, part: str, link_type: str) -> str:
        """Link to a part that is there; gives the id of the link."""
        if self.name not in self.package:
            self.package.add(self.name, f'<Relationships xmlns="{NAMES["rel"]}"/>'.encode())
        root = self.package[self.name].root
        taken = {link.id for link in self.all()}
        link_id = next(f"rId{n}" for n in range(1, len(taken) + 2) if f"rId{n}" not in taken)
        target = posixpath.relpath("/" + part, "/" + self.base)
        root.append(make("rel:Relationship", {"Id": link_id, "Type": link_type, "Target": target}))
        return link_id

    def add_part(
        self, name: str, data: bytes, content_type: str, link_type: str
    ) -> tuple[Part, str]:
        """Add a part, say what it holds, and link to it; gives the part and the id of the link.

        A `{}` in the name becomes the first free number.
        """
        if "{}" in name:
            count = len(self.package.parts) + 2
            name = next(
                name.format(n) for n in range(1, count) if name.format(n) not in self.package
            )
        part = self.package.add(name, data)
        types = self.package[_TYPES].root
        types.append(make("ct:Override", {"PartName": "/" + name, "ContentType": content_type}))
        return part, self.add(name, link_type)

    def drop(self, kind: str) -> None:
        """Take out the links of this kind, and the parts that they lead to."""
        for name in self.related(kind):
            self.drop_part(name)

    def drop_part(self, name: str) -> None:
        """Take out one part, its own links, the link to it, and the note of what it holds."""
        for link in self.all():
            if link.part == name and not link.external:
                parent = link.element.getparent()
                if parent is not None:
                    parent.remove(link.element)
        self.package.remove(Links(self.package, name).name)
        self.package.remove(name)
        types = self.package[_TYPES].root
        for entry in types.findall(qn("ct:Override")):
            if entry.get("PartName") == "/" + name:
                types.remove(entry)
