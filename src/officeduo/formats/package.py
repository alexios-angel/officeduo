"""A zip of parts, as every office file is. Safe to open, and exact to write."""

from __future__ import annotations

import zipfile
import zlib
from collections import Counter
from hashlib import blake2b
from pathlib import Path
from typing import BinaryIO
from xml.parsers import expat

from lxml import etree

from officeduo import settings
from officeduo.errors import OfficeError, UnsafeFile
from officeduo.formats import xml
from officeduo.formats.files import ZIP, refuse_disguised


class _Seal:
    """A file that keeps only a short mark of what is written to it."""

    def __init__(self) -> None:
        self.mark = blake2b(digest_size=16)

    def write(self, data: bytes) -> int:
        self.mark.update(data)
        return len(data)


def _seal(root: etree._Element) -> bytes:
    """Two trees with the same seal say the same."""
    seal = _Seal()
    root.getroottree().write(seal, encoding="UTF-8")
    return seal.mark.digest()


class Part:
    """One file inside the package. Its XML is parsed when it is first asked for."""

    def __init__(self, entry: zipfile.ZipInfo, data: bytes) -> None:
        """Keep the bytes as they were read, and how they were packed."""
        self.entry, self.data = entry, data
        self._root: etree._Element | None = None
        self._sealed = b""

    @property
    def name(self) -> str:
        """The path inside the package."""
        return self.entry.filename

    @property
    def root(self) -> etree._Element:
        """The XML, to read and to change."""
        if self._root is None:
            self._root = xml.parse(self.data, self.name)
            self._sealed = _seal(self._root)
        return self._root

    @property
    def parsed(self) -> bool:
        """Whether somebody has asked for the XML."""
        return self._root is not None

    @property
    def changed(self) -> bool:
        """Whether the XML says something else than when it was read."""
        return self._root is not None and _seal(self._root) != self._sealed

    def output(self) -> bytes:
        """The bytes as they were read, or the XML written again when it was changed."""
        if self._root is None or not self.changed:
            return self.data
        tree = self._root.getroottree()
        return etree.tostring(
            tree,
            xml_declaration=True,
            encoding=tree.docinfo.encoding or "UTF-8",
            standalone=tree.docinfo.standalone,
        )


def check(archive: zipfile.ZipFile) -> None:
    """Refuse a package that could do harm.

    zipfile never gives more bytes than an entry declares, so the declared sizes can be trusted.
    """
    entries = archive.infolist()
    allowed, size = (
        settings.load().max_unpacked_mb,
        sum(entry.file_size for entry in entries) / 2**20,
    )
    if size > allowed:
        raise UnsafeFile(
            f"it unpacks to {size:,.0f} MB, and {allowed:,.0f} MB are allowed; if you trust it, "
            "set OFFICEDUO_MAX_UNPACKED_MB to a higher number"
        )
    for name, times in Counter(entry.filename for entry in entries).items():
        if times > 1:
            raise UnsafeFile(f"it holds {name!r} twice, so programs may disagree on what is in it")
    for entry in entries:
        name = entry.filename
        if name.startswith("/") or "\\" in name or ":" in name or ".." in name.split("/"):
            raise UnsafeFile(f"it holds a file with the path {name!r}, outside the document")
        if entry.flag_bits & 1:
            raise OfficeError("it is locked with a password; remove the password first")


def refuse_unsafe(path: Path) -> None:
    """Look at a file before a program opens it. What is no zip is left to the program."""
    if zipfile.is_zipfile(path):
        try:
            with zipfile.ZipFile(path) as archive:
                check(archive)
                for entry in archive.infolist():
                    if entry.file_size and entry.filename.lower().endswith((".xml", ".rels")):
                        with archive.open(entry) as part:
                            xml.refuse_declarations(part, entry.filename)
        except (zipfile.BadZipFile, NotImplementedError, EOFError, zlib.error) as error:
            raise OfficeError(f"{path.name} cannot be read: {error}") from None


def refuse_broken(path: Path) -> None:
    """Raise OfficeError when a file that a program wrote cannot be read whole."""
    refuse_disguised(path)
    if not zipfile.is_zipfile(path):
        with path.open("rb") as file:
            if file.read(4) == ZIP:
                raise OfficeError("its end is missing")
        return
    name = path.name
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                with archive.open(name) as part:
                    if name.lower().endswith((".xml", ".rels")):
                        expat.ParserCreate(namespace_separator=" ").ParseFile(part)
                    else:
                        while part.read(2**20):  # at its end, zipfile compares the check sum
                            pass
    except (zipfile.BadZipFile, NotImplementedError, EOFError, zlib.error) as error:
        raise OfficeError(f"it cannot be read: {error}") from None
    except expat.ExpatError as error:
        raise OfficeError(f"{name} is not XML that can be read: {error}") from None


class Package:
    """The parts of a file by name, in their order."""

    def __init__(self, file: BinaryIO) -> None:
        """Read every part. Raise OfficeError when this is no package, or not a safe one."""
        try:
            with zipfile.ZipFile(file) as archive:
                check(archive)
                entries = archive.infolist()
                self.parts = {entry.filename: Part(entry, archive.read(entry)) for entry in entries}
                self.comment = archive.comment
        except (zipfile.BadZipFile, EOFError, NotImplementedError, OSError) as error:
            raise OfficeError(f"it is not a package that can be read: {error}") from None
        self._names = list(self.parts)

    def __contains__(self, name: str) -> bool:
        """Say whether there is a part with this name."""
        return name in self.parts

    def __getitem__(self, name: str) -> Part:
        """Give a part, or raise OfficeError."""
        if name not in self.parts:
            raise OfficeError(f"there is no part {name!r}")
        return self.parts[name]

    @property
    def changed(self) -> bool:
        """Whether a part was added, taken out or changed."""
        return list(self.parts) != self._names or any(part.changed for part in self.parts.values())

    def add(self, name: str, data: bytes) -> Part:
        """Add a part at the end."""
        entry = zipfile.ZipInfo(name)
        entry.compress_type = zipfile.ZIP_DEFLATED
        self.parts[name] = Part(entry, data)
        return self.parts[name]

    def remove(self, name: str) -> None:
        """Take a part out. Nothing happens when it is not there."""
        self.parts.pop(name, None)

    def write(self, file: BinaryIO) -> None:
        """Write the parts in their order, each packed the way it was."""
        with zipfile.ZipFile(file, "w") as archive:
            archive.comment = self.comment
            for part in self.parts.values():
                archive.writestr(part.entry, part.output(), compress_type=part.entry.compress_type)
