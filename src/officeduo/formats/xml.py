"""Reading XML that a stranger wrote, and finding things in it."""

from __future__ import annotations

import io
import re
from collections.abc import Iterator
from typing import IO, Any
from xml.parsers import expat

from lxml import etree

from officeduo.errors import OfficeError, UnsafeFile

_OPEN = "http://schemas.openxmlformats.org/"
_ODF = "urn:oasis:names:tc:opendocument:xmlns:"
NAMES = {
    "w": _OPEN + "wordprocessingml/2006/main",
    "x": _OPEN + "spreadsheetml/2006/main",
    "p": _OPEN + "presentationml/2006/main",
    "a": _OPEN + "drawingml/2006/main",
    "pic": _OPEN + "drawingml/2006/picture",
    "c": _OPEN + "drawingml/2006/chart",
    "wp": _OPEN + "drawingml/2006/wordprocessingDrawing",
    "xdr": _OPEN + "drawingml/2006/spreadsheetDrawing",
    "r": _OPEN + "officeDocument/2006/relationships",
    "rel": _OPEN + "package/2006/relationships",
    "ct": _OPEN + "package/2006/content-types",
    "cp": _OPEN + "package/2006/metadata/core-properties",
    "m": _OPEN + "officeDocument/2006/math",
    "mc": _OPEN + "markup-compatibility/2006",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "xvml": "urn:schemas-microsoft-com:office:excel",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "xtc": "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
    "p188": "http://schemas.microsoft.com/office/powerpoint/2018/8/main",
    "xlink": "http://www.w3.org/1999/xlink",
    "office": _ODF + "office:1.0",
    "text": _ODF + "text:1.0",
    "table": _ODF + "table:1.0",
    "draw": _ODF + "drawing:1.0",
    "presentation": _ODF + "presentation:1.0",
    "style": _ODF + "style:1.0",
    "meta": _ODF + "meta:1.0",
    "svg": _ODF + "svg-compatible:1.0",
    "manifest": _ODF + "manifest:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
}
"""The prefixes that `xpath` knows."""

SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_SAFE: dict[str, Any] = {"resolve_entities": False, "no_network": True, "load_dtd": False}


_NOT_IN_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def fit(words: str) -> str:
    """Give the words back, or raise OfficeError when XML has no place for one of their signs."""
    found = _NOT_IN_XML.search(words)
    if found:
        raise OfficeError(f"a document cannot hold the sign {found[0]!r}, which is no letter")
    return words


def qn(name: str) -> str:
    """A name with its namespace, as lxml writes it: "w:p" is "{http://...}p"."""
    prefix, _, local = name.partition(":")
    return f"{{{NAMES[prefix]}}}{local}"


def local(element: etree._Element) -> str:
    """The name of an element without its namespace."""
    return etree.QName(element).localname


def make(
    name: str, attributes: dict[str, str] | None = None, text: str | None = None
) -> etree._Element:
    """A new element. Names have prefixes, in the attributes too: make("w:ins", {"w:id": "1"})."""
    prefix = name.partition(":")[0]
    element = etree.Element(qn(name), nsmap={prefix: NAMES[prefix]})
    for key, value in (attributes or {}).items():
        element.set(qn(key) if ":" in key else key, fit(value))
    element.text = None if text is None else fit(text)
    return element


class _Enough(Exception):
    """The root element has begun: nothing that declares an entity can come after it."""


def refuse_declarations(file: IO[bytes], name: str) -> None:
    """Refuse XML that declares entities: the way small files grow huge, or read other files."""

    def declares(_root: str, _system: str | None, _public: str | None, own: int) -> None:
        if own:
            raise UnsafeFile(f"{name} declares entities of its own; that is not safe to open")

    def begins(_name: str, _attributes: dict[str, str]) -> None:
        raise _Enough

    reader = expat.ParserCreate()
    reader.StartDoctypeDeclHandler, reader.StartElementHandler = declares, begins
    try:
        while data := file.read(4096):
            reader.Parse(data, False)
        reader.Parse(b"", True)  # expat may still hold back a declaration that it has read
    except _Enough:
        return
    except expat.ExpatError as error:
        raise OfficeError(f"{name} is not XML that can be read: {error}") from None


def parse(data: bytes, name: str) -> etree._Element:
    """The root element of some XML. `name` is for the error."""
    refuse_declarations(io.BytesIO(data), name)
    try:
        # Without `huge_tree`, lxml refuses a text of more than 10 MB. The package has a limit.
        return etree.fromstring(data, etree.XMLParser(huge_tree=True, **_SAFE))
    except etree.XMLSyntaxError as error:
        raise OfficeError(f"{name} is not XML that can be read: {error}") from None


def stream(data: bytes, name: str, tag: str) -> Iterator[etree._Element]:
    """Each element with this tag, one after the other, without keeping the ones before."""
    refuse_declarations(io.BytesIO(data), name)
    try:
        for _, element in etree.iterparse(io.BytesIO(data), tag=tag, huge_tree=True, **_SAFE):
            yield element
            element.clear()
            parent = element.getparent()
            while parent is not None and element.getprevious() is not None:
                del parent[0]
    except etree.XMLSyntaxError as error:
        raise OfficeError(f"{name} is not XML that can be read: {error}") from None


def xpath(node: etree._Element, path: str, **variables: Any) -> list[Any]:
    """What an XPath finds from this element: elements, texts, or one number or truth value.

    The prefixes in `NAMES` work, `$name` is one of the `variables`, and `re:test(text, pattern)` is
    a regular expression.
    """
    known = NAMES | {"re": "http://exslt.org/regular-expressions"}
    try:
        found = node.xpath(path, namespaces=known, **variables)
    except etree.XPathError as error:
        raise OfficeError(f"{path!r} is not an XPath that works here: {error}") from None
    return found if isinstance(found, list) else [found]


def drop(element: etree._Element) -> None:
    """Take an element out, and leave the text that follows it."""
    parent, tail = element.getparent(), element.tail
    if parent is None:
        return
    if tail:
        before = element.getprevious()
        if before is None:
            parent.text = (parent.text or "") + tail
        else:
            before.tail = (before.tail or "") + tail
    parent.remove(element)
