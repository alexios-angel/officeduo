"""What differs between two files of one kind."""

from __future__ import annotations

import re
from collections.abc import Iterator, Sequence
from difflib import SequenceMatcher
from itertools import zip_longest
from typing import Any, NamedTuple

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Cells, Changes, Comments, Pictures, Properties, Xml
from officeduo.formats.contract import Format

_GIVEN_ANEW = re.compile(  # attributes that programs number again at every save
    r"(?i:rsid.*|(para|text|durable|anchor|edit|unique)id|id|embed)"
)
_IDS = {"nsid", "tmpl", "axId", "crossAx", "uniqueId"}
_SAVED = {"last_modified_by", "revision", "modified"}
"""Properties that say who saved the file and when, and nothing about the document."""


class Difference(NamedTuple):
    """One thing that differs: what it is, where, and how it is in both. None: it is not there."""

    what: str
    where: str
    first: str | None
    second: str | None


def compare(first: Format, second: Format) -> list[Difference]:
    """What differs between two files: words, formulas, comments, tracked changes and so on.

    A part is named when its XML differs in more than the numbers that programs give anew at each
    save. So a part alone, without a difference in its words, means another look.
    """
    if first.kind != second.kind:
        raise OfficeError(f"{first.path.name} and {second.path.name} are of different kinds")
    return [
        *(_cells(first, second) if _both(first, second, Cells) else _text(first, second)),
        *(difference for what in _FACTS for difference in _listed(what, first, second)),
        *(_properties(first, second) if _both(first, second, Properties) else ()),
        *(_parts(first, second) if type(first) is type(second) and isinstance(first, Xml) else ()),
    ]


def _both(first: Format, second: Format, ability: type) -> bool:
    return isinstance(first, ability) and isinstance(second, ability)


def _aligned(
    what: str, first: Sequence[tuple[str, str]], second: Sequence[tuple[str, str]]
) -> Iterator[Difference]:
    """Differences of two lists of (place, words). What is alike is found although it moved up."""
    words = [text for _, text in first], [text for _, text in second]
    # slow for tens of thousands of paragraphs that all differ
    for kind, a, b, c, d in SequenceMatcher(None, *words, autojunk=False).get_opcodes():
        if kind == "equal":
            continue
        for was, now in zip_longest(first[a:b], second[c:d]):
            where = (now or was or ("", ""))[0]
            yield Difference(what, where, was and was[1], now and now[1])


def _text(first: Format, second: Format) -> Iterator[Difference]:
    pieces = ([(p.where, p.text) for p in document.pieces()] for document in (first, second))
    yield from _aligned("text", *pieces)


def _cells(first: Any, second: Any) -> Iterator[Difference]:
    """Compare cell by cell: the formula where there is one, else the value."""
    for name in dict.fromkeys([*first.sheet_names, *second.sheet_names]):
        if name not in first.sheet_names or name not in second.sheet_names:
            there = name in first.sheet_names
            yield Difference("sheet", name, name if there else None, None if there else name)
            continue
        sheets = (_shown(document, name) for document in (first, second))
        for row, rows in enumerate(zip_longest(*sheets, fillvalue=()), 1):
            for column, (was, now) in enumerate(zip_longest(*rows), 1):
                if was != now:
                    where = f"{name}!{places.address(row, column)}"
                    yield Difference("cell", where, was, now)


def _shown(document: Cells, sheet: str) -> Iterator[list[str | None]]:
    """The rows of a sheet: formulas, values as text, None for an empty cell."""
    both = zip_longest(document.read(sheet), document.formulas(sheet), fillvalue=())
    for values, formulas in both:
        pairs = zip_longest(values, formulas)
        yield [formula or (None if value in (None, "") else str(value)) for value, formula in pairs]


def _comments(document: Comments) -> list[tuple[str, str]]:
    found = []
    for comment in document.comments:
        done = " (resolved)" if comment.resolved else ""
        said = (f"{c.author}: {c.text}" for c in (comment, *comment.replies))
        found.append((comment.where, "\n".join(said) + done))
    return found


def _changes(document: Changes) -> list[tuple[str, str]]:
    return [(c.where, f"{c.author} {c.kind}: {c.text}") for c in document.changes]


def _pictures(document: Pictures) -> list[tuple[str, str]]:
    return [(p.where, f"{p.name}: {p.alt or 'no alternative text'}") for p in document.pictures]


_FACTS: dict[str, tuple[type, Any]] = {
    "comment": (Comments, _comments),
    "change": (Changes, _changes),
    "picture": (Pictures, _pictures),
}


def _listed(what: str, first: Format, second: Format) -> Iterator[Difference]:
    ability, facts = _FACTS[what]
    if _both(first, second, ability):
        yield from _aligned(what, facts(first), facts(second))


def _properties(first: Any, second: Any) -> Iterator[Difference]:
    one, other = dict(first.properties), dict(second.properties)
    for name in dict.fromkeys([*one, *other]):
        if one.get(name) != other.get(name) and name not in _SAVED:
            yield Difference("property", name, one.get(name), other.get(name))


def _parts(first: Any, second: Any) -> Iterator[Difference]:
    one, other = first.package, second.package
    for name in dict.fromkeys([*one.parts, *other.parts]):
        if name.startswith("docProps/") or name == "meta.xml":
            continue
        if name not in one or name not in other:
            yield Difference("part", name, *("there" if name in p else None for p in (one, other)))
        elif _steady(one[name].output()) != _steady(other[name].output()):
            yield Difference("part", name, "differs", "differs")


def _steady(data: bytes) -> bytes:
    """An XML part without what programs number anew at each save. Other data stays as it is."""
    try:
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, huge_tree=True))
    except etree.XMLSyntaxError:
        return data
    for element in root.iter("*"):
        ids = etree.QName(element).localname in _IDS
        for name in list(element.attrib):
            last = etree.QName(name).localname
            if _GIVEN_ANEW.fullmatch(last) or (ids and last == "val"):
                del element.attrib[name]
    return etree.tostring(root, method="c14n")
