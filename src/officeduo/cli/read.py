"""Commands that only read files: info, text, search, xpath, compare."""

from __future__ import annotations

import argparse
import re
from collections.abc import Iterator
from pathlib import Path
from typing import Any

from lxml import etree

import officeduo
from officeduo.cli.show import add_json, command, each, filled, one_line, path, show
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Cells, Changes, Comments, Pictures, Properties, Slides, Xml
from officeduo.formats.compare import Difference
from officeduo.formats.contract import Format

_MACROS = ("vbaproject.bin", "basic/", "scripts/")
_SIGNATURES = ("_xmlsignatures/", "meta-inf/documentsignatures.xml")


def add(commands: Any) -> None:
    """Add the commands of this file."""
    made = command(
        commands, "info", "say what is in a file, without its words", "info report.docx", info
    )
    made.add_argument("files", nargs="+", type=path, metavar="FILE")
    add_json(made)

    made = command(commands, "text", "print the words of a file", "text report.docx --where", text)
    made.add_argument("file", type=path, metavar="FILE")
    made.add_argument("--where", action="store_true", help="put the place before each line")
    add_json(made)

    about = "list the places with some words; large and small letters count"
    made = command(commands, "search", about, "search teh *.docx *.xlsx", search)
    made.add_argument("words", type=filled, metavar="WORDS")
    made.add_argument("files", nargs="+", type=path, metavar="FILE")
    add_regex(made)
    add_json(made)

    about = "list what an XPath finds in the XML of a file"
    made = command(commands, "xpath", about, "xpath report.docx '//w:tbl' --json", xpath)
    made.add_argument("file", type=path, metavar="FILE")
    made.add_argument("path", type=filled, metavar="PATH")
    made.add_argument(
        "--part",
        type=filled,
        metavar="NAME",
        help="look only in this part, such as word/styles.xml; "
        "without this, in those with the text, the sheets or the slides",
    )
    add_json(made)

    about = "list what differs between two files of one kind"
    made = command(commands, "compare", about, "compare old.docx new.docx", compare)
    made.add_argument("first", type=path, metavar="FIRST")
    made.add_argument("second", type=path, metavar="SECOND")
    add_json(made)


def add_regex(made: argparse.ArgumentParser) -> None:
    """Add --regex."""
    about = "the words are a regular expression; (?i) at its start: large or small letters"
    made.add_argument("--regex", action="store_true", help=about)


def wanted(options: argparse.Namespace, words: str) -> str | re.Pattern[str]:
    """What to look for. A regular expression with a mistake is wrong usage."""
    try:
        return re.compile(words) if options.regex else words
    except re.error as error:
        return options.parser.error(f"{words!r} is not a regular expression: {error}")


def info(options: argparse.Namespace) -> int:
    """Print the facts of each file."""
    found: list[dict[str, Any]] = []
    well = each(options.files, lambda file: found.append(_facts(file, officeduo.open(file))))
    show(options, found, (line for facts in found for line in _described(facts)))
    return 0 if well else 1


def _facts(file: Path, document: Format) -> dict[str, Any]:
    facts: dict[str, Any] = {"file": str(file), "kind": document.kind}
    facts["words"] = len(document.text.split())
    if isinstance(document, Cells):
        facts["sheets"] = document.sheet_names
    if isinstance(document, Slides):
        facts["slides"] = len(document.slides)
    if isinstance(document, Comments):
        comments = document.comments
        facts["comments"] = sum(1 + len(comment.replies) for comment in comments)
    if isinstance(document, Changes):
        facts["changes"] = len(document.changes)
    if isinstance(document, Pictures):
        pictures = document.pictures
        facts["pictures"] = len(pictures)
        facts["pictures without alternative text"] = [p.where for p in pictures if not p.alt]
    if isinstance(document, Xml):
        parts = [name.lower() for name in document.parts]
        facts["macros"] = any(word in name for name in parts for word in _MACROS)
        facts["signed"] = any(name.startswith(_SIGNATURES) for name in parts)
    if isinstance(document, Properties):
        facts["properties"] = dict(document.properties)
    return facts


def _described(facts: dict[str, Any]) -> Iterator[str]:
    yield facts["file"]
    for name, value in facts.items():
        if isinstance(value, dict):
            yield from (f"  {key}: {one_line(words)}" for key, words in value.items() if words)
        elif isinstance(value, bool):
            yield f"  {name}: {'yes' if value else 'no'}"
        elif isinstance(value, list):
            yield f"  {name}: {', '.join(value) or 'none'}"
        elif name != "file":
            yield f"  {name}: {value}"


def text(options: argparse.Namespace) -> int:
    """Print the words."""
    pieces = [(piece.where, piece.text) for piece in officeduo.open(options.file).pieces()]
    facts = [{"where": where, "text": words} for where, words in pieces]
    lines = (f"{where}: {one_line(words)}" if options.where else words for where, words in pieces)
    show(options, facts, lines)
    return 0


def search(options: argparse.Namespace) -> int:
    """Print each place."""
    what, found = wanted(options, options.words), []

    def look(file: Path) -> None:
        for where, match in officeduo.open(file).search(what):
            facts = {"file": str(file), "where": where, "found": match.group()}
            found.append({**facts, "text": match.string})

    well = each(options.files, look)
    show(options, found, (f"{f['file']}: {f['where']}: {one_line(f['text'])}" for f in found))
    return 0 if well and found else 1


def xpath(options: argparse.Namespace) -> int:
    """Print what was found: elements as XML, attributes and texts as they are."""
    document = officeduo.open(options.file)
    if not isinstance(document, Xml):
        raise OfficeError(f"{options.file.name} has no XML inside")
    found = document.xpath(options.path, options.part)
    values = [_value(one) for one in (found if isinstance(found, list) else [found])]
    show(options, values, (str(value) for value in values))
    return 0 if values else 1


def _value(found: Any) -> Any:
    if isinstance(found, etree._Element):
        return etree.tostring(found, encoding="unicode", with_tail=False)
    return found if isinstance(found, bool | float) else str(found)


def compare(options: argparse.Namespace) -> int:
    """Print each difference."""
    found = officeduo.compare(options.first, options.second)
    show(options, [difference._asdict() for difference in found], map(_difference, found))
    return 1 if found else 0


def _difference(found: Difference) -> str:
    if found.first == found.second:  # a part has no words to show
        return f"{found.what}, {found.where}: {found.first}"
    return f"{found.what}, {found.where}: {_shown(found.first)} -> {_shown(found.second)}"


def _shown(words: str | None) -> str:
    return "nothing" if words is None else repr(one_line(words))
