"""What a text document can do, in LibreOffice."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from officeduo.helper.libreoffice.office import date, each, position, url
from officeduo.helper.serve import Problem, Target

_KINDS = {"Insert": "inserted", "Delete": "deleted"}


def text(it: Target) -> str:
    """The words that show. LibreOffice's own text has the deleted ones too."""
    return "\n".join(_shown(it.document.Text))


def _shown(held: Any) -> Iterator[str]:
    """The paragraphs of a text, those in tables included, without what is marked as deleted."""
    gone = 0
    for block in each(held):
        if block.supportsService("com.sun.star.text.TextTable"):
            for name in block.CellNames:
                yield from _shown(block.getCellByName(name))
            continue
        words = ""
        for portion in each(block):
            if portion.TextPortionType == "Redline" and portion.RedlineType == "Delete":
                gone += 1 if portion.IsStart else -1
            elif not gone:
                words += portion.String
        yield words


def add_paragraph(it: Target, text: str, style: str = "") -> None:
    """A paragraph at the end."""
    if style and not it.document.StyleFamilies.getByName("ParagraphStyles").hasByName(style):
        raise Problem(f"the document has no paragraph style {style!r}")
    body = it.document.Text
    cursor = body.createTextCursorByRange(body.End)
    if body.String:
        paragraph_break = 0  # com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK
        body.insertControlCharacter(cursor, paragraph_break, False)
    body.insertString(cursor, text, False)
    if style:
        cursor.ParaStyleName = style


def track_changes(it: Target, on: bool) -> bool:
    """Begin or stop to mark changes."""
    before = it.document.RecordChanges
    it.document.RecordChanges = on
    return before


def changes(it: Target) -> list[dict[str, str]]:
    """The tracked changes in reading order."""
    placed = []
    for change in each(it.document.Redlines):
        start, end = change.RedlineStart, change.RedlineEnd
        cursor = start.Text.createTextCursorByRange(start)
        cursor.gotoRange(end, True)
        place = position(it.document, start)
        facts = {
            "where": f"page {place[0]}",
            "kind": _KINDS.get(change.RedlineType, "formatted"),
            "text": cursor.String,
            "author": change.RedlineAuthor,
            "date": date(change.RedlineDateTime),
        }
        placed.append((place, len(placed), facts))
    return [facts for *_, facts in sorted(placed, key=lambda found: found[:2])]


def accept_changes(it: Target) -> None:
    """Make them final."""
    it.office.menu(it.document, "AcceptAllTrackedChanges")


def reject_changes(it: Target) -> None:
    """Take them back."""
    it.office.menu(it.document, "RejectAllTrackedChanges")


def mark_changes(it: Target, since: str) -> int:
    """Mark what differs from an earlier version."""
    it.office.menu(it.document, "CompareDocuments", URL=url(since), NoAcceptDialog=True)
    return len(changes(it))
