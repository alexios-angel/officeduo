"""What a text document can do, in Word."""

from __future__ import annotations

from typing import Any

import pythoncom

from officeduo.helper.msoffice.office import date
from officeduo.helper.msoffice.words import lines
from officeduo.helper.serve import Problem, Target

_KINDS = {1: "inserted", 2: "deleted", 14: "moved from", 15: "moved to"}
_GONE = (2, 14)  # deleted, moved from
_IN_PLACE, _BY_WORD = 1, 1  # wdCompareDestinationRevised, wdGranularityWordLevel


def text(it: Target) -> str:
    """The words that show. Word's own text has the deleted ones too."""
    body = it.document.Content
    gone = sorted((c.Range.Start, c.Range.End) for c in body.Revisions if c.Type in _GONE)
    shown, at = "", body.Start
    for start, end in [*gone, (body.End, body.End)]:
        if start > at:
            shown += it.document.Range(at, start).Text or ""
        at = max(at, end)
    return lines(shown)


def add_paragraph(it: Target, text: str, style: str = "") -> None:
    """A paragraph at the end."""
    document = it.document
    if style:
        try:
            known = document.Styles(style)
        except pythoncom.com_error:
            raise Problem(f"the document has no paragraph style {style!r}") from None
    if document.Content.End > 1:  # more than the empty paragraph of a new document
        document.Content.InsertParagraphAfter()
    last = document.Paragraphs(document.Paragraphs.Count)
    last.Range.InsertBefore(text.replace("\n", "\v"))
    if style:
        last.Style = known


def track_changes(it: Target, on: bool) -> bool:
    """Begin or stop to mark changes."""
    before = bool(it.document.TrackRevisions)
    it.document.TrackRevisions = on
    return before


def changes(it: Target) -> list[dict[str, str]]:
    """The tracked changes in reading order."""
    return [_facts(change) for change in it.document.Revisions]


def _facts(change: Any) -> dict[str, str]:
    try:
        words, page = lines(change.Range.Text), change.Range.Information(3)
    except pythoncom.com_error:  # some, such as a deleted row, have no words of their own
        words, page = "", "?"
    return {
        "where": f"page {page}",
        "kind": _KINDS.get(change.Type, "formatted"),
        "text": words,
        "author": change.Author,
        "date": date(change.Date),
    }


def accept_changes(it: Target) -> None:
    """Make them final."""
    it.document.Revisions.AcceptAll()


def reject_changes(it: Target) -> None:
    """Take them back."""
    it.document.Revisions.RejectAll()


def mark_changes(it: Target, since: str) -> int:
    """Mark what differs from an earlier version."""
    it.office.refuse_open("text", since)
    program = it.office.program("text")
    with program.careful():
        first = program.com.Documents.Open(since, False, True, False)
    everything = [True] * 10  # looks, case, spaces, tables, headers, notes, boxes, fields, ...
    try:
        program.com.CompareDocuments(
            first, it.document, _IN_PLACE, _BY_WORD, *everything, it.office.author, True
        )
    finally:
        first.Close(0)
    return it.document.Revisions.Count
