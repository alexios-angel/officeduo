"""Words in the three programs: find them, clean them, keep them words."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

_DELETED = 2  # wdRevisionDelete
_LONGEST = 255  # what Word's search takes


def find(story: Any, what: str) -> Iterator[Any]:
    """Every place with these words that is not marked as deleted.

    Word reads ^ as the start of a code, and takes 255 signs. So a longer text is found by its
    start, and compared.
    """
    start = what
    while units(start.replace("^", "^^")) > _LONGEST:
        start = start[:-1]
    place, end = story.Duplicate, -1
    marked = story.Document.Revisions.Count > 0
    while place.Find.Execute(
        start.replace("^", "^^"), True, False, False, False, False, True, 0
    ):  # the case counts; no wildcards, no other forms; forwards, and stop at the end
        found = place.Duplicate
        if start != what:
            found.SetRange(place.Start, place.Start + units(what))
        if found.Start < end:  # Word can find a place at the end of a table again and again
            return
        end = place.End
        if found.Text == what and not (marked and _is_deleted(found)):
            end = found.End
            yield found
        place.SetRange(end, story.End)


def _is_deleted(place: Any) -> bool:
    return any(change.Type == _DELETED for change in place.Revisions)


def as_text(value: str) -> str:
    """Words for a cell. The sign ' keeps Excel from making a number, a date or a formula of them.

    It is no part of the words, and is left out where nothing of the kind can happen.
    """
    plain = value[:1].isalpha() and not any(sign.isdigit() for sign in value)
    return value if plain and value.casefold() not in ("true", "false") else f"'{value}"


def text_ranges(shape: Any) -> Iterator[Any]:
    """The texts of a shape on a slide, of the shapes in a group, or of the cells of a table."""
    if shape.Type == 6:  # msoGroup
        for inner in shape.GroupItems:
            yield from text_ranges(inner)
    elif shape.HasTable:
        for row in shape.Table.Rows:
            for cell in row.Cells:
                yield cell.Shape.TextFrame.TextRange
    elif shape.HasTextFrame and shape.TextFrame.HasText:
        yield shape.TextFrame.TextRange


def lines(text: str | None) -> str:
    """Text with ordinary line ends, and without the signs that stand for objects."""
    said = (text or "").replace("\r\x07", "\n").replace("\r", "\n").replace("\v", "\n")
    return "".join(sign for sign in said if sign >= " " or sign in "\n\t").rstrip("\n")


def units(text: str) -> int:
    """How long Office thinks that a text is: signs beyond the first 65,536 count twice."""
    return len(text.encode("utf-16-le")) // 2
