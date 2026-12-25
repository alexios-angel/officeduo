"""What a presentation can do, in LibreOffice."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from officeduo.helper.libreoffice.office import each
from officeduo.helper.serve import Problem, Target

_TITLE_AND_TEXT = 1  # the number of this layout in LibreOffice


def slides(it: Target) -> list[dict[str, Any]]:
    """The slides with their words."""
    found = []
    for number, page in enumerate(each(it.document.DrawPages), 1):
        shapes = [(shape, words) for shape in each(page) if (words := "\n".join(_words(shape)))]
        titles = (words for shape, words in shapes if shape.ShapeType.endswith("TitleTextShape"))
        notes = _notes(page)
        found.append(
            {
                "number": number,
                "title": next(titles, ""),
                "texts": [words for _, words in shapes],
                "notes": "" if notes is None else "\n".join(_words(notes)),
            }
        )
    return found


def _words(shape: Any) -> Iterator[str]:
    """The words of a shape, of the shapes in a group, or of the cells of a table."""
    if shape.ShapeType.endswith("GroupShape"):
        for inner in each(shape):
            yield from _words(inner)
    elif shape.ShapeType.endswith("TableShape"):
        table = shape.Model
        for row in range(table.RowCount):
            for column in range(table.ColumnCount):
                yield table.getCellByPosition(column, row).String
    elif not getattr(shape, "IsEmptyPresentationObject", False) and getattr(shape, "String", ""):
        yield shape.String


def _notes(page: Any) -> Any:
    boxes = (box for box in each(page.NotesPage) if box.ShapeType.endswith("NotesShape"))
    return next(boxes, None)


def add_slide(it: Target, title: str, text: str = "") -> int:
    """A slide at the end. The one empty slide of a new presentation is used first."""
    pages = it.document.DrawPages
    page = pages.getByIndex(pages.Count - 1)
    if pages.Count > 1 or any(any(_words(shape)) for shape in each(page)):
        page = pages.insertNewByIndex(pages.Count)
    page.Layout = _TITLE_AND_TEXT
    for shape, words in zip(list(each(page)), (title, text)):
        if words:
            shape.IsEmptyPresentationObject = False
            shape.String = words
    return pages.Count


def set_notes(it: Target, slide: int, text: str) -> None:
    """Other speaker's notes."""
    pages = it.document.DrawPages
    if not 1 <= slide <= pages.Count:
        raise Problem(f"there is no slide {slide}; there are {pages.Count}")
    box = _notes(pages.getByIndex(slide - 1))
    if box is None:
        raise Problem(f"slide {slide} has no place for notes")
    box.IsEmptyPresentationObject = False  # else it shows "Click to add notes"
    box.String = text
