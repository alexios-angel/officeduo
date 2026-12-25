"""What a presentation can do, in PowerPoint."""

from __future__ import annotations

from typing import Any

from officeduo.helper.msoffice.words import lines, text_ranges
from officeduo.helper.serve import Problem, Target

_TITLE_AND_TEXT = 2  # ppLayoutText
_PLACEHOLDER, _BODY = 14, 2  # msoPlaceholder, ppPlaceholderBody


def slides(it: Target) -> list[dict[str, Any]]:
    """The slides with their words."""
    found = []
    for slide in it.document.Slides:
        texts = [_words(shape) for shape in slide.Shapes]
        notes = _notes(slide)
        found.append(
            {
                "number": slide.SlideIndex,
                "title": _words(slide.Shapes.Title) if slide.Shapes.HasTitle else "",
                "texts": [words for words in texts if words],
                "notes": "" if notes is None else lines(notes.TextFrame.TextRange.Text),
            }
        )
    return found


def _words(shape: Any) -> str:
    return "\n".join(lines(words.Text) for words in text_ranges(shape))


def _notes(slide: Any) -> Any:
    """The shape for the speaker's notes, or None."""
    for shape in slide.NotesPage.Shapes:
        if shape.Type == _PLACEHOLDER and shape.PlaceholderFormat.Type == _BODY:
            return shape
    return None


def add_slide(it: Target, title: str, text: str = "") -> int:
    """A slide at the end."""
    number = it.document.Slides.Count + 1
    shapes = it.document.Slides.Add(number, _TITLE_AND_TEXT).Shapes
    shapes(1).TextFrame.TextRange.Text = title
    if text:
        shapes(2).TextFrame.TextRange.Text = text.replace("\n", "\r")
    return number


def set_notes(it: Target, slide: int, text: str) -> None:
    """Other notes for a slide."""
    count = it.document.Slides.Count
    if not 1 <= slide <= count:
        raise Problem(f"there is no slide {slide}; there are {count}")
    notes = _notes(it.document.Slides(slide))
    if notes is None:
        raise Problem(f"slide {slide} has no place for notes")
    notes.TextFrame.TextRange.Text = text.replace("\n", "\r")
