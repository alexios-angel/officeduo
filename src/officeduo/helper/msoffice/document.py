"""What every document can do, in Microsoft Office."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import suppress
from pathlib import Path
from typing import Any

import pythoncom
import win32file

from officeduo.helper.msoffice.office import date, kind_of, shut
from officeduo.helper.msoffice.words import as_text, find, lines, text_ranges, units
from officeduo.helper.serve import Problem, Target

_FORMATS = {
    "text": {
        **{".docx": 16, ".docm": 13, ".doc": 0, ".rtf": 6, ".odt": 23},
        **{".dotx": 14, ".dotm": 15, ".dot": 1},
    },
    "spreadsheet": {
        **{".xlsx": 51, ".xlsm": 52, ".xls": 56, ".ods": 60},
        **{".xltx": 54, ".xltm": 53, ".xlt": 17, ".xlsb": 50, ".csv": 62},
    },
    "presentation": {
        **{".pptx": 24, ".pptm": 25, ".ppt": 1, ".odp": 35},
        **{".potx": 26, ".ppsx": 28, ".pps": 7, ".pot": 5},
    },
}
_PDF = {"text": 17, "spreadsheet": 0, "presentation": 32}
_COMMENTS = 4  # wdCommentsStory


def save(it: Target, path: str | None = None) -> bool:
    """Write it to `path`. Without one, refuse when the file that it came from is only to be read.

    Gives whether that file is no longer open. The document moves to a file beside `path`, which the
    program then keeps open, and `path` is a copy of that.
    """
    document, kind = it.document, kind_of(it.document)
    if path is None:
        if document.ReadOnly:
            raise Problem("the file is open in another program, or must not be changed")
        return False
    place = Path(path)
    ending = place.suffix.lower()
    if ending == ".pdf":
        _save_pdf(document, kind, path)
        return False
    if ending == ".csv" and not str(document.FullName).lower().endswith(ending):
        _save_csv(document, path)
        return False
    open_one = str(place.with_name(f"{place.stem}-open{ending}"))
    it.office.held.append(open_one)
    if kind == "text":
        document.SaveAs2(open_one, _FORMATS[kind][ending], False, "", False)  # not "recent"
    else:
        document.SaveAs(open_one, _FORMATS[kind][ending])
    win32file.CopyFile(open_one, path, False)  # Windows copies what a program has open
    it.office.tidy()
    return True


def _save_pdf(document: Any, kind: str, path: str) -> None:
    if kind == "text":
        document.ExportAsFixedFormat(path, _PDF[kind])
    elif kind == "spreadsheet":
        document.ExportAsFixedFormat(_PDF[kind], path)
    else:
        document.SaveCopyAs(path, _PDF[kind])


def _save_csv(document: Any, path: str) -> None:
    """Through a workbook of its own, because a workbook that is saved as text becomes that file."""
    document.Worksheets(1).Copy()
    copy = document.Application.ActiveWorkbook
    try:
        copy.SaveAs(path, _FORMATS["spreadsheet"][".csv"])
    finally:
        copy.Close(False)


def close(it: Target) -> None:
    """Close it without saving."""
    document = it.document
    it.office.forget(document)
    shut(document)
    it.office.tidy()


def counts(it: Target) -> dict[str, int]:
    """How big it is."""
    document, kind = it.document, kind_of(it.document)
    if kind == "spreadsheet":
        charts = sum(sheet.ChartObjects().Count for sheet in document.Worksheets)
        return {"sheets": document.Worksheets.Count, "charts": charts}
    if kind == "presentation":
        return {"slides": document.Slides.Count}
    return {
        "pages": document.ComputeStatistics(2),
        "words": document.ComputeStatistics(0),
        "paragraphs": document.Paragraphs.Count,
    }


# replacing


def replace(it: Target, what: str, new: str) -> int:
    """New words for old ones."""
    kind = kind_of(it.document)
    if kind == "text":
        return _replace_words(it.document, what, new)
    if kind == "spreadsheet":
        return _replace_cells(it.document, what, new)
    pages = [half for slide in it.document.Slides for half in (slide, slide.NotesPage)]
    return sum(
        _replace_in(words, what, new)
        for page in pages
        for shape in page.Shapes
        for words in text_ranges(shape)
    )


def _replace_words(document: Any, what: str, new: str) -> int:
    """From the last place to the first, so that the places before stay where they are."""
    count = 0
    for story in _stories(document):
        for place in reversed(list(find(story, what))):
            place.Text = new.replace("\n", "\v")
            count += 1
    return count


def _stories(document: Any) -> Iterator[Any]:
    """The main text, headers, notes and text boxes, but not the comments."""
    for first in document.StoryRanges:
        story = first
        while story is not None:
            if story.StoryType != _COMMENTS:
                yield story
            story = story.NextStoryRange


def _replace_cells(document: Any, what: str, new: str) -> int:
    """Look only at cells that hold text, so that no formula and no number changes."""
    count = 0
    for sheet in document.Worksheets:
        try:
            held = sheet.UsedRange.SpecialCells(2, 2)  # constants that are text
        except pythoncom.com_error:  # there are none
            continue
        for area in held.Areas:
            for cell in area.Cells:
                old = cell.Value2
                if isinstance(old, str) and what in old:
                    cell.Value2 = as_text(old.replace(what, new))
                    count += old.count(what)
    return count


def _replace_in(words: Any, what: str, new: str) -> int:
    text, places = words.Text, []
    at = text.find(what)
    while at >= 0:
        places.append(at)
        at = text.find(what, at + len(what))
    for place in reversed(places):
        words.Characters(units(text[:place]) + 1, units(what)).Text = new.replace("\n", "\v")
    return len(places)


# comments


def comments(it: Target) -> list[dict[str, Any]]:
    """The comments in reading order, each with its answers."""
    kind = kind_of(it.document)
    given = {"text": _text_comments, "spreadsheet": _cell_comments, "presentation": _slide_comments}
    return list(given[kind](it.document))


def _text_comments(document: Any) -> Iterator[dict[str, Any]]:
    for comment in document.Comments:
        if comment.Ancestor is None:
            answers = comment.Replies  # by number: a loop over it gives every comment there is
            yield {
                **_text_comment(comment),
                "replies": [_text_comment(answers(n)) for n in range(1, answers.Count + 1)],
            }


def _text_comment(comment: Any) -> dict[str, Any]:
    return {
        "where": f"page {comment.Scope.Information(3)}",
        "text": lines(comment.Range.Text),
        "author": comment.Author,
        "date": date(comment.Date),
        "anchor": lines(comment.Scope.Text),
        "resolved": bool(comment.Done),
    }


def _cell_comments(document: Any) -> Iterator[dict[str, Any]]:
    for sheet in document.Worksheets:
        threads = set()
        with suppress(pythoncom.com_error, AttributeError):  # an older Excel has none
            for comment in sheet.CommentsThreaded:
                place = _address(sheet, comment)
                threads.add(place)
                answers = [_threaded(place, answer) for answer in comment.Replies]
                yield {**_threaded(place, comment), "replies": answers}
        for note in sheet.Comments:
            if (place := _address(sheet, note)) not in threads:
                yield {"where": place, "text": lines(note.Text()), "author": note.Author}


def _address(sheet: Any, comment: Any) -> str:
    return f"{sheet.Name}!{comment.Parent.Address.replace('$', '')}"


def _threaded(place: str, comment: Any) -> dict[str, Any]:
    text, author = lines(comment.Text()), comment.Author.Name
    return {"where": place, "text": text, "author": author, "date": date(comment.Date)}


def _slide_comments(document: Any) -> Iterator[dict[str, Any]]:
    for slide in document.Slides:
        for comment in slide.Comments:
            facts = {
                "where": f"slide {slide.SlideIndex}",
                "text": lines(comment.Text),
                "author": comment.Author,
                "date": date(comment.DateTime),
            }
            yield facts


def add_comment(it: Target, text: str, at: Any, author: str = "") -> None:
    """Comment on some words, a cell or a slide."""
    document, kind = it.document, kind_of(it.document)
    if kind == "text":
        place = next(find(document.Content, at), None)
        if place is None:
            raise Problem(f"the document has no words {at!r} to comment on")
        document.Comments.Add(place, text.replace("\n", "\r")).Author = author
    elif kind == "spreadsheet":
        _comment_on_cell(document, text, at, author)
    else:
        if not 1 <= at <= document.Slides.Count:
            raise Problem(f"there is no slide {at}; there are {document.Slides.Count}")
        initials = "".join(word[0] for word in author.split()) or "-"
        document.Slides(at).Comments.Add2(
            12, 12, author, initials, text, "None", author
        )  # Add signs with the user's name


def _comment_on_cell(document: Any, text: str, at: list[Any], author: str) -> None:
    """Excel signs with its own user name, which is a lasting setting of the user.

    So the author stands in front of the words, as Excel itself writes it.
    """
    sheet, row, column, *_ = at
    cell = document.Worksheets(sheet).Cells(row, column)
    taken = cell.Comment is not None
    with suppress(pythoncom.com_error, AttributeError):  # an older Excel has no threads
        taken = taken or cell.CommentThreaded is not None
    if taken:
        raise Problem("the cell already has a comment, and a cell can have only one")
    words = f"{author}:\n{text}" if author else text
    try:
        add = cell.AddCommentThreaded
    except AttributeError:  # an older Excel
        cell.AddComment(words)
    else:
        add(words)  # not AddComment: Excel 16.0.20625 crashes in it, even in an empty workbook
