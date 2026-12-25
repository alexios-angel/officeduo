"""What every document can do, in LibreOffice."""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Any

import uno

from officeduo.helper.libreoffice.office import address, date, each, now, options, position, url
from officeduo.helper.serve import Problem, Target

_FILTERS = {
    "text": {
        ".docx": "MS Word 2007 XML",
        ".odt": "writer8",
        ".doc": "MS Word 97",
        ".rtf": "Rich Text Format",
        ".txt": "Text (encoded)",
        ".pdf": "writer_pdf_Export",
    },
    "spreadsheet": {
        ".xlsx": "Calc MS Excel 2007 XML",
        ".ods": "calc8",
        ".xls": "MS Excel 97",
        ".csv": "Text - txt - csv (StarCalc)",
        ".pdf": "calc_pdf_Export",
    },
    "presentation": {
        ".pptx": "Impress MS PowerPoint 2007 XML",
        ".odp": "impress8",
        ".ppt": "MS PowerPoint 97",
        ".pdf": "impress_pdf_Export",
    },
}
_HOW = {".txt": "UTF8,LF", ".csv": "44,34,76,1,,0,false,true"}  # commas; quotes only where needed


def _kind(document: Any) -> str:
    if document.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
        return "spreadsheet"
    presentation = document.supportsService("com.sun.star.presentation.PresentationDocument")
    return "presentation" if presentation else "text"


def save(it: Target, path: str | None = None) -> bool:
    """Write it to `path`. Without one, refuse when the file that it came from is only to be read.

    Gives whether that file is no longer open.
    """
    if path is None:
        if it.document.isReadonly():
            raise Problem("the file is open in another program, or must not be changed")
        return False
    ending = Path(path).suffix.lower()
    if it.document.getURL().lower().endswith(ending):  # as it came: a template stays a template
        first = {one.Name: one.Value for one in it.document.getArgs()}
        name, more = first["FilterName"], first.get("FilterOptions", "")
    else:
        name, more = _FILTERS[_kind(it.document)][ending], _HOW.get(ending, "")
    it.document.storeToURL(url(path), options(FilterName=name, FilterOptions=more))
    return False


def close(it: Target) -> None:
    """Close it without saving."""
    it.document.close(True)
    it.office.forget(it.document)


def counts(it: Target) -> dict[str, int]:
    """How big it is."""
    kind = _kind(it.document)
    if kind == "spreadsheet":
        sheets = list(each(it.document.Sheets))
        return {"sheets": len(sheets), "charts": sum(sheet.Charts.Count for sheet in sheets)}
    if kind == "presentation":
        return {"slides": it.document.DrawPages.Count}
    return {
        "pages": it.document.CurrentController.PageCount,
        "words": it.document.WordCount,
        "paragraphs": it.document.ParagraphCount,
    }


def replace(it: Target, what: str, new: str) -> int:
    """New words for old ones."""
    kind = _kind(it.document)
    if kind == "spreadsheet":
        return _replace_cells(it.document, what, new)
    if kind == "text":
        return _replace_in(it.document, what, new)
    pages = [half for page in each(it.document.DrawPages) for half in (page, page.NotesPage)]
    return sum(_replace_in(page, what, new) for page in pages)


def _replace_in(holder: Any, what: str, new: str) -> int:
    change = holder.createReplaceDescriptor()
    change.SearchString, change.ReplaceString = what, new
    change.SearchCaseSensitive = True
    return holder.replaceAll(change)


def _replace_cells(document: Any, what: str, new: str) -> int:
    """Look only at cells that hold text, so that no formula changes."""
    count = 0
    words = uno.getConstantByName("com.sun.star.sheet.CellFlags.STRING")
    for sheet in each(document.Sheets):
        for area in each(sheet.queryContentCells(words)):
            found = sum(str(text).count(what) for row in area.getDataArray() for text in row)
            if found:
                _replace_in(area, what, new)
            count += found
    return count


# comments


def comments(it: Target) -> list[dict[str, Any]]:
    """The comments in reading order, each with its answers."""
    kind = _kind(it.document)
    if kind == "text":
        return _text_comments(it.document)
    return list(
        _cell_comments(it.document) if kind == "spreadsheet" else _slide_comments(it.document)
    )


def _text_comments(document: Any) -> list[dict[str, Any]]:
    placed = []
    for field in each(document.TextFields):
        if field.supportsService("com.sun.star.text.TextField.Annotation"):
            page, *place = position(document, field.Anchor)
            facts: dict[str, Any] = {
                "where": f"page {page}",
                "text": field.Content,
                "author": field.Author,
                "date": date(field.DateTimeValue),
                "anchor": field.Anchor.String,
                "resolved": field.Resolved,
                "replies": [],
            }
            placed.append(((page, *place), facts, field.Name, field.ParentName))
    placed.sort(key=lambda found: found[0])
    named = {name: facts for _, facts, name, _ in placed if name}
    first = []
    for _, facts, _, parent in placed:
        (named[parent]["replies"] if parent in named else first).append(facts)
    return first


def _cell_comments(document: Any) -> Iterator[dict[str, Any]]:
    for sheet in each(document.Sheets):
        for note in each(sheet.Annotations):
            cell = sheet.getCellByPosition(note.Position.Column, note.Position.Row)
            where = f"{sheet.Name}!{address(cell)}"
            yield {"where": where, "text": note.String, "author": note.Author, "date": note.Date}


def _slide_comments(document: Any) -> Iterator[dict[str, Any]]:
    for number, page in enumerate(each(document.DrawPages), 1):
        for note in each(page.createAnnotationEnumeration()):
            text, when = note.TextRange.String, date(note.DateTime)
            yield {"where": f"slide {number}", "text": text, "author": note.Author, "date": when}


def add_comment(it: Target, text: str, at: Any, author: str = "") -> None:
    """Comment on some words, a cell or a slide."""
    kind = _kind(it.document)
    if kind == "text":
        search = it.document.createSearchDescriptor()
        search.SearchString, search.SearchCaseSensitive = at, True
        place = it.document.findFirst(search)
        if place is None:
            raise Problem(f"the document has no words {at!r} to comment on")
        note = it.document.createInstance("com.sun.star.text.textfield.Annotation")
        note.Author, note.Content, note.DateTimeValue = author, text, now()
        place.Text.insertTextContent(place, note, True)
    elif kind == "spreadsheet":
        sheet, row, column, *_ = at
        cells = it.document.Sheets.getByName(sheet)
        cell = cells.getCellByPosition(column - 1, row - 1)
        if cell.Annotation.String:
            raise Problem("the cell already has a comment, and a cell can have only one")
        it.office.sign(author)  # a comment on a cell has no other way to get its author
        cells.Annotations.insertNew(cell.CellAddress, text)
    else:
        pages = it.document.DrawPages
        if not 1 <= at <= pages.Count:
            raise Problem(f"there is no slide {at}; there are {pages.Count}")
        note = pages.getByIndex(at - 1).createAndInsertAnnotation()
        note.Author, note.TextRange.String, note.DateTime = author, text, now()
