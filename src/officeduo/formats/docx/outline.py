"""The structure of a Word document: its paragraphs with their styles and levels, and its tables."""

from __future__ import annotations

import re

from lxml import etree

from officeduo.formats.abilities import Outline, Paragraph, Table
from officeduo.formats.docx.words import CELL, PARAGRAPH, ROW, TABLE, WordFile, WordText, paragraphs
from officeduo.formats.xml import qn

VALUE = qn("w:val")
_HEADING = re.compile(r"heading (\d)", re.IGNORECASE)


class DocxOutline(WordFile, Outline):
    """Paragraphs, headings and tables of the main text."""

    @property
    def paragraphs(self) -> list[Paragraph]:
        """The paragraphs of the main text, those in tables included."""
        styles, found = self._styles(), []
        for where, element in self.numbered():
            named = element.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
            name, level = styles.get("" if named is None else named.get(VALUE, ""), ("", 0))
            own = _level(element.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}"))
            words = WordText(element, where).text
            found.append(Paragraph(where, words, name, level if own is None else own))
        return found

    @property
    def tables(self) -> list[Table]:
        """The tables of the main text. A table inside a table is one of its own, too."""
        return [
            Table(
                f"table {number}",
                [
                    [_words(cell) for cell in row.iter(CELL) if _in(cell, row)]
                    for row in table.iter(ROW)
                    if _in(row, table)
                ],
            )
            for number, table in enumerate(self.body.iter(TABLE), 1)
        ]

    def _styles(self) -> dict[str, tuple[str, int]]:
        """The name and the level of each style, by its id. The default style has the id ""."""
        styles = [
            e for part in self.links().related("styles") for e in self.xml(part).iter(qn("w:style"))
        ]
        by_id = {style.get(qn("w:styleId"), ""): style for style in styles}
        found = {}
        for key, style in by_id.items():
            if style.get(qn("w:type")) != "paragraph":
                continue
            found[key] = (_name(style), self._level_of(style, by_id))
            if style.get(qn("w:default")) in ("1", "true"):
                found[""] = found[key]
        return found

    def _level_of(self, style: etree._Element | None, by_id: dict[str, etree._Element]) -> int:
        """The level of a style: its own, else that of the style it is based on."""
        seen = set()
        while style is not None and style not in seen:
            seen.add(style)
            heading = _HEADING.fullmatch(_name(style))
            level = _level(style.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}"))
            if heading or level is not None:
                return int(heading[1]) if heading else level or 0
            based = style.find(qn("w:basedOn"))
            style = None if based is None else by_id.get(based.get(VALUE, ""))
        return 0


def _in(member: etree._Element, holder: etree._Element) -> bool:
    """Whether a row or a cell belongs to this holder, not to a table inside it."""
    return next(member.iterancestors(str(holder.tag)), None) is holder


def _words(cell: etree._Element) -> str:
    own = (p for p in paragraphs(cell) if next(p.iterancestors(CELL), None) is cell)
    return "\n".join(WordText(p, "").text for p in own if p.tag == PARAGRAPH)


def _name(style: etree._Element) -> str:
    name = style.find(qn("w:name"))
    return style.get(qn("w:styleId"), "") if name is None else name.get(VALUE, "")


def _level(element: etree._Element | None) -> int | None:
    """An outline level counted from 1. The file counts from 0, and 9 means none."""
    if element is None:
        return None
    level = int(element.get(VALUE, "9"))
    return level + 1 if level < 9 else 0
