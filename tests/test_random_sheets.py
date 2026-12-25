"""Many small edits of made-up spreadsheets: a change reaches the cells that it is for, no others.

`uv run pytest -m slow` makes more of them.
"""

import random
from typing import Any, NamedTuple

import pytest
from made_up import Token, odt_tokens, words, xml
from packages import odf, xlsx
from test_random import FEWER, SEEDS, check, choose, said

import officeduo
from officeduo.formats.xml import qn
from officeduo.places import address

ROWS, COLUMNS = 5, 4


class Held(NamedTuple):
    """What a cell has: its look, its formula, and its letters, or its value when it has none."""

    look: Any
    formula: Any
    letters: list[Token]
    value: Any = None


def number(rng):
    return rng.choice([12, 3.5, 1, -12, 1e16, 0.1 + 0.2])


# Excel


def xlsx_cell(rng, place):
    look = rng.choice(["", ' s="1"'])
    said, more = words(rng), words(rng)
    keep = 'xml:space="preserve"'
    return rng.choice(
        [
            f'<c r="{place}"{look} t="inlineStr"><is><t {keep}>{said}</t></is></c>',
            f'<c r="{place}"{look} t="inlineStr"><is><r><t {keep}>{said}</t></r>'
            f"<r><rPr><b/></rPr><t {keep}>{more}</t></r></is></c>",
            f'<c r="{place}"{look} t="s"><v>{rng.randrange(4)}</v></c>',
            f'<c r="{place}"{look}><v>{number(rng)!r}</v></c>',
            f'<c r="{place}" t="b"><v>1</v></c>',
            f'<c r="{place}"><f>A1*2</f><v>{number(rng)!r}</v></c>',
            f'<c r="{place}" t="str"><f>A1&amp;"x"</f><v>{said}</v></c>',
            f'<c r="{place}" s="1"/>',
            "",
        ]
    )


def make_xlsx(rng, path):
    rows = [
        "".join(xlsx_cell(rng, address(row, column)) for column in range(1, COLUMNS + 1))
        for row in range(1, ROWS + 1)
    ]
    lines = "".join(f'<row r="{number}">{row}</row>' for number, row in enumerate(rows, 1))
    return officeduo.Xlsx(xlsx(path, lines))


def read_xlsx(book):
    strings = book.xpath("//x:si", part="xl/sharedStrings.xml")
    found = {}
    for cell in book.xpath("//x:c", part="xl/worksheets/sheet1.xml"):
        kind, value, letters = cell.get("t"), cell.findtext(qn("x:v")), []
        if kind in ("s", "inlineStr"):
            text = strings[int(value)] if kind == "s" else cell.find(qn("x:is"))
            for part in text.iter(qn("x:t")):
                run = part.getparent()
                if run.tag != qn("x:rPh"):
                    look = run.find(qn("x:rPr"))
                    look = "" if look is None else xml(look)
                    letters += [Token("letter", letter, look) for letter in part.text or ""]
            kind, value = "text", None
        formula = cell.find(qn("x:f"))
        formula = None if formula is None else formula.text
        found[cell.get("r")] = Held(cell.get("s"), formula, letters, value and (kind, value))
    return found


# LibreOffice


def ods_cell(rng):
    look = rng.choice(["", ' table:style-name="ce1"'])
    times = rng.choice(["", "", ' table:number-columns-repeated="2"'])
    text, value = 'office:value-type="string"', 'office:value-type="float" office:value'
    span = f'<text:span text:style-name="T1">{words(rng)}</text:span>'
    note = "<office:annotation><text:p>Why?</text:p></office:annotation>"
    some = number(rng)
    kinds = [
        f"{text}><text:p>{words(rng)}</text:p>",
        f"{text}><text:p>{words(rng)}{span}<text:s/>{words(rng)}</text:p>",
        f"{text}>{note}<text:p>{words(rng)}<text:tab/></text:p><text:p>{words(rng)}</text:p>",
        f'{value}="{some!r}"><text:p>{some}</text:p>',
        f'table:formula="of:=[.A1]*2" {value}="{some!r}"><text:p>{some}</text:p>',
        f'table:formula="of:=[.A1]" {text}><text:p>{words(rng)}</text:p>',
        ">",
    ]
    return f"<table:table-cell{look}{times} {rng.choice(kinds)}</table:table-cell>"


def make_ods(rng, path):
    rows = (
        f"<table:table-row>{''.join(ods_cell(rng) for _ in range(COLUMNS))}</table:table-row>"
        for _ in range(ROWS)
    )
    table = f'<table:table table:name="Data">{"".join(rows)}</table:table>'
    return officeduo.Ods(odf(path, "spreadsheet", table))


def read_ods(book):
    found = {}
    for row, line in enumerate(book.xpath("//table:table-row"), 1):
        column = 1
        for cell in line:
            letters: list[Token] = []
            for paragraph in cell.iterchildren(qn("text:p")):
                letters += [Token("sign", "\n")] * bool(letters) + odt_tokens(paragraph)
            formula, value = cell.get(qn("table:formula")), cell.get(qn("office:value"))
            if value is not None or formula:
                value = value or said(letters) or None
                letters = []
            notes = [xml(note) for note in cell.iterchildren(qn("office:annotation"))]
            held = Held((cell.get(qn("table:style-name")), notes), formula, letters, value)
            for _ in range(int(cell.get(qn("table:number-columns-repeated"), "1"))):
                found[address(row, column)] = held
                column += 1
    return found


# the tests

FORMATS = {"xlsx": (make_xlsx, read_xlsx), "ods": (make_ods, read_ods)}


@pytest.mark.parametrize("seeds", SEEDS)
@pytest.mark.parametrize("kind", FORMATS)
def test_a_change_of_words_reaches_words_only(tmp_path, kind, seeds):
    make, cells = FORMATS[kind]
    for seed in seeds:
        rng = random.Random(seed)
        book = make(rng, tmp_path / f"a.{kind}")
        before = cells(book)
        old, new = choose(rng, [held.letters for held in before.values()])
        try:
            count, after, wanted = book.replace(old, new), cells(book), 0
            assert after.keys() == before.keys()
            for place, held in before.items():
                now = after[place]
                wanted += check(held.letters, now.letters, old, new, looks=True)
                gone = held.formula and count
                assert now[:2] == held[:2], place
                assert now.value == (None if gone else held.value), place
            assert count == wanted
            assert book.waiting == (sum(bool(h.formula) for h in before.values()) if count else 0)
        except AssertionError as error:
            raise AssertionError(f"seed {seed}: {old!r} -> {new!r}: {error}") from error


@pytest.mark.parametrize("seeds", FEWER)
@pytest.mark.parametrize("kind", FORMATS)
def test_what_is_written_reaches_its_cells_only(tmp_path, kind, seeds):
    make, cells = FORMATS[kind]
    for seed in seeds:
        rng = random.Random(seed)
        book = make(rng, tmp_path / f"a.{kind}")
        before = cells(book)
        top, left, wide = rng.randint(1, ROWS + 2), rng.randint(1, COLUMNS + 2), rng.randint(1, 3)
        values = ["boats", 5, 2.5, True, None, "=A1+1", "a\nb", " q "]
        rows = [[rng.choice(values) for _ in range(wide)] for _ in range(rng.randint(1, 2))]
        book.write(f"Data!{address(top, left)}", rows)
        after = cells(book)
        written = {
            address(row, column): value
            for row, line in enumerate(rows, top)
            for column, value in enumerate(line, left)
        }
        empty = Held(None if kind == "xlsx" else (None, []), None, [])
        for place in before.keys() | after.keys():
            held, now = before.get(place, empty), after.get(place, empty)
            assert now.look == held.look, f"seed {seed}, {place}"
            if place in written:
                value = written[place]
                formula = isinstance(value, str) and value.startswith("=")
                assert bool(now.formula) == formula, f"seed {seed}, {place}"
                shows = [[None if formula else value]]
                assert book.read(f"Data!{place}") == shows, f"seed {seed}, {place}"
            else:
                expected = held._replace(value=None) if held.formula else held
                assert now == expected, f"seed {seed}, {place}"
