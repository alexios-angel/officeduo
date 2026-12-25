"""What both kinds of spreadsheet files promise when their cells are changed."""

import re

import pytest
from packages import SHEETS, names, odf, xlsx

import officeduo
from officeduo import Ods
from officeduo.errors import OfficeError
from officeduo.formats.xml import NAMES


def cell(ref, value, formula="", more=""):
    return f'<c r="{ref}"{more}>{formula}<v>{value}</v></c>'


BOOK = (  # A1 is 10, B1 is twice that, A5:A6 are ten times A1:A2, and D1:F2 show as one cell
    f"""<row r="1">{cell("A1", 10)}{cell("B1", 20, "<f>A1*2</f>")}\
<c r="C1" t="inlineStr"><is><t>Heron 46 1</t></is></c>\
<c r="D1" t="inlineStr"><is><t>Merged</t></is></c><c r="E1"/><c r="F1"/></row>
<row r="2">{cell("A2", 1)}{cell("B2", "11 trips", '<f>SUM(A1:A2)&amp;" trips"</f>', ' t="str"')}\
{cell("C2", 46085)}</row>
<row r="5">{cell("A5", 100, '<f t="array" ref="A5:A6">A1:A2*10</f>')}</row>
<row r="6">{cell("A6", 10)}{cell("B6", 1, more=' t="b"')}</row>""",
    '<mergeCells count="1"><mergeCell ref="D1:F2"/></mergeCells>',
)


def number(value, kind="float", formula="", more=""):
    of = f' table:formula="of:={formula}"' if formula else ""
    name = {"boolean": "boolean-value", "date": "date-value"}.get(kind, "value")
    return (
        f'<table:table-cell office:value-type="{kind}" office:{name}="{value}"{of}{more}>'
        f"<text:p>{value}</text:p></table:table-cell>"
    )


def words(text, more="", formula=""):
    of = f' table:formula="of:={formula}"' if formula else ""
    lines = "".join(f"<text:p>{line}</text:p>" for line in text.split("\n"))
    return f'<table:table-cell office:value-type="string"{of}{more}>{lines}</table:table-cell>'


def spanned(what, columns, rows):
    return (
        f' table:number-{what}columns-spanned="{columns}" table:number-{what}rows-spanned="{rows}"'
    )


HIDDEN = '<table:covered-table-cell table:number-columns-repeated="2"/>'
SHEET = f"""<table:table table:name="Data">
<table:table-row>{number(10)}{number(20, formula="[.A1]*2")}{words("Heron 46 1")}\
{words("Merged", spanned("", 3, 2))}{HIDDEN}</table:table-row>
<table:table-row>{number(1)}{words("11 trips", formula="SUM([.A1:.A2])&amp;&quot; trips&quot;")}\
{number("2026-03-04", "date")}<table:covered-table-cell/>{HIDDEN}</table:table-row>
<table:table-row table:number-rows-repeated="2"><table:table-cell/></table:table-row>
<table:table-row>\
{number(100, formula="[.A1:.A2]*10", more=spanned("matrix-", 1, 2))}</table:table-row>
<table:table-row>{number(10)}{number("true", "boolean")}</table:table-row>
</table:table>"""


@pytest.fixture(params=["xlsx", "ods"])
def book(request, tmp_path):
    path = tmp_path / f"trips.{request.param}"
    if request.param == "ods":
        return officeduo.open(odf(path, "spreadsheet", SHEET))
    rows, more = BOOK
    return officeduo.open(xlsx(path, rows, behind=more))


def again(document):
    return officeduo.open(document.save())


@pytest.mark.parametrize("change", ["write", "replace"])
def test_no_result_stays_after_a_change(book, change):
    assert book.read("Data!B1") == [[20]]
    formulas = book.formulas("Data")
    if change == "write":
        book.write("Data!A1", [[50]])
    else:
        assert book.replace("Heron", "Gull") == 1
    book = again(book)
    assert book.read("Data!B1:B2") == [[None], [None]]
    assert book.read("Data!A5:A6") == [[None], [None]]
    assert book.formulas("Data") == formulas
    assert "11 trips" not in book.text


def test_only_words_are_replaced(book):
    before = book.read("Data")
    assert book.replace("46", "47") == 1
    assert book.replace(re.compile("[012]"), "7") == 1  # the 1 behind Heron
    assert book.replace("TRUE", "FALSE") == 0
    book = again(book)
    assert book.read("Data!C1") == [["Heron 47 7"]]
    assert [row[2] for row in book.read("Data")[1:]] == [row[2] for row in before[1:]]
    assert (book.read("Data!A1"), book.read("Data!A2")) == ([[10]], [[1]])


def test_words_stay_words(book):
    assert book.replace(re.compile("Heron 46 1"), "46") == 1
    assert again(book).read("Data!C1") == [["46"]]
    assert book.replace("46", "=1+1") == 1
    book = again(book)
    assert (book.read("Data!C1"), book.formulas("Data!C1")) == ([["=1+1"]], [[""]])


@pytest.mark.parametrize(
    ("at", "rows", "message"),
    [
        ("E1", [["x"]], "E1 is hidden behind the merged cells D1:F2.*write to D1"),
        ("C2", [["x", "y"]], "D2 is hidden"),
        ("A6", [["x"]], "A6 belongs to the array formula in A5:A6"),
        ("A5", [["x"]], "A5 belongs to the array formula"),
        ("A4", [["x"], ["y"]], "A5 belongs"),
        ("A6", [[None]], "A6 belongs"),
    ],
)
def test_a_value_that_would_vanish_is_refused_before_anything_is_written(book, at, rows, message):
    before = book.read("Data")
    with pytest.raises(OfficeError, match=message):
        book.write(at, rows)
    assert book.read("Data") == before


def test_what_is_empty_may_go_behind_merged_cells(book):
    book.write("D1", [["New", None, None], [None, None, None]])
    assert again(book).read("Data!D1:E1") == [["New", None]]
    with pytest.raises(OfficeError, match="E2 is hidden"):
        book.add_comment("Nobody sees this", at="E2")


def test_every_line_of_a_cell_keeps_its_look(tmp_path):
    look = '<text:span text:style-name="T1">Two</text:span> herons'
    sheet = f"""<table:table table:name="Data"><table:table-row>
{words(look + chr(10) + "and a gull")}</table:table-row></table:table>"""
    book = Ods(odf(tmp_path / "a.ods", "spreadsheet", sheet))
    assert book.replace("herons", "swans") == 1
    assert book.replace("a gull", "a tern") == 1
    assert book.read("A1") == [["Two swans\nand a tern"]]
    assert [span.text for span in book.xpath("//text:span")] == ["Two"]
    assert book.replace("swans\nand", "swans,") == 1
    assert book.read("A1") == [["Two swans, a tern"]]


TABLE = f"""<table {names()} xmlns="{NAMES["x"]}" id="1" name="Boats" displayName="Boats" \
ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="Boat"/>\
<tableColumn id="2" name="Trips"/></tableColumns></table>"""


@pytest.fixture
def boats(tmp_path):
    parts = {"xl/tables/table1.xml": (TABLE, SHEETS + "table+xml")}
    links = [("rId1", "table", "../tables/table1.xml")]
    return officeduo.open(xlsx(tmp_path / "boats.xlsx", parts=parts, sheet_links=links))


def columns(book):
    return book.xpath("//x:tableColumn/@name", part="xl/tables/table1.xml")


def test_two_headings_can_change_places(boats):
    boats.write("A1", [["Trips", "Boat"]])
    assert columns(again(boats)) == ["Trips", "Boat"]


@pytest.mark.parametrize(
    ("row", "message"),
    [
        ([None], "the heading 'Boat' of a table must be a text"),
        ([""], "must be a text"),
        ([7], "must be a text"),
        (["=A2"], "must be a text"),
        (["trips"], "two columns of the table A1:B2 would have one heading"),
        (["New", "NEW"], "two columns"),
    ],
)
def test_a_heading_that_excel_refuses(boats, row, message):
    with pytest.raises(OfficeError, match=message):
        boats.write("A1", [row, ["never written"]])
    assert columns(boats) == ["Boat", "Trips"]
    assert boats.read("A1:B2") == [["Boat", "Trips"], ["Heron", 12]]


def test_a_heading_cannot_be_replaced_with_another_ones(boats):
    with pytest.raises(OfficeError, match="two columns"):
        boats.replace("Boat", "Trips")
