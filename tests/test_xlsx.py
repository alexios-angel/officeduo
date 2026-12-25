import re

import openpyxl
import pytest
from packages import HEAD, SHEETS, docx, names, para, read, xlsx

from officeduo import Xlsx
from officeduo.errors import OfficeError
from officeduo.formats.xlsx.sheets import moved
from officeduo.formats.xml import NAMES


@pytest.fixture
def book(tmp_path):
    return Xlsx(xlsx(tmp_path / "boats.xlsx"))


def again(document):
    return Xlsx(document.save())


def test_reads_every_kind_of_cell_also_those_without_an_address(book):
    assert book.sheet_names == ["Data", "My notes"]
    assert book.read("Data") == [
        ["Boat", "Trips", None],
        ["Heron", 12, 144],
        ["Gull", 20.5, 246],
        [True, "Gull boat", 0],
    ]
    assert book.read("B2:C2") == book.read("data!B2:C2") == [[12, 144]]
    assert book.read("My notes") == []
    assert book.read("'My notes'!A1") == [[None]]


def test_a_shared_formula_is_given_for_each_of_its_cells(book):
    assert book.formulas("Data!C1:C4") == [[""], ["=B2*$B$2"], ["=B3*$B$2"], ["=B4*$B$2"]]


@pytest.mark.parametrize(
    ("formula", "result"),
    [
        ("A1+$A1+A$1+$A$1", "B3+$A3+B$1+$A$1"),
        ('SUM(A1:B2)&"A1"', 'SUM(B3:C4)&"A1"'),
        ("'A1 x'!A1+Sheet1!A1+A1!A1", "'A1 x'!B3+Sheet1!B3+A1!B3"),
        ("SUM(A:B,$C:$C)", "SUM(B:C,$C:$C)"),
        ("SUM(1:1,$2:3)+A1:B2", "SUM(3:3,$2:5)+B3:C4"),
        ("LOG10(A1)*1E5+Rate1.x", "LOG10(B3)*1E5+Rate1.x"),
        ("Boats[A1]", "Boats[A1]"),
    ],
)
def test_moving_a_formula(formula, result):
    assert moved(formula, 2, 1) == result


def test_replacing_changes_words_but_no_number_and_no_formula(book):
    assert book.replace("Gull", "Tern") == 1
    assert book.replace("20.5", "21") == 0
    assert book.replace(re.compile("^12$"), "a dozen") == 0
    book = again(book)
    assert book.read("A2:B2") == [["Heron", 12]]
    assert book.read("A3:B3") == [["Tern", 20.5]]
    assert book.read("B4") == [[None]]  # "Gull boat" was the result with the old words
    assert book.formulas("B4") == [['=A3&" boat"']]


def test_words_in_a_cell_keep_their_looks_and_the_shared_text_stays(book):
    assert book.search("Heron")[0].where == "Data!A2"
    book.replace("Heron", "Herring gull")
    path = book.save()
    assert b"<t>He</t>" in read(path)["xl/sharedStrings.xml"]
    cell = openpyxl.load_workbook(path, rich_text=True)["Data"]["A2"]
    assert str(cell.value) == "Herring gull"
    assert cell.font.b


def test_writing_cells(book):
    book.write("Data!B2", [[13, "=B2+1"], [None, "'=text"], [2.5, False]])
    book.write("My notes!C2", [["  spaced  "], ["two\nlines"]])
    path = book.save()
    seen = openpyxl.load_workbook(path)
    rows = [[c.value for c in row] for row in seen["Data"]["B2:C4"]]
    assert seen["Data"]["B2"].font.b
    assert rows == [[13, "=B2+1"], [None, "=text"], [2.5, False]]
    assert seen["My notes"]["C2"].value == "  spaced  "
    assert seen["My notes"]["C3"].value == "two\nlines"
    assert seen.calculation.fullCalcOnLoad
    assert "xl/calcChain.xml" not in read(path)
    assert b"calcChain" not in read(path)["[Content_Types].xml"]


def test_overwriting_the_owner_of_a_shared_formula_keeps_the_others(book):
    book.write("C2", [["gone"]])
    assert again(book).formulas("C2:C4") == [[""], ["=B3*$B$2"], ["=B4*$B$2"]]


def test_new_cells_go_to_their_place_in_the_row(book):
    book.write("E2", [["e"]])
    book.write("D2", [["d"]])
    book.write("A7", [[7]])
    book.write("A6", [[6]])
    book.save()
    assert [c.get("r") for c in book.xpath("//x:row[@r='2']/x:c")] == ["A2", "B2", "C2", "D2", "E2"]
    assert [r.get("r") for r in book.xpath("//x:row", "xl/worksheets/sheet1.xml")][-2:] == [
        "6",
        "7",
    ]


@pytest.mark.parametrize(
    ("at", "rows", "message"),
    [
        ("Nope!A1", [[1]], "there is no sheet 'Nope'; the sheets are Data, My notes"),
        ("Data", [[1]], "whole sheet"),
        ("A1", [[float("nan")]], "cannot hold nan"),
        ("A1", [[{}]], "not a dict"),
        ("XFD1", [[1, 2]], "do not fit"),
        ("A0", [[1]], "is not a cell"),
    ],
)
def test_wrong_places_and_values_are_refused(book, at, rows, message):
    with pytest.raises(OfficeError, match=message):
        book.write(at, rows)


def test_the_heading_of_a_table_and_its_column_keep_one_name(tmp_path):
    table = (
        f'{HEAD}<table xmlns="{NAMES["x"]}" id="1" name="Boats" displayName="Boats" ref="A1:B3">'
        '<tableColumns count="2"><tableColumn id="1" name="Boat"/>'
        '<tableColumn id="2" name="Trips"/></tableColumns></table>'
    )
    parts = {"xl/tables/table1.xml": (table, SHEETS + "table+xml")}
    links = [("rId1", "table", "../tables/table1.xml")]
    book = Xlsx(xlsx(tmp_path / "t.xlsx", parts=parts, sheet_links=links))
    book.replace("Boat", "Ship")
    book.write("B1", [["Journeys"]])
    assert [c.get("name") for c in book.xml("xl/tables/table1.xml").iter("{*}tableColumn")] == [
        "Ship",
        "Journeys",
    ]
    book.write("E1", [["=SUM(Boats[Journeys])"]])
    with pytest.raises(OfficeError, match="formulas use the table column 'Journeys'"):
        book.write("B1", [["Tours"]])


# comments


def test_a_note_is_on_its_cell_for_other_programs_too(book):
    book.add_comment("Is this right?", at="Data!B2", author="Ann")
    book.add_comment("And this?", at=book.search("Gull")[0], author="Ben")
    book.add_comment("Later", at="'My notes'!A1", author="Ann")
    book = again(book)
    assert [(c.where, c.text, c.author) for c in book.comments] == [
        ("Data!B2", "Is this right?", "Ann"),
        ("Data!A3", "And this?", "Ben"),
        ("My notes!A1", "Later", "Ann"),
    ]
    seen = openpyxl.load_workbook(book.path)["Data"]
    assert (seen["B2"].comment.text, seen["B2"].comment.author) == ("Is this right?", "Ann")
    shapes = book.xml("xl/drawings/vmlDrawing1.vml").findall("{*}shape")
    assert len({shape.get("id") for shape in shapes}) == 2
    with pytest.raises(OfficeError, match="already has a comment"):
        book.add_comment("Again", at="B2")
    with pytest.raises(OfficeError, match="not a thread"):
        book.comments[0].reply("Yes")
    with pytest.raises(OfficeError, match="not one cell"):
        book.add_comment("x", at="A1:B2")


def test_removing_all_notes_leaves_no_trace(book):
    before = read(book.path)
    book.add_comment("One", at="B2")
    book.add_comment("Two", at="B3")
    book.comments[0].reword("One more")
    book = again(book)
    assert book.comments[0].text == "One more"
    book.comments[0].remove()
    assert [c.text for c in book.comments] == ["Two"]
    assert book.remove_comments() == 1
    after = read(book.save())
    assert set(after) == set(before) | {"xl/worksheets/_rels/sheet1.xml.rels"}
    assert b"legacyDrawing" not in after["xl/worksheets/sheet1.xml"]


def threaded(path):
    """A workbook with a thread on B2, and the note that Excel writes beside it for old programs."""
    kind = "application/vnd.ms-excel."
    thread = (
        f'{HEAD}<ThreadedComments xmlns="{NAMES["xtc"]}"><threadedComment ref="B2" '
        'dT="2026-01-02T03:04:05.00" personId="{P1}" id="{T1}"><text>Sure?</text></threadedComment>'
        "</ThreadedComments>"
    )
    people = (
        f'{HEAD}<personList xmlns="{NAMES["xtc"]}"><person displayName="Ann" id="{{P1}}"/>'
        "</personList>"
    )
    note = (
        f'{HEAD}<comments xmlns="{NAMES["x"]}"><authors><author>tc={{T1}}</author></authors>'
        '<commentList><comment ref="B2" authorId="0"><text><t>[Threaded comment]</t></text>'
        "</comment></commentList></comments>"
    )
    return xlsx(
        path,
        parts={
            "xl/threadedComments/threadedComment1.xml": (thread, kind + "threadedcomments+xml"),
            "xl/persons/person.xml": (people, kind + "person+xml"),
            "xl/comments1.xml": (note, SHEETS + "comments+xml"),
        },
        links=[
            (
                "rId9",
                "http://schemas.microsoft.com/office/2017/10/relationships/person",
                "persons/person.xml",
            )
        ],
        sheet_links=[
            (
                "rId1",
                "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                "../threadedComments/threadedComment1.xml",
            ),
            ("rId2", "comments", "../comments1.xml"),
        ],
    )


def test_a_thread_is_listed_once_and_can_be_answered_and_resolved(tmp_path):
    book = Xlsx(threaded(tmp_path / "t.xlsx"))
    (comment,) = book.comments
    assert (comment.text, comment.author, comment.where) == ("Sure?", "Ann", "Data!B2")
    comment.reply("Yes.", author="Ben")
    comment.resolve()
    book = again(book)
    (comment,) = book.comments
    assert comment.resolved
    assert [(r.text, r.author) for r in comment.replies] == [("Yes.", "Ben")]
    assert book.remove_comments() == 2
    assert not [name for name in book.parts if "omment" in name]


def test_a_document_of_another_kind_is_refused(tmp_path):
    docx(tmp_path / "a.docx", para("x")).rename(tmp_path / "a.xlsx")
    with pytest.raises(OfficeError, match=r"a\.xlsx: it is not a spreadsheet"):
        Xlsx(tmp_path / "a.xlsx")


def test_a_picture_is_at_the_cell_under_its_corner(tmp_path):
    drawing = (
        f"{HEAD}<xdr:wsDr {names('xdr', 'a', 'r')}><xdr:twoCellAnchor><xdr:from>"
        "<xdr:col>1</xdr:col><xdr:row>2</xdr:row></xdr:from><xdr:pic><xdr:nvPicPr>"
        "<xdr:cNvPr id='1' name='Map' descr='A map'/></xdr:nvPicPr>"
        "<xdr:blipFill><a:blip r:embed='rId1'/></xdr:blipFill></xdr:pic>"
        "</xdr:twoCellAnchor></xdr:wsDr>"
    )
    book = Xlsx(
        xlsx(
            tmp_path / "p.xlsx",
            parts={"xl/drawings/drawing1.xml": (drawing, "application/xml")},
            sheet_links=[("rId1", "drawing", "../drawings/drawing1.xml")],
        )
    )
    (picture,) = book.pictures
    assert (picture.where, picture.alt, picture.part) == ("Data!B3", "A map", "")
