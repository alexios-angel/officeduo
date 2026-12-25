import re
import zipfile

import pytest
from packages import HEAD, names, odf, read

from officeduo import Odp, Ods, Odt
from officeduo.errors import OfficeError
from officeduo.formats.odf.cells import stored, typed
from officeduo.formats.xml import qn

LETTER = """<text:h text:outline-level="1">Harbour<text:s text:c="2"/>report</text:h>
<text:p text:style-name="Body">Ferry traf<text:span text:style-name="T1">fic rose</text:span> by a\
 third<text:tab/>in <text:a xlink:href="https://example.org">teh</text:a> spring.</text:p>
<table:table><table:table-row><table:table-cell><text:p>Heron</text:p></table:table-cell>\
<table:table-cell><text:p>12</text:p><text:p>trips</text:p></table:table-cell></table:table-row>\
</table:table>
<text:p>In teh autumn it fell.<text:note><text:note-body><text:p>Not in teh south.</text:p>\
</text:note-body></text:note></text:p>
<text:p><draw:frame draw:name="Boat"><draw:image xlink:href="Pictures/boat.png"/></draw:frame>\
</text:p>"""
FOOTER = f"""{HEAD}<office:document-styles {names("office", "style", "text")}><office:master-styles>
<style:master-page><style:footer><text:p>Printed in teh office</text:p></style:footer>
</style:master-page></office:master-styles></office:document-styles>"""


@pytest.fixture
def letter(tmp_path):
    return Odt(odf(tmp_path / "letter.odt", "text", LETTER, {"styles.xml": FOOTER}))


def again(document):
    return type(document)(document.save())


# words


def test_words_are_read_with_their_blanks_and_places(letter):
    assert letter.text.splitlines()[:2] == [
        "Harbour  report",
        "Ferry traffic rose by a third\tin teh spring.",
    ]
    assert [found.where for found in letter.search("teh")] == [
        "paragraph 2",
        "paragraph 6",
        "note",
        "footer",
    ]


def test_new_words_keep_the_look_and_the_link(letter):
    assert letter.replace("teh", "the") == 4
    assert letter.replace("traffic rose", "trips  grew\ta lot") == 1
    seen = again(letter)
    assert "Ferry trips  grew\ta lot by a third\tin the spring." in seen.text
    assert [a.text for a in seen.xpath("//text:a")] == ["the"]
    (span,) = seen.xpath("//text:p[2]//text:span | //text:p[1]//text:span")
    assert span.text is None or "grew" not in span.text  # the first letter was outside of it


def test_all_words_of_a_paragraph_can_go(letter):
    assert letter.replace(re.compile("^In teh.*fell.$"), "") == 1
    assert letter.replace("  ", " ") == 1
    seen = again(letter)
    assert seen.paragraphs[0].text == "Harbour report"
    assert seen.paragraphs[5].text == ""


def test_what_was_not_changed_stays_as_it_was(letter):
    before = read(letter.path)
    letter.replace("Ferry", "Boat")
    after = read(letter.save())
    assert list(after) == list(before)
    assert [name for name in before if before[name] != after[name]] == ["content.xml"]
    with zipfile.ZipFile(letter.path) as archive:
        assert archive.infolist()[0].filename == "mimetype"
        assert archive.infolist()[0].compress_type == zipfile.ZIP_STORED


def test_outline_and_pictures(letter):
    assert [(h.where, h.text, h.level) for h in letter.headings] == [
        ("paragraph 1", "Harbour  report", 1)
    ]
    assert letter.paragraphs[1].style == "Body"
    assert letter.tables[0].rows == [["Heron", "12\ntrips"]]
    (picture,) = letter.pictures
    assert (picture.where, picture.name, picture.part, picture.alt) == (
        "paragraph 7",
        "Boat",
        "Pictures/boat.png",
        "",
    )
    picture.alt = "A heron on a boat"
    assert again(letter).pictures[0].alt == "A heron on a boat"


def test_the_author_is_who_made_the_file(letter):
    letter.properties["author"] = "Ada Reed"
    letter.properties["title"] = "Harbour"
    seen = again(letter)
    assert dict(seen.properties) == {"title": "Harbour", "author": "Ada Reed"}
    assert seen.xpath("//meta:initial-creator", "meta.xml")[0].text == "Ada Reed"
    del seen.properties["title"]
    assert dict(again(seen).properties) == {"author": "Ada Reed"}


# comments


def test_a_comment_is_on_its_words(letter):
    letter.add_comment("Which one?", at="fic rose by", author="Ada")
    letter.add_comment("Two\nlines", at=letter.search("teh")[1])
    seen = again(letter)
    assert [(c.where, c.text, c.author, c.anchor) for c in seen.comments] == [
        ("paragraph 2", "Which one?", "Ada", "fic rose by"),
        ("paragraph 6", "Two\nlines", "officeduo", "teh"),
    ]
    assert seen.text == letter.text
    assert "Which" not in seen.text
    with pytest.raises(OfficeError, match="no words 'whale'"):
        seen.add_comment("x", at="whale")


def test_answering_rewording_resolving_and_removing(letter):
    letter.add_comment("Really?", at="Ferry", author="Ada")
    letter.comments[0].reply("Yes.", "Ben")
    seen = again(letter)
    (comment,) = seen.comments
    assert [(r.text, r.author, r.anchor) for r in comment.replies] == [("Yes.", "Ben", "Ferry")]
    comment.replies[0].reply("Sure.", "Cy")
    comment.reword("Really so?")
    comment.resolve()
    seen = again(seen)
    (comment,) = seen.comments
    assert (comment.text, comment.resolved, len(comment.replies)) == ("Really so?", True, 2)
    assert seen.remove_comments(author="Ben") == 1
    assert seen.remove_comments() == 2
    last = again(seen)
    assert last.comments == []
    assert last.xpath("//office:annotation-end") == []
    assert last.text == letter.text


# tracked changes


def test_tracking_marks_only_the_letters_that_change(letter):
    with letter.tracking("Ada"):
        assert letter.replace("teh spring", "the spring") == 1
        assert letter.replace("rose", "grew") == 1
        assert letter.replace("Heron", "Gull and Heron") == 1
    seen = again(letter)
    assert [(c.where, c.kind, c.text, c.author) for c in seen.changes] == [
        ("paragraph 2", "deleted", "rose", "Ada"),
        ("paragraph 2", "inserted", "grew", "Ada"),
        ("paragraph 2", "deleted", "eh", "Ada"),
        ("paragraph 2", "inserted", "he", "Ada"),
        ("paragraph 3", "inserted", "Gull and ", "Ada"),
    ]
    assert "Ferry traffic grew by a third\tin the spring." in seen.text


def test_an_error_while_tracking_leaves_the_document_as_it_was(letter):
    before = letter.text
    with pytest.raises(ZeroDivisionError), letter.tracking():
        letter.replace("teh", "the")
        1 / 0  # noqa: B018 an error is wanted
    assert letter.text == before
    assert letter.changes == []
    letter.replace("teh", "the")
    assert letter.changes == []


def test_changes_in_a_footer(letter):
    with letter.tracking("Ada"):
        letter.replace("Printed in", "Made in")
    assert [(c.where, c.kind, c.text) for c in again(letter).changes] == [
        ("footer", "deleted", "Printed"),
        ("footer", "inserted", "Made"),
    ]


def test_an_insertion_over_two_paragraphs(tmp_path):
    body = (
        '<text:tracked-changes><text:changed-region text:id="ct1"><text:insertion>'
        "<office:change-info><dc:creator>Ada</dc:creator><dc:date>2026-01-02T03:04:05</dc:date>"
        "</office:change-info></text:insertion></text:changed-region></text:tracked-changes>"
        '<text:p>One <text:change-start text:change-id="ct1"/>two</text:p><text:p>three</text:p>'
        '<text:p>four<text:change-end text:change-id="ct1"/> five</text:p>'
    )
    seen = Odt(odf(tmp_path / "a.odt", "text", body))
    (change,) = seen.changes
    assert (change.where, change.text) == ("paragraph 1", "two\nthree\nfour")
    assert change.date == "2026-01-02T03:04:05"


# spreadsheets


def number(value, more=""):
    return (
        f'<table:table-cell office:value-type="float" office:value="{value}"{more}>'
        f"<text:p>{value}</text:p></table:table-cell>"
    )


def text(words):
    return (
        f'<table:table-cell office:value-type="string"><text:p>{words}</text:p></table:table-cell>'
    )


TRIPS = f"""<table:table table:name="Data">
<table:table-row>{text("Boat")}{text("Trips")}</table:table-row>
<table:table-row>{text("Heron")}{number(12)}{number(24, ' table:formula="of:=[.B2]*2"')}\
</table:table-row>
<table:table-row table:number-rows-repeated="3">{number(7, ' table:number-columns-repeated="2"')}\
<table:table-cell office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p>\
</table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="1048571"><table:table-cell table:style-name="wide" \
table:number-columns-repeated="16384"/></table:table-row></table:table>
<table:table table:name="My notes"><table:table-row>\
<table:table-cell/></table:table-row></table:table>"""


@pytest.fixture
def trips(tmp_path):
    return Ods(odf(tmp_path / "trips.ods", "spreadsheet", TRIPS))


def test_reading_cells_that_are_stored_once(trips):
    assert trips.sheet_names == ["Data", "My notes"]
    assert trips.read("Data") == [
        ["Boat", "Trips", None],
        ["Heron", 12, 24],
        [7, 7, True],
        [7, 7, True],
        [7, 7, True],
    ]
    assert trips.read("B4:C6") == [[7, True], [7, True], [None, None]]
    assert trips.formulas("Data!B2:C2") == [["", "=B2*2"]]
    assert trips.read("My notes") == []


def test_writing_splits_only_what_it_must(trips):
    trips.write("Data!B4", [["Gull", '=SUM(A1:B2,"a,b")'], [False, None]])
    trips.write("'My notes'!C3", [[1.5]])
    seen = again(trips)
    assert seen.read("Data") == [
        ["Boat", "Trips", None],
        ["Heron", 12, None],  # its result is worked out again by a program
        [7, 7, True],
        [7, "Gull", None],
        [7, False, None],
    ]
    assert seen.formulas("Data!C2:C4") == [["=B2*2"], [""], ['=SUM(A1:B2,"a,b")']]
    assert seen.read("My notes!C3") == [[1.5]]
    looks = {cell.get(qn("table:style-name")) for cell in seen.xpath("//table:table-cell")}
    assert "wide" in looks
    assert len(seen.xpath("//table:table[1]/table:table-row")) == 6


def test_what_a_cell_cannot_hold(trips):
    for rows in ([[object()]], [[float("nan")]]):
        with pytest.raises(OfficeError, match="cell"):
            trips.write("Data!A1", rows)
    with pytest.raises(OfficeError, match="do not fit"):
        trips.write("Data!XFD1", [[1, 2]])
    with pytest.raises(OfficeError, match="Data!A1"):
        trips.write("Data", [[1]])


def test_replacing_in_cells_leaves_formulas_and_numbers(trips):
    assert trips.replace("2", "3") == 0  # neither the 12 nor the 24, which a formula works out
    assert trips.replace("Heron", "Gull") == 1
    seen = again(trips)
    assert seen.read("Data!A2:B2") == [["Gull", 12]]
    assert [found.where for found in seen.search("7")][:3] == ["Data!A3", "Data!B3", "Data!A4"]


def test_a_comment_on_a_cell(trips):
    trips.add_comment("Is this so?", at="Data!B4", author="Ada")
    seen = again(trips)
    (comment,) = seen.comments
    assert (comment.where, comment.text, comment.author) == ("Data!B4", "Is this so?", "Ada")
    assert seen.read("Data!A4:C4") == [[7, 7, True]]
    with pytest.raises(OfficeError, match="already has a comment"):
        seen.add_comment("x", at="Data!B4")
    with pytest.raises(OfficeError, match="not one cell"):
        seen.add_comment("x", at="Data!B4:C5")


@pytest.mark.parametrize(
    ("people", "file"),
    [
        ("=A1+$B$2", "of:=[.A1]+[.$B$2]"),
        ("=SUM(A1:B2,Data!C3)", "of:=SUM([.A1:.B2];[$Data.C3])"),
        ("=SUM('My ''own'' sheet'!A1:B2)", "of:=SUM([$'My ''own'' sheet'.A1:.B2])"),
        ('="A1, B2"&A1', 'of:="A1, B2"&[.A1]'),
        ("=SUM({1,2;3,4})", "of:=SUM({1;2|3;4})"),
        ("=SUM(A:B)", "of:=SUM([.A:.B])"),
        ("=LOG10(100)+rate", "of:=LOG10(100)+rate"),
    ],
)
def test_formulas_both_ways(people, file):
    assert stored(people) == file
    assert typed(file) == people


# presentations

DAYS = """<draw:page draw:name="one"><draw:frame presentation:class="title"><draw:text-box>
<text:p>Harbour days</text:p></draw:text-box></draw:frame>
<draw:custom-shape><text:p>Boats and <text:span>fer</text:span>ries</text:p>\
<text:p>in teh bay</text:p></draw:custom-shape><presentation:notes><draw:page-thumbnail/>
<draw:frame presentation:class="notes"><draw:text-box><text:p>Say hello.</text:p></draw:text-box>
</draw:frame></presentation:notes></draw:page>
<draw:page draw:name="two"><draw:frame><draw:text-box><text:p>Trips</text:p></draw:text-box>
</draw:frame></draw:page>"""


@pytest.fixture
def days(tmp_path):
    return Odp(odf(tmp_path / "days.odp", "presentation", DAYS))


def test_slides_and_notes(days):
    first, second = days.slides
    assert (first.title, first.texts, first.notes) == (
        "Harbour days",
        ["Harbour days", "Boats and ferries\nin teh bay"],
        "Say hello.",
    )
    assert (second.title, second.texts, second.notes) == ("", ["Trips"], "")
    days.set_notes(1, "One\nTwo")
    days.set_notes(2, "Three")
    assert days.replace("ferries", "ships") == 1
    seen = again(days)
    assert [slide.notes for slide in seen.slides] == ["One\nTwo", "Three"]
    assert [found.where for found in seen.search(re.compile("ships|Two"))] == [
        "slide 1",
        "slide 1 notes",
    ]
    with pytest.raises(OfficeError, match="slide 1 to slide 2"):
        days.set_notes(3, "x")


def test_a_comment_on_a_slide(days):
    days.add_comment("Nice.", at="slide 2", author="Ada")
    days.add_comment("Which?", at=days.search("ferries")[0])
    assert [(c.where, c.text) for c in again(days).comments] == [
        ("slide 1", "Which?"),
        ("slide 2", "Nice."),
    ]


def test_another_kind_inside(tmp_path):
    odf(tmp_path / "a.odt", "spreadsheet", TRIPS)
    with pytest.raises(OfficeError, match=r"a\.odt: it is not a text"):
        Odt(tmp_path / "a.odt")
