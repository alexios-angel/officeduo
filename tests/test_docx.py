import re
from datetime import UTC, datetime, timedelta

import docx as python_docx
import pytest
from docx.shared import Inches
from packages import DOCX, HEAD, TABLE, docx, names, para, read, report, run

from officeduo import Docx
from officeduo.errors import OfficeError


@pytest.fixture
def paper(tmp_path):
    return Docx(report(tmp_path / "paper.docx"))


def again(document):
    """The document as it is on the disk after a save."""
    return Docx(document.save())


def recent(stamp):
    then = datetime.strptime(stamp, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=UTC)
    return timedelta(seconds=-2) <= datetime.now(UTC) - then < timedelta(minutes=1)


# text


def test_words_that_cross_runs_are_found_and_replaced_in_the_look_of_the_first(paper):
    assert [found.where for found in paper.search("traffic")] == ["paragraph 2"]
    assert paper.replace("Ferry traffic rose", "Bus traffic fell") == 1
    assert paper.replace(re.compile(r"\bteh\b"), "the") == 2
    lines = [p.text for p in python_docx.Document(paper.save()).paragraphs]
    assert lines[1:] == ["Bus traffic fell by a third in the spring.", "In the autumn it fell."]


def test_an_emptied_run_does_not_stay_behind(paper):
    paper.replace("traffic rose", "traffic")
    assert not paper.xpath("//w:r[not(w:t[string()])]")


def test_groups_and_functions_work_as_in_re(paper):
    paper.replace(re.compile(r"(\w+) report"), r"Report of the \1")
    paper.replace(re.compile("spring|autumn"), lambda match: match.group().upper())
    assert paper.text.splitlines()[0] == "Report of the Harbour"
    assert "SPRING" in paper.text
    assert "AUTUMN" in paper.text


def test_tabs_and_line_breaks_in_new_words_become_elements(paper):
    paper.replace("Harbour report", "Harbour\treport\n2026")
    assert again(paper).text.startswith("Harbour\treport\n2026\n")
    assert len(paper.xpath("//w:tab")) == len(paper.xpath("//w:br")) == 1


def test_a_place_that_already_has_the_new_words_is_no_change(paper):
    assert paper.replace("Harbour", "Harbour") == 0


def test_links_fields_boxes_controls_notes_and_headers(tmp_path):
    box = "<w:txbxContent>" + para("In the box") + "</w:txbxContent>"
    body = (
        para("See ", f'<w:hyperlink r:id="rId9">{run("the ti")}{run("mes")}</w:hyperlink>', "."),
        para(
            '<w:r><w:instrText>PAGE</w:instrText></w:r><w:fldSimple w:instr="DATE">'
            + run("May")
            + "</w:fldSimple>"
        ),
        f"<w:sdt><w:sdtContent>{para('A choice')}</w:sdtContent></w:sdt>",
        para(
            f"<w:r><mc:AlternateContent><mc:Choice Requires='wps'>{box}</mc:Choice>"
            f"<mc:Fallback>{box}</mc:Fallback></mc:AlternateContent></w:r>",
            "Around",
        ),
        para(
            "Gone: ",
            '<w:del w:id="1" w:author="Ann"><w:r><w:delText>old</w:delText></w:r></w:del>',
            f'<w:moveTo w:id="2" w:author="Ann">{run("moved")}</w:moveTo>',
        ),
    )
    note = f'{HEAD}<w:footnotes {names("w")}><w:footnote w:id="1">{para("A note")}</w:footnote>'
    note += "</w:footnotes>"
    top = f"{HEAD}<w:hdr {names('w')}>{para('On top')}</w:hdr>"
    bottom = f"{HEAD}<w:ftr {names('w')}>{para('At the foot')}</w:ftr>"
    path = docx(
        tmp_path / "a.docx",
        *body,
        parts={
            "word/footnotes.xml": (note, DOCX + "footnotes+xml"),
            "word/header1.xml": (top, DOCX + "header+xml"),
            "word/footer1.xml": (bottom, DOCX + "footer+xml"),
        },
        links=[
            ("rId2", "footnotes", "footnotes.xml"),
            ("rId3", "header", "header1.xml"),
            ("rId4", "footer", "footer1.xml"),
        ],
    )
    document = Docx(path)
    assert document.text.splitlines() == [
        "See the times.",
        "May",
        "A choice",
        "Around",
        "In the box",
        "Gone: moved",
        "A note",
        "On top",
        "At the foot",
    ]
    assert document.replace("times", "tide table") == 1
    assert document.search("On top")[0].where == "header1 paragraph 1"
    assert document.replace("On top", "Above") == 1
    assert "tide table" in "".join(again(document).xpath("//w:hyperlink//w:t/text()"))


def test_words_that_moved_are_only_where_they_are_now(tmp_path):
    away = '<w:moveFrom w:id="1" w:author="Ann"><w:r><w:t>Boats</w:t></w:r></w:moveFrom>'
    here = '<w:moveTo w:id="2" w:author="Ann"><w:r><w:t>Boats</w:t></w:r></w:moveTo>'
    document = Docx(docx(tmp_path / "a.docx", para(away, "One "), para("Two ", here)))
    assert document.text == "One \nTwo Boats"
    assert document.replace("Boats", "Ships") == 1
    assert [(change.kind, change.text) for change in document.changes] == [
        ("moved from", "Boats"),
        ("moved to", "Ships"),
    ]


def test_what_was_not_changed_comes_out_byte_for_byte(paper):
    before = read(paper.path)
    paper.xpath("//w:p")  # looking at the XML changes nothing
    paper.save()
    assert read(paper.path) == before
    paper.replace("autumn", "winter")
    paper.save()
    after = read(paper.path)
    assert list(after) == list(before)
    assert {name for name in after if after[name] != before[name]} == {"word/document.xml"}
    assert b"<!-- kept -->" in after["word/document.xml"]


# comments


def test_a_comment_is_on_exactly_the_words(paper):
    text = paper.text
    paper.add_comment("By how much?", at="traffic rose by", author="Ann Lee")
    paper = again(paper)
    (comment,) = paper.comments
    assert (comment.where, comment.anchor) == ("paragraph 2", "traffic rose by")
    assert (comment.text, comment.author) == ("By how much?", "Ann Lee")
    assert recent(comment.date)
    assert paper.text == text
    (seen,) = python_docx.Document(paper.path).comments
    assert (seen.text, seen.author, seen.initials) == ("By how much?", "Ann Lee", "AL")


def test_comments_come_in_the_order_of_the_text(paper):
    paper.add_comment("second", at="autumn")
    paper.add_comment("first", at="Harbour")
    for found in paper.search("teh"):
        paper.add_comment("spelling", at=found)
    order = [c.text for c in again(paper).comments]
    assert order == ["first", "spelling", "spelling", "second"]
    assert {c.author for c in paper.comments} == {"officeduo"}


def test_replies_and_resolving_stay_with_a_reworded_comment(paper):
    paper.add_comment("Why?", at="fell", author="Ann")
    (comment,) = paper.comments
    comment.reply("Storms.", author="Ben")
    comment.resolve()
    comment.reword("Why is\nthat?")
    paper = again(paper)
    (comment,) = paper.comments
    assert (comment.text, comment.resolved) == ("Why is\nthat?", True)
    assert [(r.text, r.author, r.anchor) for r in comment.replies] == [("Storms.", "Ben", "fell")]
    comment.resolve(False)
    assert not again(paper).comments[0].resolved


def test_removing_all_comments_leaves_no_trace(paper):
    before = read(paper.path)
    paper.add_comment("Why?", at="fell", author="Ann")
    paper.comments[0].reply("Storms.", author="Ben")
    paper.save()
    assert paper.remove_comments() == 2
    paper.save()
    after = read(paper.path)
    assert list(after) == list(before)
    assert b"comment" not in after["word/document.xml"] + after["word/_rels/document.xml.rels"]
    assert b"comment" not in after["[Content_Types].xml"]


def test_one_author_can_be_removed_with_the_answers_to_others(paper):
    paper.add_comment("Why?", at="fell", author="Ann")
    paper.comments[0].reply("Storms.", author="Ben")
    paper.add_comment("Really?", at="third", author="Ben")
    assert paper.remove_comments(author="Ben") == 2
    (left,) = again(paper).comments
    assert (left.author, left.replies) == ("Ann", [])


@pytest.mark.parametrize("words", ["not there", ""])
def test_a_comment_needs_words_that_are_there(paper, words):
    with pytest.raises(OfficeError, match="no words"):
        paper.add_comment("x", at=words)


# outline, styles, sections, pictures, properties


def test_outline_uses_the_name_and_level_of_a_style_not_its_id(tmp_path):
    document = Docx(
        docx(
            tmp_path / "o.docx",
            para("One", style="Kop1"),
            para("Two", style="Chapter"),
            para("Text"),
            TABLE,
        )
    )
    assert [(h.text, h.style, h.level) for h in document.headings] == [
        ("One", "heading 1", 1),
        ("Two", "Chapter", 1),
    ]
    assert document.paragraphs[2].style == "Normal"
    (table,) = document.tables
    assert table.rows[1] == ["Heron", "12"]


def test_styles_and_sections_can_be_changed(paper):
    style = paper.styles["heading 1"]
    assert (style.get("bold"), style.get("size"), style.get("color")) == (True, 16, None)
    style.set(
        bold=False, color="#1F6FB2", align="center", space_after=6, font="Arial", line_spacing=1.5
    )
    paper.sections[0].landscape = True
    paper.sections[0].margins = {"left": 0.5}
    paper = again(paper)
    style = paper.styles["heading 1"]
    assert [
        style.get(n) for n in ("bold", "color", "align", "space_after", "font", "line_spacing")
    ] == [
        False,
        "#1F6FB2",
        "center",
        6,
        "Arial",
        1.5,
    ]
    order = [e.tag.rpartition("}")[2] for e in style.element.iter()]
    assert order.index("spacing") < order.index("jc") < order.index("outlineLvl")
    seen = python_docx.Document(paper.path).sections[0]
    assert (seen.page_width, seen.page_height, seen.left_margin) == (
        Inches(11),
        Inches(8.5),
        Inches(0.5),
    )
    with pytest.raises(OfficeError, match="no setting 'colour'"):
        style.set(colour="red")


PICTURE = (
    '<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Map"/><a:graphic><a:graphicData uri="u">'
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="map.png"/></pic:nvPicPr>'
    '<pic:blipFill><a:blip r:embed="rId7"/></pic:blipFill></pic:pic>'
    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
)


def test_pictures_and_their_alternative_text(tmp_path):
    path = docx(
        tmp_path / "p.docx",
        para("Map:"),
        para(PICTURE),
        links=[("rId7", "image", "media/map.png")],
        parts={"word/media/map.png": (b"\x89PNG invented", "")},
    )
    document = Docx(path)
    (picture,) = document.pictures
    assert (picture.where, picture.name, picture.part, picture.alt) == (
        "paragraph 2",
        "Map",
        "word/media/map.png",
        "",
    )
    picture.alt = "A map of the harbour"
    assert again(document).pictures[0].alt == "A map of the harbour"


def test_properties(paper):
    assert dict(paper.properties) == {}
    paper.properties["title"] = "Harbour"
    paper.properties["created"] = "2026-01-02T03:04:05Z"
    paper = again(paper)
    assert dict(paper.properties) == {"title": "Harbour", "created": "2026-01-02T03:04:05Z"}
    assert python_docx.Document(paper.path).core_properties.created.year == 2026
    del paper.properties["title"]
    assert "title" not in again(paper).properties
    with pytest.raises(OfficeError, match="there is no property 'colour'"):
        paper.properties["colour"] = "red"
