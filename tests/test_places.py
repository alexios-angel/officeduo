"""New words stand where the old ones ended, and what came back stands where it was."""

import random
import re

import pytest
from made_up import Token, bare, make_pptx, read_docx, read_odt, read_pptx, settle_docx, settle_odt
from packages import docx, odf, pack, para, read, run
from test_docx_things import THINGS

import officeduo
from officeduo.errors import OfficeError


def line(tokens):
    """The words and signs of a paragraph, with | for everything else."""
    return "".join("|" if token.kind == "thing" else token.value for token in tokens)


@pytest.mark.parametrize("track", [False, True])
@pytest.mark.parametrize("old", ["boat", "a boat"])
@pytest.mark.parametrize("name", [name for name in THINGS if name not in ("comment", "field")])
def test_letters_at_the_end_of_a_word_stay_before_what_follows(tmp_path, name, old, track):
    thing = THINGS[name][0]
    path = docx(
        tmp_path / "a.docx",
        f'<w:p><w:r><w:t>a boat</w:t>{thing}<w:t xml:space="preserve"> sails</w:t></w:r></w:p>',
    )
    paper = officeduo.Docx(path)
    before = read_docx(paper)
    if track:
        with paper.tracking():
            assert paper.replace(old, f"{old}s") == 1
        assert settle_docx(paper, False) == before
        after = settle_docx(paper, True)
    else:
        assert paper.replace(old, f"{old}s") == 1
        after = read_docx(paper)
    assert line(after[0]) == line(before[0]).replace("boat", "boats")


ODT = {
    "tab": "<text:tab/>",
    "line": "<text:line-break/>",
    "note": '<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation>'
    "<text:note-body><text:p>Why</text:p></text:note-body></text:note>",
    "page seen": "<text:soft-page-break/>",
    "nothing": "",
}


@pytest.mark.parametrize("track", [False, True])
@pytest.mark.parametrize("name", ODT)
def test_the_same_in_a_libreoffice_text(tmp_path, name, track):
    look = '<text:span text:style-name="T1">'
    body = f"<text:p>the {look}old boat{ODT[name]} here</text:span></text:p>"
    paper = officeduo.Odt(odf(tmp_path / "a.odt", "text", body))
    before = read_odt(paper)
    if track:
        with paper.tracking():
            assert paper.replace("boat", "boats") == 1
        assert settle_odt(paper, False) == before
        after = settle_odt(paper, True)
    else:
        assert paper.replace("boat", "boats") == 1
        after = read_odt(paper)
    assert line(after[0]) == line(before[0]).replace("boat", "boats")
    letters = [token for token in after[0] if token.value == "s"]
    assert letters == [Token("letter", "s", before[0][5].look)]


def slide(tmp_path, content):
    deck = make_pptx(random.Random(1), tmp_path / "a.pptx")
    parts, name = read(deck.path), "ppt/slides/slide1.xml"
    made = re.sub(
        r"(?s)<a:p>.*?</a:p>", lambda _: f"<a:p>{content}</a:p>", parts[name].decode(), count=1
    )
    return officeduo.Pptx(pack(deck.path, {**parts, name: made}))


def test_the_same_on_a_slide(tmp_path):
    deck = slide(tmp_path, "<a:r><a:t>a boat</a:t></a:r><a:br/><a:r><a:t>sails</a:t></a:r>")
    assert deck.replace("boat", "boats") == 1
    assert line(read_pptx(deck)[0]) == "a boats\nsails"


SIGNS = {
    ("docx", "\t"): "<w:r><w:tab/></w:r>",
    ("docx", "\n"): "<w:r><w:br/></w:r>",
    ("docx", "-"): "<w:r><w:noBreakHyphen/></w:r>",
    ("odt", "\t"): "<text:tab/>",
    ("odt", "\n"): "<text:line-break/>",
    ("pptx", "\n"): "<a:br/>",
}


@pytest.mark.parametrize(("kind", "sign"), SIGNS)
def test_new_words_beside_a_sign_that_has_no_words_there(tmp_path, kind, sign):
    def made(left, right):
        middle = SIGNS[kind, sign]
        if kind == "docx":
            sides = [run(words) if words else "" for words in (left, right)]
            return officeduo.Docx(
                docx(tmp_path / "a.docx", f"<w:p>{middle.join(sides)}</w:p>")
            ), read_docx
        if kind == "odt":
            body = f"<text:p>{left}{middle}{right}</text:p>"
            return officeduo.Odt(odf(tmp_path / "a.odt", "text", body)), read_odt
        sides = [f"<a:r><a:t>{words}</a:t></a:r>" if words else "" for words in (left, right)]
        return slide(tmp_path, middle.join(sides)), read_pptx

    for left, right, old, new in (
        ("boat", "", sign, f"{sign}X"),
        ("boat", "", f"boat{sign}", f"boat{sign}X"),
        ("", "boat", sign, f"X{sign}"),
        ("", "boat", f"{sign}boat", f"X{sign}boat"),
    ):
        document, tokens = made(left, right)
        assert document.replace(old, new) == 1
        assert line(tokens(document)[0]) == f"{left}{sign}{right}".replace(old, new)


PAGE = {
    "docx": [
        '<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>',
        '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> NUMPAGES </w:instrText>'
        '<w:fldChar w:fldCharType="separate"/><w:t>3</w:t><w:fldChar w:fldCharType="end"/></w:r>',
    ],
    "odt": ["<text:page-number>3</text:page-number>", "<text:page-count>3</text:page-count>"],
    "pptx": ['<a:fld id="{1}" type="slidenum"><a:t>3</a:t></a:fld>'],
}


@pytest.mark.parametrize(
    ("kind", "page"), [(kind, page) for kind, pages in PAGE.items() for page in pages]
)
def test_a_page_number_is_no_word(tmp_path, kind, page):
    def paper():
        if kind == "docx":
            body = f"<w:p>{run('Page ')}{page}{run(' of 3')}</w:p>"
            return officeduo.Docx(docx(tmp_path / "a.docx", body))
        if kind == "odt":
            body = f"<text:p>Page {page} of 3</text:p>"
            return officeduo.Odt(odf(tmp_path / "a.odt", "text", body))
        sides = [f"<a:r><a:t>{words}</a:t></a:r>" for words in ("Page ", " of 3")]
        return slide(tmp_path, page.join(sides))

    document = paper()
    assert document.replace("3", "4") == 1
    assert document.left_alone == 1
    assert "Page 3 of 4" in document.text
    for old, new in (("Page 3", "Here"), ("3 of", "4 of")):
        document = paper()
        assert document.replace(old, new) == 0
        assert document.left_alone == 1
        assert "Page 3 of 3" in document.text


# an earlier version


def table(*words):
    cells = "".join(f"<w:tc>{para(word)}</w:tc>" for word in words)
    return f"<w:tbl><w:tblPr/><w:tr>{cells}</w:tr></w:tbl>"


@pytest.mark.parametrize(
    "new",
    [
        [para("One")],
        [table("Two")],
        [para("Three"), table("Four")],
        [para("Five"), para("One")],
        [table("Four"), para("Three"), table("Two")],
        [para("Something else"), table("Six", "Seven"), para("Five")],
    ],
)
def test_paragraphs_and_tables_come_back_in_their_order(tmp_path, new):
    old = [para("One"), table("Two"), para("Three"), table("Four"), para("Five")]
    before = officeduo.Docx(docx(tmp_path / "old.docx", *old))
    paper = officeduo.Docx(docx(tmp_path / "new.docx", *new))
    accepted = read_docx(paper)
    paper.mark_changes(tmp_path / "old.docx")
    assert settle_docx(paper, True) == accepted
    assert bare(settle_docx(paper, False)) == bare(read_docx(before))


def test_a_field_goes_or_stays_as_a_whole(tmp_path):
    simple, parts = PAGE["docx"][0], PAGE["docx"][1].replace("NUMPAGES", "PAGE")
    old, new = (f"<w:p>{run('See page ')}{field}{run(' there')}</w:p>" for field in (parts, simple))
    before = read_docx(officeduo.Docx(docx(tmp_path / "old.docx", old)))
    paper = officeduo.Docx(docx(tmp_path / "new.docx", new))
    after = read_docx(paper)
    paper.mark_changes(tmp_path / "old.docx")
    assert bare(settle_docx(paper, False)) == bare(before)
    assert settle_docx(paper, True) == after


def test_another_picture_in_the_same_place_is_not_the_same(tmp_path):
    drawing = '<w:r><w:drawing><wp:inline><a:blip r:embed="rId9"/></wp:inline></w:drawing></w:r>'
    for name, picture in (("old", b"boat"), ("new", b"gull")):
        parts = {"word/media/a.png": (picture, None)}
        path = tmp_path / f"{name}.docx"
        docx(path, para("See ", drawing), parts=parts, links=[("rId9", "image", "media/a.png")])
    paper = officeduo.Docx(tmp_path / "new.docx")
    with pytest.raises(OfficeError, match="cannot be brought back"):
        paper.mark_changes(tmp_path / "old.docx")
