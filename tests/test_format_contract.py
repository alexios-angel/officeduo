"""What every format must do: those that ship, and the one of docs/extending.md."""

import re

import pytest
from packages import docx, odf, para, read, run, xlsx
from test_pptx import deck_file
from tides import example

import officeduo
from officeduo.errors import OfficeError
from officeduo.formats import FORMATS, abilities, register
from officeduo.formats.contract import Format

WORDS = "Heron in teh bay"


def _tides(path):
    path.write_text(f"04:10 {WORDS}\n\n16:40 low\n", newline="\n")
    return path


def _pptx(path):
    deck = officeduo.Pptx(deck_file(path))
    deck.replace("Boats and ferries in teh bay", WORDS)
    deck.replace("Trips", "low")
    return deck.save()


CELL = '<table:table-cell office:value-type="string"><text:p>{}</text:p></table:table-cell>'
CELLS = CELL.format(WORDS) + CELL.format("low")
SAMPLES = {
    ".docx": lambda path: docx(path, para("Heron ", run("in t", "<w:b/>"), "eh bay"), para("low")),
    ".xlsx": lambda path: xlsx(
        path,
        f'<row r="1"><c r="A1" t="inlineStr"><is><t>{WORDS}</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>low</t></is></c></row>',
    ),
    ".pptx": _pptx,
    ".odt": lambda path: odf(path, "text", f"<text:p>{WORDS}</text:p><text:p>low</text:p>"),
    ".ods": lambda path: odf(
        path,
        "spreadsheet",
        f'<table:table table:name="Data"><table:table-row>{CELLS}</table:table-row></table:table>',
    ),
    ".odp": lambda path: odf(
        path,
        "presentation",
        f"<draw:page><draw:frame><draw:text-box><text:p>{WORDS}</text:p><text:p>low</text:p>"
        "</draw:text-box></draw:frame></draw:page>",
    ),
    ".tides": _tides,
}


@pytest.fixture(autouse=True, scope="module")
def outside():
    space = {}
    exec(example("class Tides"), space)
    yield space["Tides"]
    FORMATS.unregister(".tides")


@pytest.fixture(params=SAMPLES)
def document(request, tmp_path):
    return officeduo.open(SAMPLES[request.param](tmp_path / f"sample{request.param}"))


def again(document):
    return officeduo.open(document.save())


def test_every_ending_has_a_sample():
    kinds = {FORMATS[ending] for ending in SAMPLES}
    assert kinds == set(FORMATS.values())


def test_it_says_what_it_is(document):
    assert document.path.suffix in document.endings
    assert all(re.fullmatch(r"\.[a-z0-9]+", ending) for ending in document.endings)
    assert document.kind


def test_text_search_and_places(document):
    assert WORDS in document.text
    (found,) = document.search("teh")
    assert found.where
    assert found.match.string == WORDS
    assert [f.match[1] for f in document.search(re.compile("(b[a-z]y)"))] == ["bay"]
    assert document.search("whale") == []
    with pytest.raises(OfficeError, match="no words"):
        document.search("")


def test_replacing(document):
    before = document.path.read_bytes()
    assert document.replace("teh", "the") == 1
    assert document.path.read_bytes() == before  # nothing is written before save
    document = again(document)
    assert "Heron in the bay" in document.text
    assert document.replace("the", "the") == 0
    assert document.replace(re.compile(r"(\w+) in"), r"\1s at") == 1
    assert document.replace("bay", lambda match: match[0].upper()) == 1
    assert "Herons at the BAY" in again(document).text


def test_what_was_not_changed_comes_out_the_same(document, tmp_path):
    _ = document.text, document.search("Heron"), document.replace("whale", "x")
    for ability, names in FACTS.items():
        if isinstance(document, ability):
            for name in names:
                getattr(document, name)
    copy = document.save(tmp_path / f"copy{document.path.suffix}")
    if document.path.suffix == ".tides":
        assert copy.read_bytes() == document.path.read_bytes()
    else:
        assert list(read(copy).items()) == list(read(document.path).items())


FACTS = {
    abilities.Comments: ["comments"],
    abilities.Changes: ["changes"],
    abilities.Outline: ["paragraphs", "headings", "tables"],
    abilities.Pictures: ["pictures"],
    abilities.Cells: ["sheet_names"],
    abilities.Slides: ["slides"],
    abilities.Properties: ["properties"],
    abilities.Xml: ["parts"],
}


def test_comments(document):
    assert isinstance(document, abilities.Comments)  # all formats here have them
    (found,) = document.search("Heron in")
    before = document.text
    document.add_comment("Sure?", at=found)
    document = again(document)
    (comment,) = document.comments
    assert (comment.where, comment.text) == (found.where, "Sure?")
    comment.reword("Really?")
    assert [c.text for c in again(document).comments] == ["Really?"]
    assert WORDS in document.text
    with pytest.raises(OfficeError):
        document.add_comment("x", at="nowhere at all")
    document.add_comment("How low?", at=document.search("low")[0])
    document = again(document)
    assert len(document.comments) == 2
    assert document.remove_comments() == 2
    assert again(document).comments == []
    assert document.text == before


def test_comments_that_go_one_by_one(document):
    before = document.text
    for word in ("Heron", "low"):
        document.add_comment(f"{word}?", at=document.search(word)[0])
    document = again(document)
    for comment in document.comments:
        comment.reword(f"{comment.text}!")
    document = again(document)
    left = document.comments
    assert {comment.text for comment in left} == {"Heron?!", "low?!"}
    for comment in left:
        comment.remove()
        assert document.text == before
    assert again(document).comments == []
    assert document.text == before


def test_saving_as_another_format_is_refused(document, tmp_path):
    with pytest.raises(OfficeError, match=r"officeduo\.convert"):
        document.save(tmp_path / "a.pdf")
    assert not (tmp_path / "a.pdf").exists()


def test_files_that_cannot_be_read(document, tmp_path):
    ending = document.path.suffix
    with pytest.raises(OfficeError, match=f"none{ending} is not there"):
        officeduo.open(tmp_path / f"none{ending}")
    (tmp_path / f"bad{ending}").write_bytes(b"\xff\xfe\x00nothing")
    with pytest.raises(OfficeError, match=f"bad{ending}"):
        officeduo.open(tmp_path / f"bad{ending}")


def test_a_format_without_a_method_cannot_be_used(tmp_path):
    class Half(Format):
        endings = (".half",)
        kind = "half"

    register(Half)
    try:
        with pytest.raises(TypeError, match="abstract"):
            officeduo.open(tmp_path / "a.half")
    finally:
        FORMATS.unregister(".half")
