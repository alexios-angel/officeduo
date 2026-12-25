import re
import zipfile

import pptx as python_pptx
import pytest
from packages import HEAD, read
from pptx.util import Inches

from officeduo import Pptx
from officeduo.errors import OfficeError
from officeduo.formats.xml import NAMES


def deck_file(path):
    """A deck with a title slide, which has notes, and a slide with a table."""
    deck = python_pptx.Presentation()
    first = deck.slides.add_slide(deck.slide_layouts[0])
    first.shapes.title.text = "Harbour days"
    words = first.placeholders[1].text_frame.paragraphs[0]
    for text, bold in (("Boats and fer", False), ("ries", True), (" in teh bay", False)):
        run = words.add_run()
        run.text, run.font.bold = text, bold
    first.notes_slide.notes_text_frame.text = "Say hello."
    second = deck.slides.add_slide(deck.slide_layouts[5])
    second.shapes.title.text = "Trips"
    table = second.shapes.add_table(1, 2, Inches(1), Inches(2), Inches(4), Inches(1)).table
    table.cell(0, 0).text, table.cell(0, 1).text = "Heron", "12"
    deck.save(path)
    return path


@pytest.fixture
def deck(tmp_path):
    return Pptx(deck_file(tmp_path / "days.pptx"))


def again(document):
    return Pptx(document.save())


def test_slides_with_their_words_and_notes(deck):
    first, second = deck.slides
    assert (first.number, first.title, first.notes) == (1, "Harbour days", "Say hello.")
    assert first.texts == ["Harbour days", "Boats and ferries in teh bay"]
    assert second.texts == ["Trips", "Heron\n12"]
    assert [found.where for found in deck.search(re.compile("Heron|hello"))] == [
        "slide 1 notes",
        "slide 2",
    ]


def test_replacing_words_that_cross_runs(deck):
    assert deck.replace("ferries in teh", "ships\nin the") == 1
    assert deck.replace("hello", "welcome") == 1
    seen = python_pptx.Presentation(deck.save())
    frame = seen.slides[0].placeholders[1].text_frame
    assert frame.text == "Boats and ships\vin the bay"
    assert [run.font.bold for run in frame.paragraphs[0].runs] == [False, False, False]
    assert seen.slides[0].notes_slide.notes_text_frame.text == "Say welcome."


def test_notes_can_be_set_where_there_is_a_page_for_them(deck):
    deck.set_notes(1, "One\nTwo")
    assert again(deck).slides[0].notes == "One\nTwo"
    with pytest.raises(OfficeError, match="slide 2 has no page for notes"):
        deck.set_notes(2, "x")
    with pytest.raises(OfficeError, match="there are slide 1 to slide 2"):
        deck.set_notes(3, "x")


def test_old_comments(deck):
    before = read(deck.path)
    deck.add_comment("Which bay?", at="slide 1", author="Ann Lee")
    deck.add_comment("How many?", at=deck.search("Heron")[0], author="Ben")
    deck.add_comment("When?", at="slide 1", author="Ann Lee")
    deck = again(deck)
    assert [(c.where, c.text, c.author) for c in deck.comments] == [
        ("slide 1", "Which bay?", "Ann Lee"),
        ("slide 1", "When?", "Ann Lee"),
        ("slide 2", "How many?", "Ben"),
    ]
    deck.comments[0].reword("Which one?")
    assert again(deck).comments[0].text == "Which one?"
    for act in (lambda c: c.reply("x"), lambda c: c.resolve()):
        with pytest.raises(OfficeError, match="old format"):
            act(deck.comments[0])
    assert deck.remove_comments(author="Ben") == 1
    assert deck.remove_comments() == 2
    after = read(deck.save())
    assert {n for n in after if "omment" in n} == set()
    assert set(after) <= set(before) | {"ppt/slides/_rels/slide2.xml.rels"}
    python_pptx.Presentation(deck.path)


def with_thread(path):
    """The deck with a thread in the new format on its second slide."""
    deck_file(path)
    space, micro = NAMES["p188"], "http://schemas.microsoft.com/office/2018/10/relationships/"
    parts = read(path)
    parts["ppt/authors.xml"] = (
        f'{HEAD}<p188:authorLst xmlns:p188="{space}"><p188:author id="{{A}}" name="Ann" '
        'initials="A" userId="Ann" providerId="None"/></p188:authorLst>'
    )
    parts["ppt/comments/modernComment_1.xml"] = (
        f'{HEAD}<p188:cmLst xmlns:p188="{space}" xmlns:a="{NAMES["a"]}"><p188:cm id="{{C}}" '
        'authorId="{A}" created="2026-01-02T03:04:05.000"><p188:txBody><a:bodyPr/><a:lstStyle/>'
        "<a:p><a:r><a:t>Sure?</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>"
    )
    thread = "../comments/modernComment_1.xml"
    for name, link in (
        (
            "ppt/_rels/presentation.xml.rels",
            f'<Relationship Id="rA" Type="{micro}authors" Target="authors.xml"/>',
        ),
        (
            "ppt/slides/_rels/slide2.xml.rels",
            f'<Relationship Id="rC" Type="{micro}comments" Target="{thread}"/>',
        ),
    ):
        parts[name] = parts[name].replace(b"</Relationships>", link.encode() + b"</Relationships>")
    with zipfile.ZipFile(path, "w") as made:
        for name, data in parts.items():
            made.writestr(name, data)
    return path


def test_a_thread_can_be_answered_resolved_and_removed(tmp_path):
    deck = Pptx(with_thread(tmp_path / "t.pptx"))
    (comment,) = deck.comments
    assert (comment.where, comment.text, comment.author) == ("slide 2", "Sure?", "Ann")
    comment.reply("Yes.", author="Ben")
    comment.resolve()
    deck = again(deck)
    (comment,) = deck.comments
    assert comment.resolved
    assert [(r.text, r.author) for r in comment.replies] == [("Yes.", "Ben")]
    with pytest.raises(OfficeError, match="new format"):
        deck.add_comment("x", at="slide 1")
    comment.replies[0].remove()
    assert deck.comments[0].replies == []
    assert deck.remove_comments() == 1
    assert not [name for name in deck.parts if "omment" in name or "authors" in name]
