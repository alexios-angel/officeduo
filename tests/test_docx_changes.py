from datetime import UTC, datetime, timedelta

import pytest
from packages import TABLE, docx, para, report, run

from officeduo import Docx
from officeduo.errors import OfficeError
from officeduo.formats.xml import local, xpath


@pytest.fixture
def paper(tmp_path):
    return Docx(report(tmp_path / "paper.docx"))


def again(document):
    """The document as it is on the disk after a save."""
    return Docx(document.save())


def recent(stamp):
    then = datetime.strptime(stamp, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=UTC)
    return timedelta(seconds=-2) <= datetime.now(UTC) - then < timedelta(minutes=1)


def kinds(document):
    return [(change.kind, change.text) for change in document.changes]


def settled(document, accept):
    """The words after every tracked change was accepted, or rejected."""
    gone = "w:del" if accept else "w:ins"
    lines = []
    for paragraph in document.body.iter("{*}p"):
        texts = xpath(paragraph, f"(.//w:t | .//w:delText)[not(ancestor::{gone})]")
        if not xpath(paragraph, f"w:pPr/w:rPr/{gone} | ancestor::w:tr/w:trPr/{gone}"):
            lines.append("".join(text.text for text in texts))
    return lines


def test_only_the_letters_that_differ_are_marked(paper):
    before = paper.text
    with paper.tracking(author="Ann"):
        assert paper.replace("teh", "the") == 2
    paper = again(paper)
    assert kinds(paper) == [("deleted", "eh"), ("inserted", "he")] * 2
    assert paper.text == before.replace("teh", "the")
    assert settled(paper, accept=False) == before.splitlines()
    change = paper.changes[0]
    assert (change.where, change.author) == ("paragraph 2", "Ann")
    assert recent(change.date)
    ids = paper.xpath("//w:ins/@w:id | //w:del/@w:id")
    assert len(ids) == len(set(ids))


def test_replacing_twice_in_a_block_keeps_only_the_last_words(paper):
    before = paper.text.splitlines()
    with paper.tracking():
        paper.replace("autumn", "winter")
        paper.replace("winter", "summer")
    assert "summer" in paper.text
    assert "winter" not in "".join(text for _, text in kinds(paper))
    assert settled(paper, accept=False) == before


def test_a_paragraph_with_somebody_elses_changes_can_be_changed_further(paper):
    before = paper.text.splitlines()
    with paper.tracking(author="Ann"):
        paper.replace("it fell", "it slowly fell away")
    with paper.tracking(author="Ben"):
        paper.replace("slowly", "quickly")
        paper.replace("autumn", "winter")
    paper = again(paper)
    assert paper.text.splitlines()[-1] == "In teh winter it quickly fell away."
    assert settled(paper, accept=False) == before
    assert not paper.xpath("//w:ins//w:ins")
    assert {change.author for change in paper.changes} == {"Ann", "Ben"}


def test_other_edits_are_found_at_the_end_of_the_block(paper):
    before = paper.text.splitlines()
    with paper.tracking():
        first, second, third = paper.body.findall("{*}p")
        second[0][0].text = "Boat traf"
        paper.body.remove(third)
        first.addnext(paper.xpath("//w:p")[0].__copy__())
    paper = again(paper)
    assert settled(paper, accept=False) == before
    assert settled(paper, accept=True) == [
        "Harbour report",
        "Harbour report",
        "Boat traffic rose by a third in teh spring.",
    ]


def test_an_error_puts_the_document_back(paper):
    before = paper.text
    with pytest.raises(ZeroDivisionError), paper.tracking():
        paper.replace("teh", "the")
        1 / 0  # noqa: B018 an error is wanted
    assert (paper.text, paper.changes) == (before, [])
    paper.replace("teh", "the")
    assert paper.changes == []


def test_an_edit_that_cannot_be_marked_is_refused(paper):
    with paper.tracking():
        paper.replace("autumn", "winter")
    before = paper.text
    with pytest.raises(OfficeError, match="cannot be marked"), paper.tracking():
        paper.xpath("//w:p[3]/w:r[1]/w:t")[0].text = "Now "
    assert paper.text == before


def test_rows_cells_and_tables_that_came_or_went(tmp_path):
    path = docx(tmp_path / "t.docx", para("Before"), TABLE, para("After"))
    document = Docx(path)
    before = document.text.splitlines()
    with document.tracking():
        rows = document.xpath("//w:tr")
        rows[1].getparent().remove(rows[1])
        rows[2].addnext(rows[2].__copy__())
        rows[0].remove(rows[0].findall("{*}tc")[1])
    document = again(document)
    assert [t.rows for t in document.tables] == [
        [["Boat", ""], ["", ""], ["Gull", "20"], ["Gull", "20"]]
    ]
    assert settled(document, accept=False) == before
    document = Docx(docx(path, para("Before"), TABLE, para("After")))
    with document.tracking():
        document.body.remove(document.xpath("//w:tbl")[0])
    assert settled(document, accept=False) == before
    words = document.xpath("//w:tbl//w:tc/w:p//w:delText/text()")  # each still in its cell
    assert words == ["Boat", "Trips", "Heron", "12", "Gull", "20"]
    assert document.text.split() == ["Before", "After"]


def test_a_paragraph_removed_in_front_of_a_table_does_not_come_back_inside_it(tmp_path):
    document = Docx(docx(tmp_path / "t.docx", para("One"), para("Two"), TABLE))
    with document.tracking():
        document.body.remove(document.body[1])
    assert [local(e) for e in document.body] == ["p", "p", "tbl", "sectPr"]
    assert ("deleted", "Two") in kinds(document)


def test_marks_what_differs_from_an_earlier_version(tmp_path, paper):
    old = tmp_path / "old.docx"
    docx(
        old,
        para("Harbour report"),
        para("Ferry traffic rose by a third."),
        TABLE,
        para("See ", f'<w:hyperlink r:id="rId9">{run("the times")}</w:hyperlink>', "."),
        para("The end"),
    )
    new = docx(
        tmp_path / "new.docx",
        para("Harbour report"),
        para("Ferry traffic fell by a third."),
        TABLE.replace("Heron", "Tern"),
        para("A word"),
        para("The end"),
    )
    document = Docx(new)
    was, now = Docx(old).text, document.text
    assert document.mark_changes(since=old, author="Ann") == len(document.changes) > 0
    document = again(document)
    assert document.text == now
    assert settled(document, accept=False) == was.splitlines()
    assert settled(document, accept=True) == now.splitlines()
