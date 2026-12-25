"""What stands between the words of a Word document stays whole when the words are changed."""

import re
from contextlib import nullcontext
from copy import deepcopy

import pytest
from packages import docx, para

from officeduo import Docx
from officeduo.errors import CopyWarning, OfficeError
from officeduo.formats.xml import drop, local, qn


def box(words, copy=None):
    """A text box, and its copy for old programs."""
    old = (
        ""
        if copy is None
        else (
            f"<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>{para(copy)}</w:txbxContent>"
            "</v:textbox></v:shape></w:pict></mc:Fallback>"
        )
    )
    return (
        '<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><w:txbxContent>'
        f"{para(words)}</w:txbxContent></wp:anchor></w:drawing></mc:Choice>{old}"
        "</mc:AlternateContent>"
    )


THINGS = {  # everything that may stand in a run, and what it reads as
    "picture": ('<w:drawing><wp:inline><a:blip r:embed="rId9"/></wp:inline></w:drawing>', ""),
    "old picture": ('<w:pict><v:imagedata r:id="rId9"/></w:pict>', ""),
    "object": ('<w:object><v:shape id="x"/></w:object>', ""),
    "text box": (box("In a box", "In a box"), ""),
    "symbol": ('<w:sym w:font="Wingdings" w:char="F04A"/>', ""),
    "footnote": ('<w:footnoteReference w:id="2"/>', ""),
    "endnote": ('<w:endnoteReference w:id="2"/>', ""),
    "comment": ('<w:commentReference w:id="0"/>', ""),
    "field": (
        '<w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText>'
        '<w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/>',
        "",
    ),
    "soft hyphen": ("<w:softHyphen/>", ""),
    "page seen": ("<w:lastRenderedPageBreak/>", ""),
    "firm hyphen": ("<w:noBreakHyphen/>", "-"),
    "aligned tab": ('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>', "\t"),
    "tab": ("<w:tab/>", "\t"),
    "page break": ('<w:br w:type="page"/>', "\n"),
}
POINTING = {"picture", "old picture", "footnote", "endnote"}


@pytest.fixture(params=THINGS)
def thing(request):
    return request.param


def paper(path, thing, words="teh bo|ats sail"):
    """A paragraph in bold with one run: some words, the thing, and more words."""
    before, after = (f"<w:t>{half}</w:t>" for half in words.split("|"))
    look = "<w:rPr><w:b/></w:rPr>"
    return Docx(docx(path, para("First."), para(f"<w:r>{look}{before}{thing}{after}</w:r>")))


def shape(body):
    """Letter by letter what every paragraph holds. A bold letter is written as a large one."""
    lines = []
    for paragraph in body.iter(qn("w:p")):
        line = ""
        for run in paragraph.iter(qn("w:r"), qn("m:oMath")):
            if next(run.iterancestors(qn("w:p"))) is not paragraph:
                continue
            bold = run.find(f"{qn('w:rPr')}/{qn('w:b')}") is not None
            for kid in [run] if run.tag == qn("m:oMath") else run:
                if kid.tag == qn("w:t"):
                    line += (kid.text or "").upper() if bold else kid.text or ""
                elif kid.tag != qn("w:rPr"):
                    line += f"<{local(kid)}>"
        lines.append(line)
    return lines


def settled(document, accept):
    """The same after all tracked changes were accepted or rejected, as the standard says."""
    body = deepcopy(document.body)
    gone, kept = ("del", "ins") if accept else ("ins", "del")
    for paragraph in list(body.iter(qn("w:p"))):
        if paragraph.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:' + gone)}") is not None:
            assert all(e.tag in (qn("w:pPr"), qn("w:" + gone)) for e in paragraph)
            paragraph.getparent().remove(paragraph)
    for mark in list(body.iter(qn(f"w:{gone}"))):
        if mark.getparent().tag != qn("w:rPr"):
            mark.getparent().remove(mark)
    for mark in list(body.iter(qn(f"w:{kept}"))):
        for run in list(mark):
            mark.addprevious(run)
    for struck, tag in (("w:delText", "w:t"), ("w:delInstrText", "w:instrText")):
        for element in list(body.iter(qn(struck))):
            element.tag = qn(tag)
    return shape(body)


def parts(line):
    """The letters of a line, and the things between them."""
    return re.sub("<.*?>", "", line), re.findall("<.*?>", line)


@pytest.mark.parametrize("track", [False, True])
def test_replaced_words_leave_everything_else_in_their_run(tmp_path, thing, track):
    xml, reads = THINGS[thing]
    document = paper(tmp_path / "a.docx", xml)
    before = shape(document.body)
    with document.tracking() if track else nullcontext():
        assert document.replace(f"bo{reads}ats", f"shi{reads}ps") == 1
    document = Docx(document.save())
    after = settled(document, accept=True)
    words = parts(before[1])[0].replace("BO", "SHI").replace("ATS", "PS")
    assert parts(after[1]) == (words, parts(before[1])[1])
    assert after[2:] == before[2:]
    if track:
        assert settled(document, accept=False) == before


def compared(lines):
    """Lines without the two signs that are not compared: of a comment, and of a page's end."""
    return [re.sub("<commentReference>|<lastRenderedPageBreak>", "", line) for line in lines]


def edited(document, change):
    """Edit the second paragraph as other code may do it, and give what the document then holds."""
    paragraph = document.body[1]
    first, *things, last = paragraph[0][1:]
    if change == "words":
        last.text = "ats sank"
    elif change == "all words":
        first.text, last.text = "Not one", "of these"
    elif change == "thing":
        for element in things:
            drop(element)
    else:
        drop(paragraph)
    return shape(document.body)


@pytest.mark.parametrize("earlier", ["block", "file"])
@pytest.mark.parametrize("change", ["words", "all words", "thing", "paragraph"])
def test_an_edit_that_is_found_afterwards_can_be_rejected(tmp_path, thing, change, earlier):
    old = paper(tmp_path / "old.docx", THINGS[thing][0])
    new = Docx(old.save(tmp_path / "new.docx"))
    if earlier == "block":
        with new.tracking():
            after = edited(new, change)
    else:
        after = edited(new, change)
        if change in ("thing", "paragraph") and thing in POINTING:
            with pytest.raises(OfficeError, match="cannot be brought back from another file"):
                new.mark_changes(old.path)
            assert shape(new.body) == after
            return
        new.mark_changes(old.path)
    new = Docx(new.save())
    assert compared(settled(new, accept=True)) == compared(after)
    assert compared(settled(new, accept=False)) == compared(shape(old.body))


def test_an_equation_is_marked_like_a_run(tmp_path):
    sum_, product = (f"<m:oMath><m:r><m:t>{t}</m:t></m:r></m:oMath>" for t in ("a+b", "ab"))
    old = Docx(docx(tmp_path / "old.docx", para("So ", sum_, " holds."), para(product)))
    new = Docx(docx(tmp_path / "new.docx", para("So ", product, " holds.")))
    assert new.mark_changes(old.path) == 4
    assert new.xpath("count(//w:del/m:oMath)") == [2]
    assert settled(new, accept=False) == shape(old.body)


def test_a_text_box_and_its_copy_for_old_programs(tmp_path):
    path = docx(tmp_path / "a.docx", para(f"<w:r>{box('Two boats', 'Two boats')}</w:r>"))
    document = Docx(path)
    assert document.replace("boats", "ships") == 1
    assert document.search("ships")[0].where == "paragraph 2"
    assert shape(document.body)[1:] == ["Two ships"] * 2
    with document.tracking():
        assert document.replace("ships", "ferries") == 1
    assert [change.text for change in document.changes] == ["ship", "ferrie"]
    assert settled(document, accept=True)[1:] == ["Two ferries"] * 2
    assert settled(document, accept=False)[1:] == ["Two ships"] * 2


def test_words_beside_and_inside_a_text_box_in_one_block(tmp_path):
    path = docx(tmp_path / "a.docx", para("Here", f"<w:r>{box('Two boats', 'Two boats')}</w:r>"))
    document = Docx(path)
    before = shape(document.body)
    with document.tracking():
        assert document.replace("boats", "ships") == 1
        document.body[0][0][0].text = "There"
    assert settled(document, accept=False) == before
    assert settled(document, accept=True)[0].startswith("There<")


def test_a_copy_that_says_something_else_is_left_with_a_warning(tmp_path):
    path = docx(tmp_path / "a.docx", para(f"<w:r>{box('Two boats', 'No boats')}</w:r>"))
    document = Docx(path)
    with pytest.warns(CopyWarning, match="paragraph 2 is in a text box whose copy"):
        assert document.replace("boats", "ships") == 1
    assert shape(document.body)[1:] == ["Two ships", "No boats"]


def test_an_earlier_version_of_a_text_box(tmp_path):
    old, new = (
        Docx(docx(tmp_path / f"{name}.docx", para("Here ", f"<w:r>{box(words, words)}</w:r>")))
        for name, words in (("old", "Two boats sail"), ("new", "Two ships sail"))
    )
    assert new.mark_changes(old.path) == 2
    assert settled(new, accept=False) == shape(old.body)
    gone = Docx(docx(tmp_path / "gone.docx", para("Here ")))
    assert gone.mark_changes(old.path) == 1
    assert settled(gone, accept=False) == shape(old.body)
