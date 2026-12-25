"""What stands between the words of a LibreOffice text and of a slide stays there."""

import re
from copy import deepcopy

import pytest
from packages import odf, pack, read
from test_format_contract import SAMPLES

from officeduo import Odt, Pptx
from officeduo.errors import CopyWarning
from officeduo.formats.xml import local, make, qn

NOTE = '<text:note text:note-class="footnote"><text:note-body><text:p>Why?</text:p>\
</text:note-body></text:note>'
IN_ODT = {
    "footnote": NOTE,
    "comment": "<office:annotation><text:p>Why?</text:p></office:annotation>",
    "end of a comment": '<office:annotation-end office:name="a"/>',
    "picture": '<draw:frame><draw:image xlink:href="Pictures/b.png"/></draw:frame>',
    "text box": "<draw:frame><draw:text-box><text:p>In a box</text:p></draw:text-box></draw:frame>",
    "bookmark": '<text:bookmark text:name="here"/>',
    "place": '<text:reference-mark-start text:name="r"/>',
    "page seen": "<text:soft-page-break/>",
}
BREAKS = {"blanks": ('<text:s text:c="2"/>', "  "), "tab": ("<text:tab/>", "\t")}
BREAKS["line"] = ("<text:line-break/>", "\n")
SIGNS = {qn("text:s"): " ", qn("text:tab"): "\t", qn("text:line-break"): "\n"}


def walk(element, bold=False):
    """The letters under an element, those in a span as large ones, and what is no letter."""
    yield from (element.text or "").upper() if bold else element.text or ""
    for child in element:
        if child.tag == qn("text:span"):
            yield from walk(child, bold=True)
        elif child.tag in (qn("text:change"), qn("text:change-start"), qn("text:change-end")):
            yield child
        elif child.tag in SIGNS:
            yield from SIGNS[child.tag] * int(child.get(qn("text:c"), "1"))
        else:
            yield f"<{local(child)}>"
        yield from (child.tail or "").upper() if bold else child.tail or ""


def rejected(document):
    """The last paragraph after all tracked changes were rejected, as the standard says."""
    regions = {r.get(qn("text:id")): r[0] for r in document.body.iter(qn("text:changed-region"))}
    line, new = "", False
    for sign in walk(document.xpath("//office:text/text:p[last()]")[0]):
        if isinstance(sign, str):
            line += "" if new and not sign.startswith("<") else sign
        elif sign.tag == qn("text:change"):
            line += "".join(walk(regions[sign.get(qn("text:change-id"))].find(qn("text:p"))))
        else:
            new = sign.tag == qn("text:change-start")
    return line


def accepted(document):
    paragraph = document.xpath("//office:text/text:p[last()]")[0]
    return "".join(sign for sign in walk(paragraph) if isinstance(sign, str))


@pytest.mark.parametrize("track", [False, True])
@pytest.mark.parametrize("thing", [*IN_ODT, *BREAKS])
def test_in_a_libreoffice_text(tmp_path, thing, track):
    xml, reads = BREAKS.get(thing) or (IN_ODT[thing], "")
    look = '<text:span text:style-name="T1">'
    body = f"<text:p>One {look}teh bo{xml}ats</text:span> sail</text:p>"
    document = Odt(odf(tmp_path / "a.odt", "text", body))
    before = accepted(document)
    if track:
        with document.tracking():
            assert document.replace(f"bo{reads}ats", f"shi{reads}ps") == 1
        document = Odt(document.save())
        assert rejected(document) == before
    else:
        assert document.replace(f"bo{reads}ats", f"shi{reads}ps") == 1
    after = accepted(document)
    if reads:
        assert after == f"One TEH SHI{reads}PS sail"
    else:
        assert re.sub("<.*?>", "", after) == "One TEH SHIPS sail"
        assert re.findall("<.*?>", after) == re.findall("<.*?>", before) != []


@pytest.mark.parametrize(
    ("old", "new", "result"),
    [
        ("bold", "large", "one LARGE two"),  # the look of the old words, not of those behind
        ("bold", "bolder", "one BOLDER two"),
        ("one bold", "the", "the two"),
        ("bold two", "x", "one X"),
        ("two", "two boats", "one BOLD two boats"),
        ("bold", "very bold", "one VERY BOLD two"),
        ("one bold two", "", ""),
    ],
)
def test_looks_in_tracked_changes(tmp_path, old, new, result):
    look = '<text:span text:style-name="T1">bold</text:span>'
    document = Odt(odf(tmp_path / "a.odt", "text", f"<text:p>one {look} two</text:p>"))
    with document.tracking():
        assert document.replace(old, new) == 1
    document = Odt(document.save())
    assert accepted(document) == result
    assert rejected(document) == "one BOLD two"


def test_new_words_in_front_of_a_word_leave_what_stands_before_it_outside(tmp_path):
    body = f"<text:p>a{NOTE}boat</text:p>"
    document = Odt(odf(tmp_path / "a.odt", "text", body))
    with document.tracking():
        assert document.replace("boat", "my boat") == 1
    assert accepted(document) == "a<note>my boat"
    assert rejected(document) == "a<note>boat"
    note = document.xpath("//text:note")[0]
    assert note.getnext().tag == qn("text:change-start")


def test_a_comment_in_the_middle_of_some_blanks(tmp_path):
    body = '<text:p>a<text:s text:c="4"/>b</text:p>'
    document = Odt(odf(tmp_path / "a.odt", "text", body))
    document.add_comment("Too wide?", at="a  ")
    assert document.text == "a    b"
    assert document.comments[0].anchor == "a  "


def test_a_field_whose_words_were_replaced_does_not_write_them_again(tmp_path):
    body = "<text:p>By <text:author-name>Mara</text:author-name> alone</text:p>"
    document = Odt(odf(tmp_path / "a.odt", "text", body))
    assert document.replace("By Mara", "Here") == 1
    assert accepted(document) == "Here alone"
    assert not list(document.body.iter(qn("text:author-name")))


# slides


def slide(path, words, shape=None):
    """A presentation whose first text is this content of a paragraph."""
    SAMPLES[".pptx"](path)
    parts = read(path)
    name = "ppt/slides/slide1.xml"
    text = parts[name].decode()
    begin = text.index("<a:p>")
    end = text.index("</a:p>", begin) + len("</a:p>")
    parts[name] = (text[:begin] + f"<a:p>{words}</a:p>" + text[end:]).encode()
    return Pptx(pack(path, parts))


IN_PPTX = {
    "field": ('<a:fld id="{1}" type="slidenum"><a:t>3</a:t></a:fld>', "3"),
    "line": ('<a:br><a:rPr lang="en"/></a:br>', "\n"),
    "equation": (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice Requires="a14"><x/></mc:Choice><mc:Fallback><a:r><a:t>old</a:t></a:r>'
        "</mc:Fallback></mc:AlternateContent>",
        "",
    ),
}


@pytest.mark.parametrize("thing", IN_PPTX)
def test_on_a_slide(tmp_path, thing):
    xml, reads = IN_PPTX[thing]
    words = [f"<a:r><a:t>{half}</a:t></a:r>" for half in ("teh bo", "ats")]
    document = slide(tmp_path / "a.pptx", xml.join(words))
    paragraph = document.xpath("//a:p")[0]
    kept = paragraph[1]
    if thing == "field":  # its words can be changed like all others, so only those beside it are
        assert document.replace("bo", "shi") == document.replace("ats", "ps") == 1
    else:
        assert document.replace(f"bo{reads}ats", f"shi{reads}ps") == 1
    assert next(document.pieces()).text.replace(reads, "") == "teh ships"
    assert kept in paragraph
    if thing == "equation":
        assert kept.findtext(f".//{qn('a:t')}") == "old"


def test_a_shape_and_its_copy_for_old_programs(tmp_path):
    document = slide(tmp_path / "a.pptx", "<a:r><a:t>Two boats</a:t></a:r>")
    shape = document.xpath("//p:sp")[0]
    holder = shape.getparent()
    place = holder.index(shape)
    both = make("mc:AlternateContent")
    new, old = make("mc:Choice", {"Requires": "p14"}), make("mc:Fallback")
    new.append(shape)
    old.append(deepcopy(shape))
    both.extend([new, old])
    holder.insert(place, both)
    count = len(document.search("boats"))
    assert document.replace("Two boats", "Two ships") == 1
    assert len(document.search("boats")) == count - 1
    assert document.xpath("count(//a:t[. = 'Two ships'])")[0] == 2
    (words,) = document.xpath("//mc:Fallback//a:t[. = 'Two ships']")
    words.text = "Something else"
    with pytest.warns(CopyWarning):
        assert document.replace("Two ships", "Two rafts") == 1
    assert words.text == "Something else"
