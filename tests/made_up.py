"""Documents made up at random, and a second, simpler way to read what a paragraph holds.

There is a token for each letter, with its look and what it is in, and one for everything else.
"""

import re
from copy import deepcopy
from functools import cache
from typing import Any, NamedTuple

from lxml import etree
from packages import docx, odf, pack, read
from test_docx_things import THINGS, box
from test_format_contract import SAMPLES
from test_things import IN_ODT

import officeduo
from officeduo.formats.xml import make, qn, xpath

WORDS = ("tide", "boat", "boat", "pier", "a", "the", "12", "3.5", "über", "日本", "1")


class Token(NamedTuple):
    """`kind` is "letter", "sign" (a tab, a line break), "page" (of a page number) or "thing"."""

    kind: str
    value: str
    look: Any = ""


def xml(element, without=()):
    """An element as text, without its tail and without what is in some others."""
    copy = deepcopy(element)
    copy.tail = None
    for inside in list(copy.iter(*without)) if without else ():
        inside.clear()
    return etree.tostring(copy, method="c14n", exclusive=True).decode()


def words(rng):
    return "".join(
        rng.choice(WORDS) + rng.choice([" ", " ", "", ", "]) for _ in range(3)[: rng.randint(1, 3)]
    )


# a Word document

SIGNS = {
    qn("w:tab"): "\t",
    qn("w:ptab"): "\t",
    qn("w:br"): "\n",
    qn("w:cr"): "\n",
    qn("w:noBreakHyphen"): "-",
}
AROUND = [qn(f"w:{name}") for name in ("hyperlink", "sdt", "sdtContent", "smartTag", "fldSimple")]


def docx_run(rng):
    look = rng.choice(["", "<w:rPr><w:b/></w:rPr>", '<w:rPr><w:color w:val="FF0000"/></w:rPr>'])
    inside = [f'<w:t xml:space="preserve">{words(rng)}</w:t>'] if rng.random() < 0.9 else []
    while rng.random() < 0.4:
        name = rng.choice([name for name in THINGS if name != "comment"])
        thing = box(*[words(rng)] * 2) if name == "text box" else THINGS[name][0]
        if name == "picture":
            thing = thing.replace("rId9", "rId1").replace(
                "<wp:inline>", f'<wp:inline distT="{rng.randint(1, 9)}">'
            )
            thing = re.sub(r"<a:blip.*?/>", "", thing)
        inside.insert(rng.randint(0, len(inside)), thing)
    return f"<w:r>{look}{''.join(inside)}</w:r>"


def docx_item(rng):
    run, two = docx_run(rng), docx_run(rng) + docx_run(rng)
    page = f"<w:r><w:t>{rng.randint(1, 12)}</w:t></w:r>"
    begin, end = ('<w:fldChar w:fldCharType="begin"/>', '<w:fldChar w:fldCharType="end"/>')
    code = "<w:instrText> PAGE </w:instrText>"
    others = (
        f'<w:hyperlink w:anchor="x">{two}</w:hyperlink>',
        f"<w:sdt><w:sdtContent>{two}</w:sdtContent></w:sdt>",
        f'<w:bookmarkStart w:id="7" w:name="x"/>{run}<w:bookmarkEnd w:id="7"/>',
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
        f'<w:fldSimple w:instr=" PAGE ">{page}</w:fldSimple>',
        f"<w:r>{begin}{code}</w:r>{page}<w:r>{end}</w:r>",
        f"<w:r>{begin}{code}<w:t>{rng.randint(1, 12)}</w:t>{end}<w:t>{words(rng)}</w:t></w:r>",
    )
    return rng.choice([run] * 8 + list(others))


def docx_paragraph(rng):
    return f"<w:p>{''.join(docx_item(rng) for _ in range(rng.randint(1, 4)))}</w:p>"


def docx_table(rng):
    rows = (
        f"<w:tr>{''.join(f'<w:tc>{docx_paragraph(rng)}</w:tc>' for _ in range(2))}</w:tr>"
        for _ in range(rng.randint(1, 3))
    )
    return f"<w:tbl><w:tblPr/>{''.join(rows)}</w:tbl>"


def make_docx(rng, path):
    blocks = [
        rng.choice([docx_paragraph, docx_paragraph, docx_table])(rng)
        for _ in range(rng.randint(1, 4))
    ]
    return officeduo.Docx(docx(path, *blocks, docx_paragraph(rng)))


def read_docx(document):
    body = document.body if hasattr(document, "body") else document
    return [
        docx_tokens(p)
        for p in body.iter(qn("w:p"))
        if next(p.iterancestors(qn("mc:Fallback")), None) is None
    ]


def docx_tokens(paragraph):
    found = []

    def walk(element, inside):
        for child in element.iterchildren(etree.Element):
            if child.tag == qn("w:r"):
                look = (
                    xml(child.find(qn("w:rPr"))) if child.find(qn("w:rPr")) is not None else "",
                    inside,
                )
                for kid in child:
                    if kid.tag == qn("w:t"):
                        found.extend(Token("letter", letter, look) for letter in kid.text or "")
                    elif kid.tag in SIGNS:
                        found.append(Token("sign", SIGNS[kid.tag], (xml(kid), *look)))
                    elif kid.tag != qn("w:rPr"):
                        found.append(Token("thing", xml(kid, [qn("w:txbxContent")]), look))
            elif child.tag in AROUND:
                name = f"{child.tag} {sorted(child.attrib.items())}"
                found.append(Token("thing", f"begin {name}"))
                walk(child, (*inside, name))
                found.append(Token("thing", f"end {name}"))
            elif child.tag != qn("w:pPr"):
                found.append(Token("thing", xml(child)))

    walk(paragraph, ())
    return whole_pages(found)


def whole_pages(tokens):
    """The letters of each page number, with the rest of its field and its number as their look."""
    made, at, pages = [], 0, 0
    while at < len(tokens):
        end = at + 1
        if "fldSimple" in tokens[at].value or 'fldCharType="begin"' in tokens[at].value:
            while not (
                tokens[end].value.startswith("end ") or 'fldCharType="end"' in tokens[end].value
            ):
                end += 1
            end += 1
            field = tokens[at:end]
            if "PAGE" in repr(field):
                letters = [t.value for t in field if t.kind == "letter"]
                pages += 1
                made += [Token("page", letter, (pages, repr(field))) for letter in letters]
                at = end
                continue
        made += tokens[at:end]
        at = end
    return made


def settle_docx(document, accept):
    """The body after all tracked changes were accepted or rejected, as the standard says."""
    body = deepcopy(document.body)
    gone, kept = (qn(f"w:{name}") for name in (("del", "ins") if accept else ("ins", "del")))
    for name, settings in (("tr", "trPr"), ("p", "pPr/w:rPr")):
        path = f"w:{settings}/w:{gone.rpartition('}')[2]}"
        for element in [e for e in body.iter(qn(f"w:{name}")) if xpath(e, path)]:
            element.getparent().remove(element)
    for table in [t for t in body.iter(qn("w:tbl")) if t.find(qn("w:tr")) is None]:
        table.getparent().remove(table)
    for mark in [m for m in body.iter(gone) if m.getparent().tag != qn("w:rPr")]:
        mark.getparent().remove(mark)
    for mark in list(body.iter(kept)):
        for child in list(mark):
            mark.addprevious(child)
        mark.getparent().remove(mark)
    for struck, tag in (("w:delText", "w:t"), ("w:delInstrText", "w:instrText")):
        for element in list(body.iter(qn(struck))):
            element.tag = qn(tag)
    return read_docx(body)


def copies_agree(document):
    """Whether each text box and its copy for old programs say the same."""
    for block in document.body.iter(qn("mc:AlternateContent")):
        new, old = ("".join(half.itertext(qn("w:t"), qn("w:delText"))) for half in block)
        assert new == old


# a LibreOffice text


def odt_item(rng, depth=0):
    said = words(rng)
    look = f'<text:span text:style-name="T{rng.randint(1, 3)}">'
    page = f"<text:page-number>{rng.randint(1, 12)}</text:page-number>"
    signs = [f'<text:s text:c="{rng.randint(1, 3)}"/>', "<text:tab/>", "<text:line-break/>"]
    nested = "".join(odt_item(rng, depth + 1) for _ in range(2)) if depth < 2 else said
    link = f'<text:a xlink:href="#x">{said}</text:a>'
    return rng.choice(
        [said] * 6 + signs + [f"{look}{nested}</text:span>", link, page, *IN_ODT.values()]
    )


def make_odt(rng, path):
    lines = (
        "".join(odt_item(rng) for _ in range(rng.randint(1, 6))) for _ in range(rng.randint(1, 3))
    )
    return officeduo.Odt(odf(path, "text", "".join(f"<text:p>{line}</text:p>" for line in lines)))


def read_odt(document):
    here = document.xpath("//text:p[not(ancestor::office:annotation or ancestor::text:deletion)]")
    return [odt_tokens(paragraph) for paragraph in here]


def odt_tokens(paragraph):
    found, done = [], set()

    def letters(text, inside):
        found.extend(Token("letter", letter, inside) for letter in text or "")

    def walk(element, inside):
        letters(element.text, inside)
        for child in element:
            name = etree.QName(child).localname
            if name == "s":
                letters(" " * int(child.get(qn("text:c"), "1")), inside)
            elif name in ("tab", "line-break"):
                found.append(Token("sign", "\t" if name == "tab" else "\n", inside))
            elif name in ("span", "a"):
                walk(child, (*inside, str(child.attrib)))
            elif name == "page-number":
                number = sum(page in done for page in paragraph.iter(child.tag))
                done.add(child)
                look = number, xml(child), inside
                found.extend(Token("page", letter, look) for letter in child.text)
            elif name.startswith("change"):
                found.append(Token(name, child.get(qn("text:change-id"))))
            else:
                found.append(Token("thing", xml(child, [qn("text:p")])))
            letters(child.tail, inside)

    walk(paragraph, ())
    return found


def settle_odt(document, accept):
    struck = {
        region.get(qn("text:id")): odt_tokens(region[0].find(qn("text:p")))
        for region in document.body.iter(qn("text:changed-region"))
        if region[0].tag == qn("text:deletion")
    }
    lines = []
    for found in read_odt(document):
        line, new = [], False
        for token in found:
            if token.kind.startswith("change"):
                new = token.kind == "change-start"
                line += struck[token.value] if token.kind == "change" and not accept else []
            elif accept or not new or token.kind == "thing":
                line.append(token)
        lines.append(line)
    return lines


# a slide


@cache
def slides(path):
    """The parts of a presentation. It is slow to make."""
    SAMPLES[".pptx"](path)
    return read(path)


def make_pptx(rng, path):
    def item():
        look = rng.choice(["", '<a:rPr lang="en" b="1"/>'])
        run = f"<a:r>{look}<a:t>{words(rng)}</a:t></a:r>"
        page = f'<a:fld id="{{1}}" type="slidenum">{look}<a:t>{rng.randint(1, 12)}</a:t></a:fld>'
        return rng.choice(
            [run, run, run, "<a:br/>", "<a:br><a:rPr/></a:br>", page, "<a:r><a:t/></a:r>"]
        )

    lines = ("".join(item() for _ in range(rng.randint(1, 6))) for _ in range(rng.randint(1, 3)))
    parts = slides(path)
    name = "ppt/slides/slide1.xml"
    made = "".join(f"<a:p>{line}</a:p>" for line in lines)
    text, count = re.subn(
        r"<a:p>.*?</a:p>", lambda _: made, parts[name].decode(), count=1, flags=re.DOTALL
    )
    assert count
    return officeduo.Pptx(pack(path, {**parts, name: text}))


def read_pptx(document):
    found = []
    names = [n for n in document.package.parts if re.match(r"ppt/(slides|notesSlides)/\w+\.xml", n)]
    for paragraph in (p for name in names for p in document.xml(name).iter(qn("a:p"))):
        line, pages = [], 0
        for child in paragraph:
            look = "" if child.find(qn("a:rPr")) is None else xml(child.find(qn("a:rPr")))
            if child.tag == qn("a:br"):
                line.append(Token("sign", "\n", look))
            elif child.tag in (qn("a:r"), qn("a:fld")):
                kind = "letter" if child.tag == qn("a:r") else "page"
                said = child.findtext(qn("a:t")) or ""
                if kind == "page":
                    pages += 1
                    look = pages, xml(child)
                line += [Token(kind, letter, look) for letter in said]
            else:
                line.append(Token("thing", xml(child)))
        found.append(line)
    return found


# edits of a Word document that nobody records


def edit_docx(rng, body):
    """Do one thing that people do."""
    boxed = {e for block in body.iter(qn("mc:AlternateContent")) for e in block.iter()}

    def any_of(*names):
        here = [e for e in body.iter(*map(qn, names)) if e not in boxed]
        return rng.choice(here) if here else None

    kind = rng.choice([_word, _word, _word, _box, _thing, _drop, _drop_block, _copy, _move])
    kind(rng, body, any_of)


def _word(rng, _body, any_of):
    text = any_of("w:t")
    if text is not None:
        said = (text.text or "").split(" ")
        at = rng.randrange(len(said))
        said[at] = rng.choice(["new", "tide", "", f"{said[at]}s"])
        text.text = " ".join(said)


def _box(rng, body, _any_of):
    blocks = list(body.iter(qn("mc:AlternateContent")))
    for text in rng.choice(blocks).iter(qn("w:t")) if blocks else ():
        text.text = f"boxed {text.text}"


def _thing(rng, _body, any_of):
    text = any_of("w:t")
    in_a_field = text is not None and next(text.iterancestors(qn("w:fldSimple")), None) is not None
    if text is not None and text.getparent().tag == qn("w:r") and not in_a_field:
        name = rng.choice(["w:tab", "w:br", "w:softHyphen", "w:noBreakHyphen"])
        text.addnext(make(name))


def _drop(rng, _body, any_of):
    names = ("w:sym", "w:tab", "w:br", "w:drawing", "w:footnoteReference", "m:oMath")
    gone = any_of("w:r", *names)
    if gone is not None and next(gone.iter(qn("w:fldChar"), qn("w:instrText")), None) is None:
        gone.getparent().remove(gone)


def _drop_block(rng, body, any_of):
    gone = rng.choice([any_of("w:tr"), any_of("w:tbl"), *body[:-2]])
    if gone is not None and not (gone.tag == qn("w:tr") and len(gone.getparent()) == 2):
        gone.getparent().remove(gone)


def _copy(rng, _body, any_of):
    block = any_of(rng.choice(["w:p", "w:tr"]))
    if block is not None:
        block.addnext(deepcopy(block))


def _move(rng, body, _any_of):
    block, other = rng.choice(body[:-2] or [None]), rng.choice(body[:-1])
    if block is not None and block is not other:
        other.addprevious(block)


def bare(lines):
    """What is compared with an earlier version: no looks, links, or places that words point to."""
    unseen = ("begin ", "end ", "<w:bookmark", "<w:lastRenderedPageBreak", "<w:commentR")
    return [
        [t.value for t in line if t.kind != "thing" or not t.value.startswith(unseen)]
        for line in lines
    ]
