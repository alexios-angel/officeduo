"""Small documents for the tests, built by hand from the published standards. All is invented."""

import re
import zipfile
from pathlib import Path

from officeduo.formats.xml import NAMES

RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml."
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def names(*prefixes):
    return " ".join(f'xmlns:{p}="{NAMES[p]}"' for p in prefixes)


def types(overrides):
    rows = "".join(f'<Override PartName="/{n}" ContentType="{t}"/>' for n, t in overrides.items())
    return (
        f'{HEAD}<Types xmlns="{NAMES["ct"]}">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        f'<Default Extension="bin" ContentType="application/x-invented"/>{rows}</Types>'
    )


def rels(*links):
    """Links as (id, last word of the type, target)."""
    rows = "".join(
        f'<Relationship Id="{i}" Type="{t if "://" in t else RELATION + t}" Target="{target}"/>'
        for i, t, target in links
    )
    return f'{HEAD}<Relationships xmlns="{NAMES["rel"]}">{rows}</Relationships>'


def pack(path, parts):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as made:
        for name, data in parts.items():
            made.writestr(name, data)
    return Path(path)


def run(words, look=""):
    look = f"<w:rPr>{look}</w:rPr>" if look else ""
    return f'<w:r>{look}<w:t xml:space="preserve">{words}</w:t></w:r>'


def para(*content, style=""):
    """A paragraph of runs. Plain words become a run."""
    settings = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{settings}{''.join(c if c[:1] == '<' else run(c) for c in content)}</w:p>"


TABLE = (
    "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"
    + "".join(
        f"<w:tr><w:tc>{para(boat)}</w:tc><w:tc>{para(trips)}</w:tc></w:tr>"
        for boat, trips in (("Boat", "Trips"), ("Heron", "12"), ("Gull", "20"))
    )
    + "</w:tbl>"
)

STYLES = f"""{HEAD}<w:styles {names("w")}>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Kop1"><w:name w:val="heading 1"/>
<w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/>
</w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:basedOn w:val="Kop1"/>
</w:style></w:styles>"""


def docx(path, *body, parts=None, links=()):
    """A Word document with these paragraphs, and more parts as {name: (data, content type)}."""
    more = {"word/styles.xml": (STYLES, DOCX + "styles+xml"), **(parts or {})}
    given = {
        "word/document.xml": DOCX + "document.main+xml",
        **{n: t for n, (_, t) in more.items() if t},
    }
    spaces = names("w", "r", "wp", "a", "pic", "mc", "v", "w14", "m")
    text = (
        f"{HEAD}<!-- kept --><w:document {spaces}><w:body>{''.join(body)}"
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>'
    )
    return pack(
        path,
        {
            "[Content_Types].xml": types(given),
            "_rels/.rels": rels(("rId1", "officeDocument", "word/document.xml")),
            "word/document.xml": text,
            "word/_rels/document.xml.rels": rels(("rId1", "styles", "styles.xml"), *links),
            **{name: data for name, (data, _) in more.items()},
            "custom/unknown.bin": bytes(range(256)),
        },
    )


REPORT = (
    para("Harbour report", style="Kop1"),
    para("Ferry traf", run("fic rose", "<w:b/>"), " by a third in teh spring."),
    para("In teh autumn it fell."),
)


def report(path):
    """A short report whose words cross runs."""
    return docx(path, *REPORT)


def read(path):
    """The parts of a file as bytes."""
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


SHEETS = "application/vnd.openxmlformats-officedocument.spreadsheetml."
STRINGS = (
    f'{HEAD}<sst xmlns="{NAMES["x"]}"><si><t>Boat</t></si><si><t>Trips</t></si>'
    "<si><r><t>He</t></r><r><rPr><b/></rPr><t>ron</t></r>"
    '<rPh sb="0" eb="1"><t>spoken</t></rPh></si><si><t>Gull</t></si></sst>'
)
ROWS = (
    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
    '<row r="2"><c r="A2" s="1" t="s"><v>2</v></c><c r="B2" s="1"><v>12</v></c>'
    '<c r="C2"><f t="shared" ref="C2:C4" si="0">B2*$B$2</f><v>144</v></c></row>'
    '<row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>20.5</v></c>'
    '<c r="C3"><f t="shared" si="0"/><v>246</v></c></row>'
    '<row><c t="b"><v>1</v></c><c t="str"><f>A3&amp;" boat"</f><v>Gull boat</v></c>'
    '<c r="C4"><f t="shared" si="0"/><v>0</v></c></row>'
)


LOOKS = (
    f'{HEAD}<styleSheet xmlns="{NAMES["x"]}"><fonts count="2"><font><sz val="11"/></font><font><b/>'
    '<sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill>'
    '</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
    '<cellXfs count="2"><xf xfId="0"/><xf fontId="1" applyFont="1" xfId="0"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    "</styleSheet>"
)


def xlsx(path, rows=ROWS, parts=None, links=(), sheet_links=(), behind=""):
    """A workbook with a sheet "Data", which has these rows, and an empty sheet "My notes"."""
    formula = re.search(r'r="(\w+)"[^>]*><f', rows)
    first = formula[1] if formula else "C2"  # Excel refuses a chain with a cell that has none
    more = {
        "xl/sharedStrings.xml": (STRINGS, SHEETS + "sharedStrings+xml"),
        "xl/styles.xml": (LOOKS, SHEETS + "styles+xml"),
        "xl/calcChain.xml": (
            f'{HEAD}<calcChain xmlns="{NAMES["x"]}"><c r="{first}" i="1"/></calcChain>',
            SHEETS + "calcChain+xml",
        ),
        "xl/worksheets/sheet2.xml": (
            f'{HEAD}<worksheet xmlns="{NAMES["x"]}"><sheetData/></worksheet>',
            SHEETS + "worksheet+xml",
        ),
        **(parts or {}),
    }
    given = {
        "xl/workbook.xml": SHEETS + "sheet.main+xml",
        "xl/worksheets/sheet1.xml": SHEETS + "worksheet+xml",
        **{name: kind for name, (_, kind) in more.items() if kind},
    }
    book = (
        f'{HEAD}<workbook xmlns="{NAMES["x"]}" {names("r")}><sheets>'
        '<sheet name="Data" sheetId="1" r:id="rId1"/>'
        '<sheet name="My notes" sheetId="2" r:id="rId2"/>'
        "</sheets></workbook>"
    )
    tables = '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' if sheet_links else ""
    sheet = (
        f'{HEAD}<worksheet xmlns="{NAMES["x"]}" {names("r")}><dimension ref="A1:C4"/>'
        f'<sheetData>{rows}</sheetData>{behind}<pageMargins left="1" right="1" top="1" bottom="1" '
        'header="0" footer="0"/>'
        f"{tables}</worksheet>"
    )
    made = {
        "[Content_Types].xml": types(given),
        "_rels/.rels": rels(("rId1", "officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": book,
        "xl/_rels/workbook.xml.rels": rels(
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "worksheet", "/xl/worksheets/sheet2.xml"),
            ("rId3", "sharedStrings", "sharedStrings.xml"),
            ("rId4", "calcChain", "calcChain.xml"),
            ("rId5", "styles", "styles.xml"),
            *links,
        ),
        "xl/worksheets/sheet1.xml": sheet,
        **{name: data for name, (data, _) in more.items()},
    }
    if sheet_links:
        made["xl/worksheets/_rels/sheet1.xml.rels"] = rels(*sheet_links)
    return pack(path, made)


def odf(path, kind, body, parts=None):
    """An OpenDocument file: `kind` is "text", "spreadsheet" or "presentation"."""
    media = f"application/vnd.oasis.opendocument.{kind}"
    spaces = names(
        "office",
        "text",
        "table",
        "draw",
        "presentation",
        "style",
        "svg",
        "dc",
        "meta",
        "xlink",
        "loext",
    )
    spaces += ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"'
    given = {
        "content.xml": f"{HEAD}<office:document-content {spaces} office:version='1.3'><office:body>"
        f"<office:{kind}>{body}</office:{kind}></office:body></office:document-content>",
        **(parts or {}),
    }
    entries = "".join(
        f'<manifest:file-entry manifest:full-path="{name}" manifest:media-type="text/xml"/>'
        for name in given
    )
    manifest = (
        f'{HEAD}<manifest:manifest {names("manifest")} manifest:version="1.3">'
        f'<manifest:file-entry manifest:full-path="/" manifest:media-type="{media}"/>'
        f"{entries}</manifest:manifest>"
    )
    pack(path, {"mimetype": media, **given, "META-INF/manifest.xml": manifest})
    # the standard wants the first entry unpacked
    parts = read(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as made:
        for name, data in parts.items():
            made.writestr(name, data, zipfile.ZIP_STORED if name == "mimetype" else None)
    return Path(path)
