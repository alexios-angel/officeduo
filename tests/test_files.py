"""Files from strangers, files in use, and files that must not be lost."""

import io
import os
import re
import shutil
import struct
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
from packages import docx, odf, pack, para, read, report, xlsx
from test_format_contract import SAMPLES

import officeduo
from officeduo import Docx, Odt, Xlsx
from officeduo import open as open_file
from officeduo.errors import OfficeError, SignatureWarning, UnsafeFile
from officeduo.formats.files import refuse_disguised, write_whole

POSIX = pytest.mark.skipif(os.name == "nt", reason="Windows has no such files and rights")


@pytest.fixture
def paper(tmp_path):
    return report(tmp_path / "paper.docx")


def test_a_zip_bomb_is_refused_before_it_is_unpacked(paper, monkeypatch):
    monkeypatch.setenv("OFFICEDUO_MAX_UNPACKED_MB", "2")
    with zipfile.ZipFile(paper, "a", zipfile.ZIP_DEFLATED) as made:
        made.writestr("word/media/huge.png", bytes(3 * 2**20))
    monkeypatch.setattr(zipfile.ZipFile, "read", None)  # so that unpacking anything fails
    with pytest.raises(UnsafeFile, match=r"paper\.docx: it unpacks to 3 MB, and 2 MB are allowed"):
        Docx(paper)


def test_an_entry_that_holds_more_than_it_says_is_refused(paper):
    data = bytearray(paper.read_bytes())
    at = data.rindex(b"custom/unknown.bin") - 46  # its line in the list at the end of the zip
    data[at + 24 : at + 28] = (10).to_bytes(4, "little")
    paper.write_bytes(data)
    with pytest.raises(OfficeError, match="not a package that can be read"):
        Docx(paper)


@pytest.mark.parametrize(
    "name", ["../evil.xml", "/etc/evil.xml", "word/../../evil", "C:/evil", "a\\..\\b"]
)
def test_a_path_out_of_the_document_is_refused(paper, name):
    with zipfile.ZipFile(paper, "a") as made:
        made.writestr(name, "x")
    with pytest.raises(UnsafeFile, match="outside the document"):
        Docx(paper)


@pytest.mark.filterwarnings("ignore:Duplicate name")
def test_a_part_that_is_there_twice_is_refused(paper):
    with zipfile.ZipFile(paper, "a") as made:
        made.writestr("word/document.xml", "<x/>")
    with pytest.raises(UnsafeFile, match="twice"):
        Docx(paper)


@pytest.mark.parametrize(
    "declared",
    [
        '<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;">',
        '<!ENTITY a SYSTEM "file:///etc/hostname">',
        '<!ENTITY % a SYSTEM "http://example.org/x">',
    ],
)
@pytest.mark.parametrize("encoding", ["utf-8", "utf-16"])
def test_xml_that_declares_entities_is_refused(paper, declared, encoding):
    parts = read(paper)
    text = f"<!-- {'x' * 5000} --><!DOCTYPE w [{declared}]><w>&a;</w>"
    parts["word/document.xml"] = text.encode(encoding)
    pack(paper, parts)
    with pytest.raises(UnsafeFile, match="declares entities"):
        _ = Docx(paper).text


def test_a_large_sheet_that_declares_entities_is_refused(tmp_path):
    path = xlsx(tmp_path / "a.xlsx")
    parts = read(path)
    name = "xl/worksheets/sheet1.xml"
    head, _, rest = parts[name].partition(b"\n")
    parts[name] = head + b'<!DOCTYPE x [<!ENTITY a "b">]>' + rest
    pack(path, parts)
    with pytest.raises(UnsafeFile, match="declares entities"):
        Xlsx(path).search("x")


def test_broken_xml_is_named(paper):
    parts = read(paper)
    parts["word/document.xml"] = parts["word/document.xml"][:300]
    pack(paper, parts)
    with pytest.raises(OfficeError, match="is not XML that can be read"):
        _ = Docx(paper).text


def test_a_disguised_file_and_one_with_a_password(tmp_path):
    ole = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(100)
    (tmp_path / "locked.docx").write_bytes(ole)
    (tmp_path / "page.xlsx").write_text("<html>")
    with pytest.raises(OfficeError, match="password or in an old format"):
        open_file(tmp_path / "locked.docx")
    with pytest.raises(OfficeError, match="not a file of the kind that its ending says"):
        open_file(tmp_path / "page.xlsx")
    with pytest.raises(OfficeError, match=r"a\.pages cannot be read as a file; that works for"):
        open_file(tmp_path / "a.pages")


@pytest.mark.parametrize("ending", [".doc", ".dot", ".xls", ".xlt", ".ppt", ".pps", ".pot"])
def test_a_program_may_open_a_file_of_an_old_kind(tmp_path, ending):
    path = tmp_path / f"old{ending}"
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(100))
    refuse_disguised(path)
    path.write_text("<html>")
    with pytest.raises(OfficeError, match="not a file of the kind"):
        refuse_disguised(path)


def test_an_opendocument_file_with_a_password(tmp_path):
    path = odf(tmp_path / "a.odt", "text", "")
    parts = read(path)
    name = "META-INF/manifest.xml"
    parts[name] = parts[name].replace(
        b'manifest:media-type="text/xml"/>',
        b'manifest:media-type="text/xml"><manifest:encryption-data/></manifest:file-entry>',
    )
    pack(path, parts)
    with pytest.raises(OfficeError, match="password"):
        Odt(path)


def test_the_strict_variant_says_so(paper):
    parts = read(paper)
    parts["_rels/.rels"] = parts["_rels/.rels"].replace(
        b"schemas.openxmlformats.org/officeDocument/2006", b"purl.oclc.org/ooxml/officeDocument"
    )
    pack(paper, parts)
    with pytest.raises(OfficeError, match="Strict"):
        Docx(paper)


def test_a_changed_signature_gives_a_warning(tmp_path):
    parts = {"_xmlsignatures/sig1.xml": ("<x/>", "application/xml")}
    paper = Docx(docx(tmp_path / "a.docx", para("Boat"), parts=parts))
    paper.save()  # nothing changed: no warning
    paper.replace("Boat", "Ship")
    with pytest.warns(SignatureWarning, match=r"a\.docx was signed"):
        paper.save()
    assert "_xmlsignatures/sig1.xml" in read(paper.path)


@pytest.mark.parametrize("lock", [".~lock.paper.docx#", "~$paper.docx", "~$per.docx"])
def test_a_file_that_is_open_in_a_program_is_not_saved_over(paper, tmp_path, lock):
    before = paper.read_bytes()
    (tmp_path / lock).write_text("Ann")
    document = Docx(paper)
    document.replace("teh", "the")
    with pytest.raises(OfficeError, match="is open in a program"):
        document.save()
    assert paper.read_bytes() == before
    assert document.save(tmp_path / "other.docx").exists()


def test_a_write_that_fails_leaves_the_old_file_and_nothing_else(paper, tmp_path):
    before = paper.read_bytes()

    def write(file):
        file.write(b"half")
        raise OSError(28, "No space left on device")

    with pytest.raises(OfficeError, match=r"paper\.docx cannot be written: No space"):
        write_whole(paper, write)
    assert paper.read_bytes() == before
    assert [file.name for file in tmp_path.iterdir()] == ["paper.docx"]


def test_the_mode_and_the_link_stay(paper, tmp_path):
    paper.chmod(0o640)
    link = tmp_path / "link.docx"
    link.symlink_to(paper)
    document = Docx(link)
    document.replace("teh", "the")
    document.save()
    assert link.is_symlink()
    assert "the" in Docx(paper).text
    if os.name != "nt":
        assert paper.stat().st_mode & 0o777 == 0o640


def test_a_folder_that_is_missing(paper, tmp_path):
    with pytest.raises(OfficeError, match="there is no folder"):
        Docx(paper).save(tmp_path / "none" / "a.docx")


def test_order_and_compression_stay(paper):
    parts = read(paper)
    with zipfile.ZipFile(paper, "w") as made:
        for number, (name, data) in enumerate(reversed(parts.items())):
            how = zipfile.ZIP_STORED if number % 2 else zipfile.ZIP_DEFLATED
            made.writestr(name, data, how)
        made.comment = b"kept"

    def look():
        with zipfile.ZipFile(io.BytesIO(paper.read_bytes())) as made:
            entries = made.infolist()
            return [(e.filename, e.compress_type, e.date_time) for e in entries], made.comment

    before = look()
    document = Docx(paper)
    document.replace("teh", "the")
    document.save()
    assert look() == before


@POSIX
def test_what_is_no_file(tmp_path):
    os.mkfifo(tmp_path / "pipe.docx")
    (tmp_path / "folder.docx").mkdir()
    for name, words in {
        "pipe.docx": "is not a file that can be read",
        "folder.docx": "is a folder",
        "none.docx": "is not there",
    }.items():
        with pytest.raises(OfficeError, match=words):
            officeduo.open(tmp_path / name)
        with pytest.raises(OfficeError, match=words), officeduo.live(tmp_path / name):
            pass
    with pytest.raises(OfficeError, match="is a folder"):
        officeduo.Docx("")


@POSIX
def test_places_that_cannot_be_written(paper, tmp_path):
    document = officeduo.Docx(paper)
    document.replace("teh", "the")
    before = paper.read_bytes()
    paper.chmod(0o444)
    with pytest.raises(OfficeError, match=r"paper\.docx is read-only"):
        document.save()
    (tmp_path / "folder.docx").mkdir()
    with pytest.raises(OfficeError, match="is a folder"):
        document.save(tmp_path / "folder.docx")
    with pytest.raises(OfficeError, match="a name without an ending"):
        document.save("")
    locked = tmp_path / "locked"
    locked.mkdir(mode=0o555)
    with pytest.raises(OfficeError, match="nothing can be written in the folder"):
        document.save(locked / "a.docx")
    assert paper.read_bytes() == before


@pytest.mark.skipif(sys.platform != "linux", reason="other systems have no such names")
def test_a_name_that_is_not_utf8(paper, tmp_path):
    path = tmp_path / os.fsdecode(b"caf\xe9.docx")
    document = officeduo.open(paper)
    document.replace("teh", "the")
    document.save(path)
    assert "teh" not in officeduo.open(path).text


def test_a_format_that_fails_in_its_own_way(paper, monkeypatch):
    def load(self, file):
        raise KeyError("wind\nand rain")

    monkeypatch.setattr(officeduo.Docx, "load", load)
    with pytest.raises(OfficeError) as error:
        officeduo.open(paper)
    assert str(error.value) == f"Docx cannot read {paper.name}: KeyError: 'wind\\nand rain'"


def test_a_program_never_sees_a_file_that_is_refused(paper, tmp_path, monkeypatch):
    from officeduo.engines import ENGINES

    libreoffice = type(ENGINES["libreoffice"])
    monkeypatch.setattr(libreoffice, "missing", lambda self: None)
    monkeypatch.setattr(libreoffice, "start", lambda self, **_: pytest.fail("it was started"))
    (tmp_path / "page.docx").write_text("<html><img src='http://example.org/a.png'></html>")
    with pytest.raises(OfficeError, match="not a file of the kind that its ending says"):
        officeduo.convert(tmp_path / "page.docx", tmp_path / "a.pdf")
    pack(tmp_path / "out.docx", {**read(paper), "../evil": b""})
    with pytest.raises(UnsafeFile, match="outside the document"):
        officeduo.convert(tmp_path / "out.docx", tmp_path / "a.pdf")
    for encoding in ("utf-8", "utf-16"):
        entity = '<!DOCTYPE w [<!ENTITY a SYSTEM "file:///etc/hostname">]><w>&a;</w>'.encode(
            encoding
        )
        pack(tmp_path / "ent.docx", {**read(paper), "word/document.xml": entity})
        with pytest.raises(UnsafeFile, match="declares entities"):
            officeduo.convert(tmp_path / "ent.docx", tmp_path / "a.pdf")


@pytest.mark.parametrize(
    "why",
    [pytest.param("read-only", marks=POSIX), "lock of LibreOffice", "lock of Office", "nothing"],
)
def test_a_program_gets_a_copy_when_it_could_not_lock_the_file(paper, tmp_path, monkeypatch, why):
    folder = tmp_path / "there"
    folder.mkdir()
    source = Path(shutil.copy(paper, folder))
    lock = folder / {"lock of Office": "~$per.docx"}.get(why, ".~lock.paper.docx#")
    if why.startswith("lock"):
        lock.touch()
    folder.chmod(0o555 if why == "read-only" else 0o755)
    opened = []

    def opens(self, path, makes=""):
        opened.append(path)
        assert path.read_bytes() == paper.read_bytes()
        raise OfficeError("that is enough")

    monkeypatch.setattr("officeduo.engines.office.Office._open", opens)
    with pytest.raises(OfficeError, match="that is enough"):
        officeduo.convert(source, tmp_path / "a.pdf")
    folder.chmod(0o755)
    (path,) = opened
    assert path.name == source.name
    assert (path == source) is (why == "nothing")
    assert source.exists()
    assert path == source or not path.parent.exists()
    assert lock.exists() is why.startswith("lock")


WRONG = ["\x01", "\ud800", "\ufffe"]


@pytest.mark.parametrize("sign", WRONG)
@pytest.mark.parametrize("ending", [".docx", ".xlsx", ".pptx", ".odt", ".ods", ".odp"])
def test_signs_that_no_document_can_hold(tmp_path, ending, sign):
    document: Any = officeduo.open(SAMPLES[ending](tmp_path / f"a{ending}"))
    before = document.text
    place = document.search("Heron")[0]
    tries = [
        lambda: document.replace("Heron", f"x{sign}"),
        lambda: document.replace(re.compile("H(eron)"), lambda match: sign),
        lambda: document.add_comment(f"x{sign}", at=place),
        lambda: document.add_comment("x", at=place, author=f"x{sign}"),
        lambda: document.properties.update(title=f"x{sign}"),
    ]
    if ending in (".xlsx", ".ods"):
        tries += [lambda: document.write("A1", [["new", sign]])]
        tries += [lambda: document.write("A1", [[f'="{sign}"']])]
    if ending in (".docx", ".odt"):
        with document.tracking(), pytest.raises(OfficeError, match="cannot hold the sign"):
            document.replace("Heron", sign)
    for wrong in tries:
        with pytest.raises(OfficeError, match="cannot hold the sign"):
            wrong()
    assert (document.text, document.comments) == (before, [])
    assert not document.properties.get("title")


def test_a_group_that_is_not_in_the_pattern(paper):
    for new in (r"\9", r"\g<name>", "\\"):
        with pytest.raises(OfficeError, match="do not fit the pattern"):
            Docx(paper).replace(re.compile("t(e)h"), new)


def test_no_file_is_converted_to_itself(tmp_path):
    path = report(tmp_path / "paper.docx")
    whole = path.read_bytes()
    (tmp_path / "link.docx").symlink_to(path)
    for target in (path, tmp_path / "link.docx"):
        with pytest.raises(OfficeError, match="to itself"):
            officeduo.convert(path, target)
    assert path.read_bytes() == whole


def test_pictures_of_a_pdf_need_no_program(tmp_path):
    pypdfium2 = pytest.importorskip("pypdfium2")
    pdf = pypdfium2.PdfDocument.new()
    pdf.new_page(200, 100)
    pdf.new_page(100, 200)
    pdf.save(tmp_path / "pages.pdf")
    made = officeduo.images(tmp_path / "pages.pdf", tmp_path / "out", width=50)
    assert [path.name for path in made] == ["pages-1.png", "pages-2.png"]
    sizes = [struct.unpack(">II", path.read_bytes()[16:24]) for path in made]
    assert sizes == [(50, 25), (50, 100)]
