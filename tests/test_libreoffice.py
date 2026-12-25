"""What officeduo promises about the LibreOffice that it starts."""

import http.server
import os
import signal
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest
from packages import RELATION, docx, odf, pack, para, read
from test_sheets import SHEET
from test_things import NOTE

import officeduo
from officeduo.errors import EngineError, OfficeError

pytestmark = pytest.mark.libreoffice


def processes():
    """Every process: its number, its group and how it was started."""
    for place in Path("/proc").glob("[0-9]*"):
        try:
            group = int((place / "stat").read_text().rpartition(")")[2].split()[2])
            yield int(place.name), group, (place / "cmdline").read_text().split("\0")
        except OSError:  # it ended while we looked
            continue


def gone(group):
    """Whether every process of a group ends within a moment."""
    end = time.monotonic() + 5
    while members := [pid for pid, its, _ in processes() if its == group]:
        if time.monotonic() > end:
            return members == []
        time.sleep(0.05)
    return True


def group_of(session):
    return session._sessions["libreoffice"]._process.pid


def profile_of(session):
    return Path(session._sessions["libreoffice"].profile.name)


@pytest.fixture
def office():
    with officeduo.session("libreoffice") as office:
        yield office


def test_its_processes_its_profile_and_its_end(office, tmp_path, monkeypatch):
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.delenv("XDG_CONFIG_HOME", raising=False)
    paper = office.new("text")
    group, profile = group_of(office), profile_of(office)
    members = {pid: words for pid, its, words in processes() if its == group}
    programs = [words for words in members.values() if "--headless" in words]
    assert len(members) >= 3  # the helper, soffice and what soffice starts
    assert programs
    assert [path for path in profile.iterdir() if path.name.startswith("lu")]  # not in /tmp
    for words in programs:
        assert f"-env:UserInstallation={profile.as_uri()}" in words
        (accept,) = [word for word in words if word.startswith("--accept=")]
        assert accept.startswith("--accept=pipe,name=officeduo-")
    paper.add_paragraph("Not saved")
    office.stop()
    assert gone(group)
    assert not profile.exists()
    assert not (tmp_path / ".config" / "libreoffice").exists()  # where the user's own profile is


def test_two_at_once_are_strangers(office, tmp_path):
    first = office.new("text")
    with officeduo.session("libreoffice") as other:
        second = other.new("text")
        assert group_of(office) != group_of(other)
        assert profile_of(office) != profile_of(other)
        second.add_paragraph("Two")
    first.add_paragraph("One")
    assert first.text == "One"


@pytest.mark.parametrize("which", ["helper", "soffice"])
def test_after_a_crash_nothing_stays(office, which):
    paper = office.new("text")
    group, profile = group_of(office), profile_of(office)
    if which == "helper":
        victims = [group]
    else:
        victims = [pid for pid, its, w in processes() if its == group and "--headless" in w]
    for pid in victims:
        os.kill(pid, signal.SIGKILL)
    with pytest.raises(EngineError):
        _ = paper.text
    office.stop()
    assert gone(group)
    assert not profile.exists()


def test_a_file_that_somebody_has_open(office, tmp_path):
    path = docx(tmp_path / "a.docx", para("Boats"))
    lock = tmp_path / ".~lock.a.docx#"
    lock.write_text(",ann,there,01.01.2026 10:00,file:///profiles/ann/4;")
    before = path.read_bytes(), lock.read_bytes()
    paper = office.open(path)
    assert paper.text == "Boats"
    paper.add_paragraph("More")
    with pytest.raises(EngineError, match="open in another program"):
        paper.save()
    paper.save(tmp_path / "b.docx")
    with pytest.raises(OfficeError, match=r"a\.docx"):
        paper.save(path)
    paper.close()
    assert (path.read_bytes(), lock.read_bytes()) == before


def test_a_read_only_folder_and_an_old_lock(office, tmp_path):
    folder = tmp_path / "there"
    folder.mkdir()
    path = docx(folder / "a.docx", para("Boats"))
    lock = folder / ".~lock.a.docx#"
    lock.write_text("not what LibreOffice writes")
    folder.chmod(0o555)
    try:
        made = office.convert(path, tmp_path / "a.txt")
    finally:
        folder.chmod(0o755)
    assert made.read_text("utf-8-sig") == "Boats\n"
    assert lock.read_text() == "not what LibreOffice writes"


def test_new_results_of_an_ods_file(office, tmp_path):
    book = officeduo.Ods(odf(tmp_path / "a.ods", "spreadsheet", SHEET))
    book.write("A1", [[50]])
    book.write("E5", [["=SUM(1:1)"], ["=SUM($2:2)"]])
    made = office.convert(book.save(), tmp_path / "a.csv")
    lines = made.read_text("utf-8-sig").splitlines()
    assert lines[0].startswith("50,100,Heron 46 1,Merged")
    assert lines[1].startswith("1,51 trips,46085,")
    assert lines[4] == "500,,,,150"
    assert lines[5].startswith("10,1,,,46086")


def test_what_rejected_changes_bring_back(office, tmp_path):
    styles = (
        '<office:automatic-styles><style:style style:name="T1" style:family="text">'
        "<style:text-properties "
        'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
        'fo:font-weight="bold"/></style:style></office:automatic-styles><office:body>'
    )
    body = (
        '<text:p>one <text:span text:style-name="T1">bold</text:span> two</text:p>'
        f"<text:p>teh bo{NOTE}ats</text:p>"
    )
    letter = officeduo.Odt(odf(tmp_path / "a.odt", "text", body))
    data = letter.package["content.xml"].output().replace(b"<office:body>", styles.encode())
    letter = officeduo.Odt(pack(letter.path, {**read(letter.path), "content.xml": data}))
    with letter.tracking():
        assert letter.replace("bold", "large") == letter.replace("boats", "ships") == 1
    letter.save()
    for how, words in (("accept", ["large", "teh ships"]), ("reject", ["bold", "teh boats"])):
        opened = office.open(letter.path)
        getattr(opened, f"{how}_changes")()
        made = officeduo.Odt(opened.save(tmp_path / f"{how}.odt"))
        opened.close()
        (look,) = made.xpath("//style:style[style:text-properties[@*='bold']]/@style:name")
        assert made.xpath("string(//text:span[@text:style-name = $look])", look=look) == [words[0]]
        assert made.paragraphs[1].text == words[1]
        assert made.xpath("count(//text:note)") == [1]


@pytest.fixture
def web():
    """A web server on this computer that notes what it is asked for."""
    asked = []

    class Notes(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            asked.append(self.path)
            self.send_error(404)

        do_HEAD = do_OPTIONS = do_PROPFIND = do_GET

        def log_message(self, format, *args):
            pass

    with http.server.ThreadingHTTPServer(("127.0.0.1", 0), Notes) as server:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        yield f"http://127.0.0.1:{server.server_port}", asked
        server.shutdown()


def test_linked_pictures_are_not_fetched(office, web, tmp_path):
    address, asked = web
    drawing = (
        '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="p"/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:link="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>'
        "</a:graphic></wp:inline></w:drawing></w:r>"
    )
    path = docx(tmp_path / "linked.docx", para("Boats", drawing))
    links = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId9" Type="{RELATION}image" Target="{address}/boat.png" '
        'TargetMode="External"/></Relationships>'
    )
    pack(path, {**read(path), "word/_rels/document.xml.rels": links})
    office.convert(path, tmp_path / "linked.pdf")
    assert asked == []


def with_macro(path, mark):
    """A spreadsheet whose first cell calls a macro of the document, which writes a file.

    An event of the document would be no test: a hidden document has none.
    """
    library = 'xmlns:library="http://openoffice.org/2000/library" library:name="Standard"'
    code = (
        f"Function Boat()\nOpen &quot;{mark}&quot; For Output As #1\n"
        "Print #1, 1\nClose #1\nBoat = 7\nEnd Function"
    )
    parts = {
        "Basic/script-lc.xml": f"<library:libraries {library.partition(' library:n')[0]}>"
        '<library:library library:name="Standard" library:link="false"/></library:libraries>',
        "Basic/Standard/script-lb.xml": f"<library:library {library} "
        'library:readonly="false" library:passwordprotected="false">'
        '<library:element library:name="Module1"/></library:library>',
        "Basic/Standard/Module1.xml": "<script:module "
        'xmlns:script="http://openoffice.org/2000/script" script:name="Module1" '
        f'script:language="StarBasic">{code}</script:module>',
    }
    cell = (
        '<table:table-cell table:formula="of:=BOAT()" office:value-type="float" office:value="1"/>'
    )
    table = (
        f'<table:table table:name="Data"><table:table-row>{cell}</table:table-row></table:table>'
    )
    return odf(path, "spreadsheet", table, parts)


def test_macros_do_not_run(office, tmp_path):
    book = office.open(with_macro(tmp_path / "macro.ods", tmp_path / "ran.txt"))
    assert book.formulas("Data!A1") == [["=BOAT()"]]
    book.recalculate()
    assert book.read("Data!A1") != [[7]]
    assert not (tmp_path / "ran.txt").exists()


def test_the_author_is_the_one_in_the_settings(tmp_path, monkeypatch):
    monkeypatch.setenv("OFFICEDUO_AUTHOR", "Ann & Ben")
    with officeduo.session("libreoffice") as office:
        paper = office.new("text")
        paper.add_paragraph("Boats")
        paper.add_comment("Many?", at="Boats")
        with paper.tracking():
            paper.add_paragraph("More")
        assert {c.author for c in (*paper.comments, *paper.changes)} == {"Ann & Ben"}


def test_a_file_that_libreoffice_cannot_read(office, tmp_path):
    good = docx(tmp_path / "good.docx", para("Boats"))
    (tmp_path / "half.docx").write_bytes(good.read_bytes()[:600])
    with pytest.raises(OfficeError, match=r"half\.docx"):
        office.open(tmp_path / "half.docx")
    assert office.open(good).text == "Boats"  # the program is still well


@pytest.mark.parametrize("name", [b"caf\xc3\xa9 & 100%.docx", b"caf\xe9.docx"])
def test_names_with_unusual_signs(office, tmp_path, name):
    path = docx(tmp_path / os.fsdecode(name), para("Boats"))
    paper = office.open(path)
    paper.replace("Boats", "Ships")
    paper.save()
    assert officeduo.open(path).text == "Ships"


def test_nothing_is_written_without_save(tmp_path):
    path = docx(tmp_path / "a.docx", para("Boats"))
    before = path.read_bytes()
    with officeduo.live(path, "libreoffice") as paper:
        paper.replace("Boats", "Ships")
    assert path.read_bytes() == before
    assert [file.name for file in tmp_path.iterdir()] == ["a.docx"]


def test_when_the_caller_is_killed_and_libreoffice_hangs(tmp_path):
    """The helper waits 30 seconds for it, then ends both and deletes the profile."""
    script = """
import officeduo
office = officeduo.session("libreoffice")
office.new("text")
session = office._sessions["libreoffice"]
print(session._process.pid, session.profile.name, flush=True)
input()
"""
    pipe = subprocess.PIPE
    with subprocess.Popen([sys.executable, "-c", script], stdin=pipe, stdout=pipe) as caller:
        assert caller.stdout
        group, profile = caller.stdout.readline().decode().split()
        for pid, its, words in list(processes()):
            if its == int(group) and "--headless" in words:
                os.kill(pid, signal.SIGSTOP)
        caller.kill()
    end = time.monotonic() + 45
    while Path(profile).exists() and time.monotonic() < end:
        time.sleep(0.1)
    assert not Path(profile).exists()
    assert gone(int(group))
