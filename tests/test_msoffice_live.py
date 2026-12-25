"""What officeduo promises about the real Word, Excel and PowerPoint.

Nothing here runs without `-m msoffice`. Each test makes its own small files in a folder for tests,
starts the program without a window, and ends it. CONTRIBUTING.md lists what opens.
"""

import subprocess
import time

import pytest
from packages import DOCX, HEAD, docx, names, para, xlsx

import officeduo
from officeduo.errors import OfficeError

pytestmark = pytest.mark.msoffice


def running(name):
    """The process ids of a Windows program."""
    said = subprocess.run(
        ["tasklist.exe", "/FO", "CSV", "/NH", "/FI", f"IMAGENAME eq {name}"],
        capture_output=True,
        text=True,
        timeout=30,
        check=True,
    ).stdout
    return {line.split('","')[1] for line in said.splitlines() if line.startswith(f'"{name}"')}


def told(office):
    """The programs that officeduo may end by force, by process id."""
    return office._sessions["msoffice"]._pids


@pytest.mark.parametrize(("kind", "name"), [("text", "WINWORD.EXE"), ("spreadsheet", "EXCEL.EXE")])
def test_a_new_process_that_is_gone_afterwards(kind, name):
    with officeduo.session("msoffice") as office:
        before = running(name)
        office.new(kind)
        (own,) = [pid for pid, file in told(office).items() if file == name]
        assert own not in before
        assert own in running(name)
    end = time.monotonic() + 30  # it needs some seconds to go
    while own in running(name):
        assert time.monotonic() < end
        time.sleep(0.5)


def test_a_powerpoint_of_the_user_stays(tmp_path):
    before = running("POWERPNT.EXE")
    with officeduo.session("msoffice") as office:
        office.new("presentation")
    assert running("POWERPNT.EXE") == before


def test_word_accepts_and_rejects_what_officeduo_marked(tmp_path):
    """What stands between the words, an equation too, comes and goes with the tracked changes."""
    note = f'{HEAD}<w:footnotes {names("w")}><w:footnote w:id="2">{para("Why?")}</w:footnote>'
    parts = {"word/footnotes.xml": (f"{note}</w:footnotes>", DOCX + "footnotes+xml")}
    links = [("rId7", "footnotes", "footnotes.xml")]
    words = '<w:r><w:t>teh bo</w:t><w:footnoteReference w:id="2"/><w:t>ats</w:t></w:r>'
    equations = [f"<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>" for text in ("a+b", "ab")]
    old, new = (
        docx(tmp_path / f"{n}.docx", para(words), para("So ", e, " is."), parts=parts, links=links)
        for n, e in enumerate(equations)
    )
    paper = officeduo.Docx(new)
    paper.replace("boats", "ships")
    assert paper.mark_changes(old) > 4
    paper.save()
    with officeduo.session("msoffice") as office:
        for how, first, sums in (("accept", "teh ships", "ab"), ("reject", "teh boats", "a+b")):
            opened = office.open(new)
            getattr(opened, f"{how}_changes")()
            made = officeduo.Docx(opened.save(tmp_path / f"{how}.docx"))
            opened.close()
            assert made.paragraphs[0].text == first
            assert made.xpath("string(//m:oMath)")[0].replace(" ", "") == sums
            assert made.xpath("count(//w:footnoteReference)")[0] == 1


def test_the_same_file_twice_is_refused(tmp_path):
    path = docx(tmp_path / "a.docx", para("Boats"))
    with officeduo.session("msoffice") as office:
        office.open(path)
        with pytest.raises(OfficeError, match=r"a\.docx is open in Word"):
            office.open(path)


def test_the_file_is_not_changed_by_opening_it(tmp_path):
    path = xlsx(tmp_path / "a.xlsx")
    before = path.read_bytes()
    officeduo.convert(path, tmp_path / "a.pdf", engine="msoffice")
    assert path.read_bytes() == before
    assert not list(tmp_path.glob("~$*"))
