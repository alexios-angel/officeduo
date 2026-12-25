"""A program saves beside the file. Only what can be read whole takes the place of the original."""

import os
import shutil
import signal
import time
import zipfile
from pathlib import Path

import pytest
from packages import docx, odf, para, read, run
from test_libreoffice import gone, group_of, processes, profile_of

import officeduo
from officeduo.cli import main
from officeduo.errors import EngineError, OfficeError
from officeduo.operations import Opened, document_class

ENDINGS = frozenset((".docx", ".odt", ".pdf", ".txt"))
WRONG_XML = "<w:p xmlns:w='w'><w:r></w:p></w:r>"


class Program:
    """A program that writes what the test says."""

    def __init__(self, write, lets_go=False):
        self.write, self.lets_go, self.asked = write, lets_go, []

    def ask(self, operation, document, **arguments):
        path = arguments.get("path")
        self.asked.append(path)
        if path is not None:
            self.write(path)
            return self.lets_go
        return False


def opened(path, write, **more):
    return document_class("text")(Opened(Program(write, **more), 1, path, ENDINGS, "Ann"))


def whole(path):
    docx(path, para("New"))


def wrong_xml(path):
    pack = read(docx(path, para("New")))
    with zipfile.ZipFile(path, "w") as made:
        for name, data in {**pack, "word/document.xml": WRONG_XML}.items():
            made.writestr(name, data)


def wrong_prefix(path):
    with zipfile.ZipFile(path, "w") as made:
        made.writestr("word/document.xml", "<w:p/>")


def half(path):
    path.write_bytes(docx(path, para("New")).read_bytes()[:500])


def wrong_sum(path):
    with zipfile.ZipFile(path, "w") as made:
        made.writestr("media/boat.png", b"a boat on the sea")
    path.write_bytes(path.read_bytes().replace(b"a boat on the sea", b"a goat on the sea"))


def nothing(path):
    path.write_bytes(b"")


@pytest.mark.parametrize("write", [wrong_xml, wrong_prefix, half, wrong_sum, nothing])
@pytest.mark.parametrize("elsewhere", [False, True])
def test_a_broken_file_never_takes_the_place_of_another(tmp_path, write, elsewhere):
    path, other = (docx(tmp_path / name, para("Old")) for name in ("a.docx", "b.docx"))
    before = path.read_bytes()
    paper = opened(path, write)
    with pytest.raises(EngineError, match=r"wrote a file that is broken .* is as it was"):
        paper.save(other if elsewhere else None)
    assert path.read_bytes() == before
    assert other.read_bytes() == before
    assert paper.path == path
    assert sorted(file.name for file in tmp_path.iterdir()) == ["a.docx", "b.docx"]


def test_an_empty_pdf_is_broken_and_an_empty_text_is_not(tmp_path):
    paper = opened(docx(tmp_path / "a.docx", para("Old")), nothing)
    with pytest.raises(EngineError, match="broken"):
        paper.save(tmp_path / "a.pdf")
    assert paper.save(tmp_path / "a.txt").read_bytes() == b""


def test_a_whole_file_does(tmp_path):
    path = docx(tmp_path / "a.docx", para("Old"))
    path.chmod(0o640)
    link = tmp_path / "link.docx"
    link.symlink_to(path)
    paper = opened(link, whole)
    assert paper.save() == link
    assert link.is_symlink()
    if os.name != "nt":
        assert path.stat().st_mode & 0o777 == 0o640
    assert officeduo.open(path).text == "New"
    assert [p and p.parent for p in paper._opened.session.asked] == [None, tmp_path]


def test_the_lock_beside_the_file_is_ours_until_the_program_lets_go(tmp_path):
    path = docx(tmp_path / "a.docx", para("Old"))
    paper = opened(path, whole, lets_go=True)
    lock = tmp_path / "~$a.docx"
    lock.touch()
    paper.save()
    with pytest.raises(OfficeError, match="open in a program"):
        paper.save()  # now the lock is that of somebody else
    lock.unlink()
    paper.save()


@pytest.mark.skipif(not hasattr(os, "geteuid") or not os.geteuid(), reason="root may write all")
def test_a_folder_that_cannot_be_written_is_seen_before_a_program_starts(tmp_path, capsys):
    folder = tmp_path / "locked"
    folder.mkdir()
    path = docx(folder / "a.docx", para("Old"))
    folder.chmod(0o555)
    try:
        with pytest.raises(OfficeError, match="nothing can be written in the folder"):
            officeduo.convert(path, folder / "a.pdf", engine="libreoffice")
        assert main(["convert", str(path), "--to", "pdf", "--engine", "libreoffice"]) == 1
    finally:
        folder.chmod(0o755)
    assert "say with --into where the new file goes" in capsys.readouterr().err


# with LibreOffice

STRANGE = para(
    '<w:hyperlink w:anchor="boat"><w:r><w:t>boat</w:t></w:r></w:hyperlink>'
    f"<w:sdt><w:sdtContent>{run('ferry')}</w:sdtContent></w:sdt>"
    f'<w:ins w:id="1" w:author="Ann">{run("tide")}</w:ins>'
)


@pytest.mark.libreoffice
def test_what_libreoffice_writes_is_whole_or_the_original_stays(tmp_path, capsys):
    """LibreOffice 24.2 writes broken XML for this. Another version may write it well."""
    path = docx(tmp_path / "a.docx", STRANGE)
    before = path.read_bytes()
    code = main(["changes", str(path), "--accept", "--engine", "libreoffice"])
    paper = officeduo.Docx(path)
    if code:
        assert path.read_bytes() == before
        assert "wrote a file that is broken" in capsys.readouterr().err
    else:
        assert not paper.changes
    assert paper.text == "boatferrytide"
    assert [file.name for file in tmp_path.iterdir()] == ["a.docx"]


@pytest.mark.libreoffice
def test_a_template_stays_a_template(tmp_path):
    source = docx(tmp_path / "a.docx", para("Old"))
    odt = odf(tmp_path / "b.odt", "text", "<text:p>Old</text:p>")
    with officeduo.session("libreoffice") as office:
        for first, ending in ((source, ".dotx"), (source, ".docm"), (odt, ".ott")):
            path = Path(shutil.copy(first, tmp_path / f"c{ending}"))
            paper = office.open(path)
            assert paper.replace("Old", "New") == 1
            assert paper.save() == path
            paper.close()
            assert "New" in officeduo.open(path).text


@pytest.mark.libreoffice
@pytest.mark.parametrize("which", ["helper", "soffice"])
def test_a_killed_program_leaves_no_socket(which):
    before = set(Path("/tmp").glob("OSL_PIPE_*"))
    with officeduo.session("libreoffice") as office:
        office.new("text")
        group, name = group_of(office), profile_of(office).name
        ours = set(Path("/tmp").glob("OSL_PIPE_*")) - before
        assert len(ours) == 2
        assert any(socket.name.endswith(name) for socket in ours)
        members = [pid for pid, its, words in processes() if its == group and "--headless" in words]
        for pid in [group] if which == "helper" else members:
            os.kill(pid, signal.SIGKILL)
        time.sleep(0.2)
    assert gone(group)
    assert not any(socket.exists() for socket in ours)
