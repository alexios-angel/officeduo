"""The command, as somebody at a terminal sees it."""

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from packages import docx, odf, para, report, xlsx

import officeduo
from officeduo.cli import main
from officeduo.engines import ENGINES
from officeduo.formats import FORMATS, register
from officeduo.formats.contract import Format


@pytest.fixture
def run(capsys):
    """Run a command: its exit code, its output, and its lines on standard error."""

    def go(*arguments):
        code = main([str(argument) for argument in arguments])
        said = capsys.readouterr()
        lines = said.err.splitlines()
        assert "Traceback" not in said.err
        return code, said.out, lines

    return go


@pytest.fixture
def paper(tmp_path):
    return report(tmp_path / "paper.docx")


def test_help_version_and_wrong_usage(run):
    code, out, _ = run("--help")
    assert code == 0
    assert "officeduo replace teh the" in out
    assert run("--version")[:2] == (0, f"officeduo {officeduo.__version__}\n")
    for wrong in ([], ["sing"], ["search", "x"], ["search", "", "a.docx"], ["text", ""]):
        code, out, lines = run(*wrong)
        assert (code, out) == (2, "")
        assert lines[-1].startswith("officeduo")


def test_every_command_has_help_with_an_example(run):
    from officeduo.cli import parser

    (commands,) = [action for action in parser()._actions if action.choices]
    for name in commands.choices or ():
        code, out, _ = run(name, "--help")
        assert code == 0
        assert f"example:\n  officeduo {name} " in out


def test_info(run, paper, tmp_path):
    book = xlsx(tmp_path / "boats.xlsx")
    code, out, _ = run("info", paper, book)
    assert code == 0
    assert "  kind: text\n" in out
    assert "  sheets: Data, My notes\n" in out
    code, out, _ = run("info", paper, "--json")
    (facts,) = json.loads(out)
    assert (facts["words"], facts["macros"], facts["signed"]) == (16, False, False)


def test_text(run, paper):
    assert run("text", paper)[1].splitlines()[0] == "Harbour report"
    assert run("text", paper, "--where")[1].splitlines()[2] == "paragraph 3: In teh autumn it fell."
    assert json.loads(run("text", paper, "--json")[1])[0]["where"] == "paragraph 1"


def test_search(run, paper, tmp_path):
    other = docx(tmp_path / "other.docx", para("Nothing here"))
    code, out, lines = run("search", "teh", paper, other)
    assert (code, len(out.splitlines()), lines) == (0, 2, [])
    code, out, _ = run("search", r"[a-z]*umn", paper, "--regex", "--json")
    assert (code, json.loads(out)[0]["found"]) == (0, "autumn")
    assert run("search", "whale", paper, other) == (1, "", [])
    code, _, lines = run("search", "(", paper, "--regex")
    assert code == 2
    assert "not a regular expression" in lines[-1]


def test_a_file_that_fails_is_named_and_the_others_go_on(run, paper, tmp_path):
    (tmp_path / "bad.docx").write_bytes(b"PK\x03\x04 no")
    code, out, lines = run("search", "teh", tmp_path / "bad.docx", tmp_path / "none.docx", paper)
    assert (code, len(out.splitlines()), len(lines)) == (1, 2, 2)
    assert lines[0].startswith("officeduo: ")
    assert "bad.docx" in lines[0]
    assert "none.docx is not there" in lines[1]


def test_replace(run, paper, tmp_path):
    before = paper.read_bytes()
    code, out, _ = run("replace", "teh", "the", paper, "--dry-run")
    assert (code, out) == (0, f"{paper}: would change 2 places\n")
    assert run("replace", "whale", "x", paper)[0] == 1
    assert run("replace", "teh", "the", paper, "-o", tmp_path / "new.docx")[0] == 0
    assert paper.read_bytes() == before
    assert "teh" not in officeduo.open(tmp_path / "new.docx").text
    code, out, _ = run("replace", "(t)eh", r"\1he", paper, "--regex", "--json")
    assert json.loads(out) == [{"file": str(paper), "places": 2}]
    assert "In the autumn" in officeduo.open(paper).text
    assert run("replace", "a", "b", paper, paper, "-o", tmp_path / "x.docx")[0] == 2


def test_words_that_are_only_in_numbers(run, tmp_path):
    book = xlsx(tmp_path / "boats.xlsx")
    code, out, lines = run("replace", "20.5", "21", book)
    assert (code, out) == (1, f"{book}: changed 0 places\n")
    assert lines == [
        "officeduo: boats.xlsx: 1 cell with '20.5' left alone: a number, a date or the result of a "
        "formula; write() in Python changes cells"
    ]
    assert run("replace", "whale", "x", book)[2] == []
    assert "numbers, dates and formulas stay" in run("replace", "--help")[1]


@pytest.mark.parametrize("kind", ["xlsx", "ods"])
def test_what_stays_and_what_waits_after_a_change_to_a_spreadsheet(run, tmp_path, kind):
    book = tmp_path / f"boats.{kind}"
    if kind == "xlsx":
        xlsx(book)
    else:
        words = (
            '<table:table-cell office:value-type="string"{}><text:p>{}</text:p></table:table-cell>'
        )
        cells = [("", "Gull"), *[(' table:formula="of:=[.A1]"', "Gull boat")] * 4]
        cells = "".join(words.format(*cell) for cell in cells)
        row = f"<table:table-row>{cells}</table:table-row>"
        odf(book, "spreadsheet", f'<table:table table:name="Data">{row}</table:table>')
    stays = 1 if kind == "xlsx" else 4
    left = f"officeduo: {book.name}: {stays} cell{'' if stays == 1 else 's'} with 'Gull' left alone"
    code, out, lines = run("replace", "Gull", "Tern", book, "--dry-run")
    assert (code, out, len(lines)) == (0, f"{book}: would change 1 place\n", 1)
    assert lines[0].startswith(left)
    code, out, lines = run("replace", "Gull", "Tern", book)
    assert (code, out, len(lines)) == (0, f"{book}: changed 1 place\n", 2)
    waits = "4 formulas will be worked out when a program opens the file"
    assert f"officeduo: {book.name}: {waits}" in lines
    assert any(line.startswith(left) for line in lines)


def test_page_numbers_that_are_left_alone(run, tmp_path):
    body = "<text:p>Page <text:page-number>3</text:page-number> of 3</text:p>"
    paper = odf(tmp_path / "a.odt", "text", body)
    _, out, lines = run("replace", "3", "4", paper)
    assert out == f"{paper}: changed 1 place\n"
    assert lines == [
        "officeduo: a.odt: 1 paragraph with '3' left alone: a page number, which programs work out"
    ]
    assert officeduo.open(paper).text == "Page 3 of 4"


def test_large_and_small_letters(run, paper):
    assert run("search", "FERRY", paper)[0] == 1
    assert run("search", "(?i)FERRY", paper, "--regex")[0] == 0
    said = " ".join(run("search", "--help")[1].split())
    assert "large and small letters count" in said
    assert "(?i) at its start: large or small letters" in said


def test_replace_as_tracked_changes(run, paper, tmp_path):
    assert run("replace", "teh", "the", paper, "--track", "--author", "Ann")[0] == 0
    code, out, _ = run("changes", paper)
    assert (code, len(out.splitlines())) == (0, 4)
    assert "paragraph 2, deleted, Ann: eh\nparagraph 2, inserted, Ann: he\n" in out
    code, _, lines = run("replace", "Gull", "Tern", xlsx(tmp_path / "a.xlsx"), "--track")
    assert (code, "no tracked changes" in lines[0]) == (1, True)


def test_comments(run, paper):
    before = paper.read_bytes()
    given = ["comments", paper, "--add", "Which?", "--at", "autumn", "--author", "Ann"]
    code, out, _ = run(*given, "--dry-run")
    assert (code, "Which?" in out, paper.read_bytes() == before) == (0, True, True)
    run(*given)
    run("comments", paper, "--add", "So?", "--at", "Harbour", "--author", "Ben")
    code, out, _ = run("comments", paper, "--json")
    assert [(c["text"], c["author"]) for c in json.loads(out)] == [
        ("So?", "Ben"),
        ("Which?", "Ann"),
    ]
    assert "Which?" not in run("comments", paper, "--author", "Ben")[1]
    code, out, _ = run("comments", paper, "--remove", "--author", "Ben")
    assert (code, out) == (0, "removed 1 comment\n")
    assert len(officeduo.Docx(paper).comments) == 1
    assert run("comments", paper, "--add", "x")[0] == 2
    assert run("comments", paper, "-o", "x.docx")[0] == 2
    code, _, lines = run("comments", paper, "--add", "x", "--at", "whale")
    assert (code, "whale" in lines[0]) == (1, True)


def test_changes_since_an_earlier_version(run, paper, tmp_path):
    new = tmp_path / "new.docx"
    run("replace", "fell", "rose", paper, "-o", new)
    marked = tmp_path / "marked.docx"
    code, out, _ = run("changes", new, "--since", paper, "-o", marked, "--author", "Ann")
    assert code == 0
    assert "deleted, Ann: fell" in out
    assert officeduo.Docx(new).changes == []
    assert len(officeduo.Docx(marked).changes) == 2
    code, _, lines = run("changes", marked, "--since", paper)
    assert (code, "accept or reject the tracked changes first" in lines[0]) == (1, True)
    code, out, _ = run("changes", marked, "--accept", "--dry-run")
    assert (code, out) == (0, "would accept 2 changes\n")


def test_xpath_and_compare(run, paper, tmp_path):
    code, out, _ = run("xpath", paper, "//w:b", "--json")
    assert (code, json.loads(out)[0].startswith("<w:b ")) == (0, True)
    assert run("xpath", paper, "//w:nothing")[0] == 1
    code, _, lines = run("xpath", paper, "//(")
    assert (code, len(lines)) == (1, 1)
    new = tmp_path / "new.docx"
    run("replace", "teh spring", "the spring", paper, "-o", new)
    assert run("compare", paper, paper) == (0, "", [])
    code, out, _ = run("compare", paper, new)
    assert (code, "'teh'" in out or "teh spring" in out) == (1, True)
    assert json.loads(run("compare", paper, new, "--json")[1])[0]["what"]


# what lets files get lost


def test_two_files_never_become_one(run, paper, tmp_path):
    odt = odf(tmp_path / "paper.odt", "text", "<text:p>Boats</text:p>")
    for command in (["convert", "--to", "pdf"], ["images", "--into", tmp_path]):
        code, _, lines = run(*command, paper, odt)
        assert (code, "would both" in lines[-1]) == (2, True)
    code, _, lines = run("convert", paper, odt, "--to", "odt")
    assert (code, "one of the files" in lines[-1]) == (2, True)
    assert officeduo.open(odt).text == "Boats"


def test_what_convert_would_do(run, paper, tmp_path):
    (tmp_path / "paper.pdf").write_bytes(b"old")
    code, out, _ = run("convert", paper, "--to", ".PDF", "--dry-run")
    assert (code, out.count("replaces the one that is there")) == (0, 1)
    assert run("convert", tmp_path / "none.docx", "--to", "pdf", "--dry-run")[0] == 1
    assert run("convert", paper, "--to", "", "--dry-run")[0] == 2
    assert run("images", paper, "--into", tmp_path, "--width", "0")[0] == 2


# programs and plug-ins


def test_engines(run, monkeypatch):
    def broken(self):
        raise ValueError("no\nwind")

    monkeypatch.setattr(type(ENGINES["libreoffice"]), "missing", broken)
    code, out, _ = run("engines")
    assert (code, len(out.splitlines())) == (0, 2)
    assert "libreoffice: LibreOffice, its engine is broken (ValueError: no wind)" in out
    assert {e["name"] for e in json.loads(run("engines", "--json")[1])} == {
        "msoffice",
        "libreoffice",
    }


def test_no_program_for_it(run, paper, monkeypatch):
    monkeypatch.setattr(type(ENGINES["libreoffice"]), "missing", lambda self: "it is on a boat")
    code, _, lines = run("convert", paper, "--to", "pdf")
    assert (code, len(lines), "it is on a boat" in lines[0]) == (1, 1, True)
    code, _, lines = run("convert", paper, "--to", "pdf", "--engine", "")
    assert code == 2


def test_a_format_from_outside_that_fails(run, paper, tmp_path):
    class Broken(Format):
        endings, kind = (".broken",), "text"

        def load(self, file): ...
        def dump(self, file): ...
        def pieces(self):
            raise ZeroDivisionError("no\nboats")

    register(Broken)
    try:
        (tmp_path / "a.broken").touch()
        code, out, lines = run("search", "teh", tmp_path / "a.broken", paper)
        assert (code, len(out.splitlines())) == (1, 2)
        assert lines == [f"officeduo: {tmp_path / 'a.broken'}: ZeroDivisionError: no boats"]
    finally:
        FORMATS.unregister(".broken")


def test_a_warning_is_one_line(run, tmp_path):
    parts = {"_xmlsignatures/sig1.xml": ("<a/>", "")}
    paper = docx(tmp_path / "signed.docx", para("teh"), parts=parts)
    code, _, lines = run("replace", "teh", "the", paper)
    assert (code, len(lines)) == (0, 1)
    assert lines[0].startswith("officeduo: warning: signed.docx was signed")


# the real process


def command(*arguments, **more):
    return subprocess.run(
        [sys.executable, "-m", "officeduo", *arguments],
        capture_output=True,
        timeout=60,
        check=False,
        **more,
    )


@pytest.mark.parametrize("words", [["--help"], ["text", "paper.docx"]])
@pytest.mark.skipif(sys.platform == "win32", reason="pipes end in another way")
def test_a_reader_that_has_seen_enough(paper, words):
    reader, writer = os.pipe()
    os.close(reader)
    with os.fdopen(writer, "wb") as closed:
        done = subprocess.run(
            [sys.executable, "-m", "officeduo", *words],
            stdout=closed,
            stderr=subprocess.PIPE,
            timeout=60,
            check=False,
        )
    assert (done.returncode, done.stderr) == (1, b"")


@pytest.mark.skipif(not Path("/dev/full").exists(), reason="needs /dev/full")
def test_a_full_disk(paper):
    with Path("/dev/full").open("wb") as full:
        done = subprocess.run(
            [sys.executable, "-m", "officeduo", "text", "paper.docx"],
            stdout=full,
            stderr=subprocess.PIPE,
            timeout=60,
            check=False,
        )
    assert done.returncode == 1
    assert (
        done.stderr.decode() == "officeduo: the output cannot be written: No space left on device\n"
    )


def test_output_is_utf8_whatever_the_system_says(tmp_path):
    docx(tmp_path / "a.docx", para("Café ☂"))
    done = command("text", "a.docx", env={**os.environ, "PYTHONIOENCODING": "cp1252"})
    assert (done.returncode, done.stdout.decode("utf-8").strip()) == (0, "Café ☂")


@pytest.mark.skipif(sys.platform != "linux", reason="other systems have no such names")
def test_names_and_words_that_are_not_utf8(tmp_path):
    report(tmp_path / os.fsdecode(b"caf\xe9.docx"))
    done = command("search", "teh", b"caf\xe9.docx", "--json")
    assert (done.returncode, done.stderr) == (0, b"")
    assert json.loads(done.stdout)[0]["file"] == os.fsdecode(b"caf\xe9.docx")
    assert command("search", b"\xff", b"caf\xe9.docx").returncode == 1
    done = command("replace", "teh", b"\xff", b"caf\xe9.docx")
    assert (done.returncode, done.stderr.count(b"\n")) == (1, 1)
