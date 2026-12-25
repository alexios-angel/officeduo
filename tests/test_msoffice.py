"""What officeduo promises about Word, Excel and PowerPoint, with small stand-ins for them.

The real programs are in `test_live.py`, `test_engine_contract.py` and `test_msoffice_live.py`.
"""

import importlib
import sys
import types
from pathlib import Path

import pytest
from com import ComError, Desktop, Gone, Paper

from officeduo.engines import msoffice
from officeduo.engines.msoffice import MicrosoftOffice
from officeduo.helper.serve import Problem, Target

MISSING = MicrosoftOffice.missing  # tests get another one, from conftest.py
HERE = "officeduo.helper.msoffice"


@pytest.fixture
def desktop(monkeypatch):
    desktop = Desktop()
    for name, module in desktop.modules().items():
        monkeypatch.setitem(sys.modules, name, module)
    for name in ("office", "words", "document", "text", "cells", "slides"):
        monkeypatch.delitem(sys.modules, f"{HERE}.{name}", raising=False)
    yield desktop
    for name in ("office", "words", "document", "text", "cells", "slides"):
        sys.modules.pop(f"{HERE}.{name}", None)


def part(name):
    return importlib.import_module(f"{HERE}.{name}")


@pytest.fixture
def office(desktop):
    office = part("office").start(types.SimpleNamespace(author="Ann"))
    office.told = []
    office.tell = lambda: office.told.append(dict(office.pids))
    return office


def test_word_is_a_new_hidden_process_and_the_users_is_left_alone(desktop, office):
    theirs = desktop.user_opens("Word", r"C:\mine.docx")
    office.keep(office.open(r"C:\a.docx"))
    (ours,) = desktop.started
    assert (ours.Visible, ours.DisplayAlerts) == (False, False)
    office.stop()
    assert ours.has_quit
    assert not theirs.has_quit
    assert len(theirs.open) == 1
    assert theirs.Visible is True


def test_its_process_is_told_before_a_document_can_make_it_hang(desktop, office):
    with pytest.raises(Exception, match="corrupt"):
        office.open(r"C:\broken.docx")
    assert {"100": "WINWORD.EXE"}.items() <= office.told[0].items()


def test_when_windows_gives_the_users_program_it_is_not_used(desktop, office, monkeypatch):
    theirs = desktop.user_opens("Excel", r"C:\mine.xlsx")
    monkeypatch.setattr(sys.modules["win32com.client"], "DispatchEx", lambda name: theirs)
    with pytest.raises(Problem, match="Excel is in use; close it"):
        office.new("spreadsheet")
    office.stop()
    assert (theirs.Visible, theirs.DisplayAlerts, theirs.has_quit) == (True, True, False)


@pytest.mark.parametrize(
    "theirs", [r"\\wsl.localhost\Ubuntu\home\a.docx", r"\\WSL$\ubuntu\home\A.docx"]
)
def test_a_file_that_the_user_has_open_is_refused(desktop, office, theirs):
    desktop.user_opens("Word", theirs)
    with pytest.raises(Problem, match=r"a\.docx is open in Word; close it there"):
        office.open(r"\\wsl$\Ubuntu\home\a.docx")
    assert desktop.started == []


def test_a_file_in_protected_view_is_refused(desktop, office):
    app = desktop.user_opens("Word")
    window = types.SimpleNamespace(SourcePath=r"C:\in", SourceName="a.docx")
    app.ProtectedViewWindows.append(window)
    with pytest.raises(Problem, match="is open in Word"):
        office.open(r"C:\in\a.docx")


def test_a_program_in_which_the_user_opened_something_is_left_to_them(desktop, office):
    document = office.open(r"C:\a.xlsx")
    office.keep(document)
    office.refresh()
    assert office.pids["100"] == "EXCEL.EXE"
    desktop.started[0].Workbooks.Open(r"C:\theirs.xlsx")
    office.refresh()
    assert "100" not in office.pids  # so nobody ends it by force
    office.stop()
    (excel,) = desktop.started
    assert (excel.has_quit, excel.Visible, excel.DisplayAlerts) == (False, True, True)
    assert [held.FullName for held in excel.open] == [r"C:\theirs.xlsx"]


def test_what_the_user_opened_after_the_last_answer_counts_too(desktop, office):
    office.keep(office.open(r"C:\a.xlsx"))
    office.refresh()
    desktop.started[0].Workbooks.Open(r"C:\theirs.xlsx")
    office.stop()
    assert "100" not in office.told[-1]


def test_after_a_crash_the_session_says_so_and_the_other_program_goes_on(desktop, office):
    office.keep(office.open(r"C:\a.docx"))
    office.keep(office.open(r"C:\a.xlsx"))
    word, excel = desktop.started
    office.documents[2] = office.programs["spreadsheet"].com = Gone()
    office.refresh()
    assert set(office.pids.values()) == {"python.exe", "WINWORD.EXE"}
    with pytest.raises(ComError) as error:
        office.documents[2].Name  # noqa: B018
    assert "has crashed or was closed" in office.reason(error.value)
    office.stop()
    assert (word.has_quit, excel.has_quit) == (True, False)


@pytest.mark.parametrize("threads", [True, False])
def test_a_comment_on_a_cell_avoids_the_call_that_crashes(desktop, threads):
    said = []
    cell = types.SimpleNamespace(Comment=None, AddComment=lambda words: said.append("note"))
    if threads:
        cell.CommentThreaded, cell.AddCommentThreaded = None, said.append
    sheet = types.SimpleNamespace(Cells=lambda row, column: cell)
    book = types.SimpleNamespace(Worksheets=lambda name: sheet)
    book.Application = types.SimpleNamespace(Name="Microsoft Excel")
    part("document").add_comment(Target(None, book), "So?", ["Data", 2, 2], "Ann")
    assert said == (["Ann:\nSo?"] if threads else ["note"])


def test_the_users_powerpoint_is_shared_and_stays(desktop, office):
    theirs = desktop.user_opens("PowerPoint", r"C:\mine.pptx")
    office.keep(office.open(r"C:\a.pptx"))
    office.refresh()
    assert list(office.pids.values()) == ["python.exe"]
    assert (theirs.AutomationSecurity, theirs.Visible, theirs.DisplayAlerts) == (1, True, True)
    office.stop()
    assert not theirs.has_quit
    assert [held.FullName for held in theirs.open] == [r"C:\mine.pptx"]


@pytest.mark.parametrize("meanwhile", [True, False])
def test_our_own_powerpoint_ends_unless_the_user_opened_something(desktop, office, meanwhile):
    office.keep(office.open(r"C:\a.pptx"))
    (app,) = desktop.started
    if meanwhile:
        app.Presentations.Open(r"C:\theirs.pptx")
    office.stop()
    assert app.has_quit is not meanwhile


def test_files_open_without_macros_links_questions_and_traces(desktop, office):
    with pytest.raises(Exception, match="corrupt") as error:
        office.open(r"C:\broken.docx")
    assert office.reason(error.value) == "The file is corrupt."
    (word,) = desktop.started
    (_, how, security), *_ = word.opened_with
    assert security == 3
    assert how[:3] == (False, False, False)  # no question, not read-only, not in the recent files
    assert "no password" in how[3]
    assert word.AutomationSecurity == 1  # as before, also after an error
    assert word.Options.UpdateLinksAtOpen is True
    office.open(r"C:\a.xlsx")
    _, how, security = desktop.started[1].opened_with[0]
    assert (how[0], security, how[-2]) == (0, 3, False)


def test_the_programs_are_ended_by_number_and_name(monkeypatch):
    ran = []
    monkeypatch.setattr(msoffice.subprocess, "run", lambda command, **_: ran.append(command))
    msoffice.end_programs({"100": "WINWORD.EXE"})
    assert ran == [["taskkill.exe", "/F", "/PID", "100", "/FI", "IMAGENAME eq WINWORD.EXE"]]


# from WSL


def test_the_helper_is_started_through_uv_on_windows(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, "platform", "linux")
    monkeypatch.setenv("WSL_DISTRO_NAME", "Ubuntu")
    monkeypatch.setenv("WSLENV", "MINE/p")
    ran = []

    def run(command, **_):
        ran.append(command)
        return types.SimpleNamespace(returncode=0, stdout="W:\\a\n")

    monkeypatch.setattr(msoffice.subprocess, "run", run)
    command = msoffice.windows_python(tmp_path / "a", ["msoffice"], ["pywin32>=312"])
    assert command == [
        *("uv.exe", "run", "--quiet", "--no-project", "--with", "pywin32>=312"),
        *("python", "W:\\a", "msoffice"),
    ]
    assert ran == [["wslpath", "-a", "-w", "--", str(tmp_path / "a")]]
    assert msoffice.windows_environment()["WSLENV"] == "MINE/p:PYTHONUTF8"
    monkeypatch.delenv("WSL_DISTRO_NAME")
    assert msoffice.windows_path(tmp_path) == str(tmp_path)
    assert msoffice.windows_python(tmp_path, ["msoffice"], []) == [
        sys.executable,
        str(tmp_path),
        "msoffice",
    ]


def test_why_it_is_not_here(monkeypatch, tmp_path):
    monkeypatch.setattr(sys, "platform", "linux")
    office = MicrosoftOffice()
    monkeypatch.delenv("WSL_DISTRO_NAME", raising=False)
    assert MISSING(office) == "it runs only on Windows, and from WSL"
    monkeypatch.setenv("WSL_DISTRO_NAME", "Ubuntu")
    monkeypatch.setattr("shutil.which", lambda name: None)
    assert "needs uv on Windows" in (MISSING(office) or "")
    monkeypatch.setattr("shutil.which", lambda name: "/mnt/c/x/uv.exe")
    monkeypatch.setattr(msoffice, "windows_drives", lambda: [tmp_path])
    assert "not found" in (MISSING(office) or "")
    folder = tmp_path / "Program Files" / "Microsoft Office" / "root" / "Office16"
    folder.mkdir(parents=True)
    (folder / "EXCEL.EXE").touch()
    assert MISSING(office) is None


# words and cells


def places(paper, what):
    return [(found.Start, found.End) for found in part("words").find(paper.Content, what)]


def test_finding_codes_long_words_and_no_deleted_ones(desktop):
    long = "y" * 300
    paper = Paper(f"a^pb ^p {long} {'y' * 260} teh teh", (570, 573))
    assert places(paper, "^p") == [(1, 3), (5, 7)]
    assert places(paper, long) == [(8, 308)]
    assert paper.words[570:573] == "teh"
    assert places(paper, "teh") == [(574, 577)]
    assert places(paper, "whale") == []


def test_the_text_leaves_out_what_is_deleted(desktop):
    paper = Paper("Ferry roserises in\r\x07May.\x01\r", (6, 10))
    assert part("text").text(Target(None, paper)) == "Ferry rises in\nMay."


@pytest.mark.parametrize(
    ("value", "stored"),
    [
        ("Boat", "Boat"),
        ("007", "'007"),
        ("Jan 5", "'Jan 5"),
        ("-", "'-"),
        ("=1", "'=1"),
        ("True", "'True"),
        ("'tis", "''tis"),
    ],
)
def test_words_for_a_cell_stay_words(desktop, value, stored):
    assert part("words").as_text(value) == stored


def test_what_excel_gives_and_gets(desktop):
    cells = part("cells")
    given = [cells._value(v) for v in (12.0, 1.5, True, None, "", -2146826281, -2146826246)]
    assert given == [12, 1.5, True, None, None, "#DIV/0!", "#N/A"]
    assert [cells._given(v) for v in (3_000_000_000, True, None, "", "=A1", "7")] == [
        *(3e9, True, None, None),
        *("=A1", "'7"),
    ]
    assert cells._number([0x1F, 0x6F, 0xB2]) == 0xB26F1F


def test_excel_keeps_no_value_behind_merged_cells(desktop):
    def block(row, column, high=1, wide=1):
        rows, columns = (types.SimpleNamespace(Count=count) for count in (high, wide))
        size = {"Rows": rows, "Columns": columns, "Count": high * wide}
        return types.SimpleNamespace(Row=row, Column=column, **size)

    merged = block(1, 4, high=2, wide=3)  # D1:F2
    area = types.SimpleNamespace(
        MergeCells=None,
        HasArray=False,
        Count=2,
        Cells=lambda number: types.SimpleNamespace(MergeArea=(block(1, 3), merged)[number - 1]),
    )
    cells, sheet = (
        part("cells"),
        types.SimpleNamespace(Range=lambda *_: area, Cells=lambda *_: None),
    )
    target = Target(None, types.SimpleNamespace(Worksheets=lambda name: sheet))
    with pytest.raises(Problem, match=r"E1 is hidden behind the merged cells D1:F2.*write to D1"):
        cells.write(target, ["Data", 1, 4, 1, 5], [["x", "y"]])
    assert not hasattr(area, "Value2")
    cells.write(target, ["Data", 1, 4, 1, 5], [["x", None]])
    assert area.Value2 == [["x", None]]


def test_excel_does_not_ignore_a_part_of_an_array_formula(desktop):
    two = types.SimpleNamespace(Count=2)
    one = types.SimpleNamespace(Count=1)
    array = types.SimpleNamespace(Row=5, Column=1, Rows=two, Columns=one, Address="$A$5:$A$6")
    cell = types.SimpleNamespace(HasArray=True, CurrentArray=array)

    def area(count):
        return types.SimpleNamespace(
            MergeCells=False, HasArray=True, Count=count, Cells=lambda n: cell
        )

    cells, part_of_it, all_of_it = part("cells"), area(1), area(2)
    sheet = types.SimpleNamespace(Range=lambda *_: part_of_it, Cells=lambda *_: None)
    target = Target(None, types.SimpleNamespace(Worksheets=lambda name: sheet))
    with pytest.raises(Problem, match=r"array formula in A5:A6; write to all of it"):
        cells.write(target, ["Data", 6, 1, 6, 1], [[7]])
    assert not hasattr(part_of_it, "Value2")
    sheet.Range = lambda *_: all_of_it
    cells.write(target, ["Data", 5, 1, 6, 1], [[7], [8]])
    assert all_of_it.Value2 == [[7.0], [8.0]]


def test_signs_that_count_twice(desktop):
    assert part("words").units("a\u2602\U0001f6a2") == 4


@pytest.mark.parametrize(
    ("name", "number"),
    [("a.docx", 16), ("a.dotx", 14), ("a.xlsb", 50), ("a.csv", 62), ("a.pps", 7)],
)
def test_a_document_is_saved_through_a_file_of_its_own(desktop, office, tmp_path, name, number):
    """The program keeps open what it has saved, so officeduo gets a copy to put in its place."""
    save, close = part("document").save, part("document").close
    first = office.open(str(tmp_path / name))
    office.keep(first)
    target, made = Target(office, first), tmp_path / f"made{Path(name).suffix}"
    assert save(target) is False
    first.ReadOnly = True
    with pytest.raises(Problem, match="open in another program"):
        save(target)
    first.writes = b"boats"
    assert save(target, str(made)) is True
    assert (made.read_bytes(), first.number) == (b"boats", number)
    beside = tmp_path / f"made-open{made.suffix}"
    assert (first.FullName, beside.exists()) == (str(beside), True)
    again = tmp_path / f"again{made.suffix}"
    save(target, str(again))
    assert not beside.exists()  # the document has moved on
    close(target)
    assert sorted(path.name for path in tmp_path.iterdir()) == sorted((again.name, made.name))


def test_what_a_document_was_saved_through_goes_at_the_end_too(desktop, office, tmp_path):
    first = office.open(str(tmp_path / "a.docx"))
    office.keep(first)
    part("document").save(Target(office, first), str(tmp_path / "b.docx"))
    assert (tmp_path / "b-open.docx").exists()
    office.stop()
    assert [path.name for path in tmp_path.iterdir()] == ["b.docx"]
