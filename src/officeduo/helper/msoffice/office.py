"""Word, Excel and PowerPoint: start them, open documents, and end them without harm to the user's.

Word and Excel are started as new processes. PowerPoint has only one, which is shared with the user.
"""

from __future__ import annotations

import gc
import os
import re
import subprocess
from collections.abc import Generator
from contextlib import contextmanager, suppress
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client
import win32process

from officeduo.helper.serve import Office, Problem

INCH = 72  # Office counts in points
NAMES = {"text": "Word", "spreadsheet": "Excel", "presentation": "PowerPoint"}
FILES = {"text": "WINWORD.EXE", "spreadsheet": "EXCEL.EXE"}
_ENDINGS = {
    **dict.fromkeys((".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlt"), "spreadsheet"),
    **dict.fromkeys((".xlsb", ".csv", ".ods"), "spreadsheet"),
    **dict.fromkeys((".pptx", ".pptm", ".potx", ".ppsx", ".ppt", ".pps"), "presentation"),
    **dict.fromkeys((".pot", ".odp"), "presentation"),
}  # Word opens the others
_WRONG = "officeduo: no password"  # a file with a password fails with this one, and asks nobody
_NO_MACROS = 3  # msoAutomationSecurityForceDisable
_ONE_SHEET = -4167  # xlWBATWorksheet
_LEFT_OUT = pythoncom.Missing
_GONE = {-2147023174, -2147023170, -2147417848}  # no RPC server, RPC failed, disconnected


def start(options: Any) -> MicrosoftOffice:
    """Be ready. Each program starts when a document first needs it."""
    return MicrosoftOffice(options.author)


class Program:
    """One of the three, and whether officeduo may end it."""

    def __init__(self, kind: str) -> None:
        """Start it, or join the PowerPoint that runs."""
        self.kind, self.name = kind, NAMES[kind]
        self.shared = kind == "presentation"
        self.started = not self.shared or running(kind) is None
        try:
            self.com = win32com.client.DispatchEx(f"{self.name}.Application")
        except pythoncom.com_error as error:
            raise Problem(f"{self.name} cannot be started: {words(error)}") from None
        if not self.shared:
            if self.count():  # Windows gave the one that the user works in: do nothing with it
                raise Problem(f"{self.name} is in use; close it, and try again")
            self.com.DisplayAlerts = False
            self.com.Visible = False
        self.pid = self._pid()

    def _pid(self) -> str:
        """Its process id, to end it when it hangs. PowerPoint is never ended by force."""
        if self.shared:
            return ""
        with suppress(pythoncom.com_error, AttributeError):  # then it cannot be ended by force
            if self.kind == "spreadsheet":
                return str(win32process.GetWindowThreadProcessId(self.com.Hwnd)[1])
            empty = self.com.Documents.Add()  # Word tells the window only of a document
            try:
                return str(win32process.GetWindowThreadProcessId(empty.ActiveWindow.Hwnd)[1])
            finally:
                empty.Close(0)
        return ""

    def count(self) -> int:
        """How many documents are open in it, those of the user included."""
        held = len(_documents(self.com, self.kind))
        with suppress(pythoncom.com_error, AttributeError):
            held += self.com.ProtectedViewWindows.Count
        return held

    @contextmanager
    def careful(self) -> Generator[None]:
        """Open documents without macros and links. All is as before afterwards, for the user."""
        before = self.com.AutomationSecurity
        self.com.AutomationSecurity = _NO_MACROS
        links = self.com.Options.UpdateLinksAtOpen if self.kind == "text" else None
        try:
            if links:
                self.com.Options.UpdateLinksAtOpen = False
            yield
        finally:
            self.com.AutomationSecurity = before
            if links:
                self.com.Options.UpdateLinksAtOpen = links

    def end(self) -> None:
        """Quit it when nobody else has a document in it; else leave it to them, to be seen."""
        if not self.started:
            return
        if self.count():
            if not self.shared:
                self.com.DisplayAlerts = True if self.kind == "spreadsheet" else -1
                self.com.Visible = True
            return
        self.com.Quit()


class MicrosoftOffice(Office):
    """The programs that were needed so far, and the documents open in them."""

    title = "Microsoft Office"

    def __init__(self, author: str) -> None:
        """No program runs yet."""
        super().__init__()
        self.author = author
        self.programs: dict[str, Program] = {}
        self.held: list[str] = []
        """Files that documents were saved to and are open from. `tidy` deletes them."""
        self._me = {str(os.getpid()): "python.exe"}
        self.pids = dict(self._me)

    def program(self, kind: str) -> Program:
        """The program for a kind of document."""
        if kind not in self.programs:
            self.programs[kind] = Program(kind)
            self.refresh()
            self.tell()  # the caller must know the process before a document can make it hang
        return self.programs[kind]

    def refresh(self) -> None:
        """Say which programs may be ended by force: not one in which the user has a document."""
        self.pids = dict(self._me)
        for kind, program in self.programs.items():
            mine = 0
            for held in self.documents.values():
                with suppress(pythoncom.com_error, AttributeError):  # its program has crashed
                    mine += kind_of(held) == kind
            with suppress(pythoncom.com_error, AttributeError):
                if program.pid and program.count() <= mine:
                    self.pids[program.pid] = FILES[kind]

    def open(self, path: str) -> Any:
        """Open a document, unless somebody has it open."""
        kind = _ENDINGS.get(Path(path).suffix.lower(), "text")
        self.refuse_open(kind, path)
        program = self.program(kind)
        with program.careful():
            return _open(program, path)

    def refuse_open(self, kind: str, path: str) -> None:
        """Raise a Problem when the user, or this session, has the file open."""
        mine = self.programs.get(kind)
        for com in (running(kind), mine.com if mine else None):
            if com is not None and same_file(path) in _open_paths(com, kind):
                name = Path(path).name
                raise Problem(f"{name} is open in {NAMES[kind]}; close it there, and try again")

    def new(self, kind: str) -> Any:
        """Make an empty document."""
        com = self.program(kind).com
        if kind == "text":
            return com.Documents.Add()
        return com.Workbooks.Add(_ONE_SHEET) if kind == "spreadsheet" else com.Presentations.Add(0)

    def stop(self) -> None:
        """Close the documents without saving. Then end what officeduo started and nobody else uses.

        The order matters: a program stays when something still points into it as it quits.
        """
        for document in self.documents.values():
            with suppress(Exception):  # it is gone already
                shut(document)
        self.documents = {}
        self.tidy()
        self.refresh()  # what the user opened since the last answer must not be ended by force
        self.tell()
        gc.collect()
        while self.programs:
            _, program = self.programs.popitem()
            with suppress(Exception):
                program.end()
            del program
            gc.collect()

    def tidy(self) -> None:
        """Delete the files that documents were saved to, but those that are open."""
        used = set()
        for document in self.documents.values():
            with suppress(pythoncom.com_error, AttributeError):  # its program has crashed
                used.add(same_file(document.FullName))
        for path in [path for path in self.held if same_file(path) not in used]:
            with suppress(PermissionError):  # it is open after all; the next time will do
                with suppress(FileNotFoundError):
                    Path(path).unlink()
                self.held.remove(path)

    def give_up(self) -> None:
        """End the programs that hang, and this helper."""
        for pid, name in self.pids.items():
            if name != "python.exe":
                command = ["taskkill.exe", "/F", "/PID", pid, "/FI", f"IMAGENAME eq {name}"]
                subprocess.run(command, capture_output=True, check=False)
        super().give_up()

    def reason(self, error: BaseException) -> str:
        """The program's own sentence when it gave one."""
        if getattr(error, "hresult", None) in _GONE:
            return "the program has crashed or was closed; start a new session"
        return words(error)


def _open(program: Program, path: str) -> Any:
    com = program.com
    if program.kind == "text":  # no question about converting, not in the list of recent files
        passwords = (_WRONG, _WRONG, False, _WRONG, _WRONG)
        return com.Documents.Open(path, False, False, False, *passwords)
    if program.kind == "spreadsheet":  # links stay; no notice when it is read-only; not "recent"
        first = (path, 0, False, _LEFT_OUT, _WRONG, _WRONG, True)
        return com.Workbooks.Open(
            *first, _LEFT_OUT, _LEFT_OUT, False, False, _LEFT_OUT, False, False
        )
    return com.Presentations.Open(path, 0, 0, 0)  # to change it, under its name, without a window


def shut(document: Any) -> None:
    """Close a document without saving it."""
    kind = kind_of(document)
    if kind == "presentation":
        document.Saved = -1  # it has no argument for this
        document.Close()
    else:
        document.Close(0 if kind == "text" else False)


def kind_of(document: Any) -> str:
    """Which kind of document this is."""
    name = str(document.Application.Name)
    return next(kind for kind, program in NAMES.items() if program in name)


def running(kind: str) -> Any:
    """The program that the user has open, or None."""
    try:
        return win32com.client.GetActiveObject(f"{NAMES[kind]}.Application")
    except pythoncom.com_error:
        return None


def _documents(com: Any, kind: str) -> list[Any]:
    held = {"text": "Documents", "spreadsheet": "Workbooks", "presentation": "Presentations"}
    return list(getattr(com, held[kind]))


def _open_paths(com: Any, kind: str) -> set[str]:
    """The files that are open in a program, those in Protected View included."""
    found = set()
    with suppress(pythoncom.com_error, AttributeError):  # it is busy, or it ends just now
        found = {same_file(document.FullName) for document in _documents(com, kind)}
        for window in com.ProtectedViewWindows:
            found.add(same_file(f"{window.SourcePath}\\{window.SourceName}"))
    return found


def same_file(path: Any) -> str:
    r"""One form for a path, to compare it: `\\wsl$\` and `\\wsl.localhost\` are the same."""
    plain = os.path.normpath(str(path)).lower()
    return re.sub(r"^\\\\wsl\$\\", r"\\\\wsl.localhost\\", plain)


def words(error: BaseException) -> str:
    """The readable part of an error from COM."""
    info = getattr(error, "excepinfo", None)
    said = str(info[2]) if info and info[2] else str(getattr(error, "strerror", None) or error)
    return " ".join(said.split())


def date(moment: Any) -> str:
    """A time from COM as "2026-01-31T10:20:30"."""
    return str(moment)[:19].replace(" ", "T")
