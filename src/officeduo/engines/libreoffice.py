"""LibreOffice: where it is, and a Python that can talk to it."""

from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Iterator, Mapping
from pathlib import Path
from typing import ClassVar

from officeduo.engines.contract import Engine
from officeduo.engines.process import HelperSession
from officeduo.errors import EngineError
from officeduo.operations import HELPER

_FOLDERS = {
    "win32": [
        r"C:\Program Files\LibreOffice\program",
        r"C:\Program Files (x86)\LibreOffice\program",
    ],
    "darwin": ["/Applications/LibreOffice.app/Contents/MacOS"],
}
_PROBE = "import sys, uno; sys.exit(sys.version_info < (3, 9))"


class LibreOffice(Engine):
    """LibreOffice 24.8 or newer, or an older one with a Python 3.9 that has `uno`."""

    name = "libreoffice"
    title = "LibreOffice"
    opens: ClassVar[Mapping[str, str]] = {
        **dict.fromkeys(
            (".odt", ".ott", ".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".txt"),
            "text",
        ),
        **dict.fromkeys(
            (".ods", ".ots", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlt", ".csv"),
            "spreadsheet",
        ),
        **dict.fromkeys(
            (".odp", ".otp", ".pptx", ".pptm", ".potx", ".ppsx", ".ppt", ".pps", ".pot"),
            "presentation",
        ),
    }
    makes: ClassVar[Mapping[str, frozenset[str]]] = {
        "text": frozenset((".odt", ".docx", ".doc", ".rtf", ".txt", ".pdf")),
        "spreadsheet": frozenset((".ods", ".xlsx", ".xls", ".csv", ".pdf")),
        "presentation": frozenset((".odp", ".pptx", ".ppt", ".pdf")),
    }
    owns: ClassVar[frozenset[str]] = frozenset((".odt", ".ott", ".ods", ".ots", ".odp", ".otp"))

    def missing(self) -> str | None:
        """Why it cannot be used here, or None."""
        try:
            _python(_program())
        except EngineError as error:
            return str(error)
        return None

    def start(self, *, author: str, limit: float) -> HelperSession:
        """Start it with a new profile folder, so that the user's own LibreOffice is left alone."""
        program = _program()
        python, environment = _python(program)
        profile = tempfile.TemporaryDirectory(prefix="officeduo-", ignore_cleanup_errors=True)
        given = ["--program", str(program), "--profile", profile.name, "--author", author]
        given += ["--sockets", *_sockets(Path(profile.name))]
        command = [python, str(HELPER), self.name, *given]
        try:
            session = _Session(command, self.title, limit=limit, environment=environment)
        except BaseException:
            profile.cleanup()
            raise
        session.profile = profile
        session.load(self.name)
        return session


class _Session(HelperSession):
    """A session with a profile folder that goes with it."""

    profile: tempfile.TemporaryDirectory[str] | None = None

    def _end(self, *, clean: bool = False) -> None:
        super()._end(clean=clean)
        if self.profile:
            for socket in _sockets(Path(self.profile.name)):
                Path(socket).unlink(missing_ok=True)
            self.profile.cleanup()


def _sockets(profile: Path) -> list[str]:
    """Where a LibreOffice with this profile leaves its two sockets when it is ended by force.

    One has the name that officeduo gives it, the other a name made of the address of the profile.
    """
    if sys.platform == "win32":
        return []
    seal = hashlib.md5(profile.as_uri().encode("utf-16-le"), usedforsecurity=False).digest()
    names = (profile.name, "SingleOfficeIPC_" + "".join(f"{byte:x}" for byte in seal))
    folders = ("/tmp", "/var/tmp")  # LibreOffice looks for no other
    return [f"{folder}/OSL_PIPE_{os.getuid()}_{name}" for folder in folders for name in names]


def _program() -> Path:
    """The `soffice` to start. Raise EngineError when there is none."""
    asked = os.environ.get("OFFICEDUO_SOFFICE")
    if asked:
        if not Path(asked).is_file():
            raise EngineError(f"OFFICEDUO_SOFFICE says {asked}, and there is no such file")
        return Path(asked)
    on_path = shutil.which("soffice") or shutil.which("libreoffice")
    if on_path:
        return Path(on_path).resolve()
    name = "soffice.exe" if sys.platform == "win32" else "soffice"
    folders = [Path(folder) for folder in _FOLDERS.get(sys.platform, [])]
    newest = sorted(Path("/opt").glob("libreoffice*/program"), reverse=True)
    for folder in [*folders, *newest]:
        if (folder / name).is_file():
            return folder / name
    raise EngineError("LibreOffice was not found; install it, or say where in OFFICEDUO_SOFFICE")


def _python(program: Path) -> tuple[str, dict[str, str]]:
    """A Python with LibreOffice's `uno`, and the environment for it."""
    clean = {
        name: value
        for name, value in os.environ.items()
        if name not in ("PYTHONHOME", "PYTHONPATH", "VIRTUAL_ENV", "__PYVENV_LAUNCHER__")
    }
    clean |= {"PYTHONDONTWRITEBYTECODE": "1", "PYTHONUTF8": "1"}
    for python, more in _pythons(program):
        environment = clean | more
        try:
            tried = subprocess.run(
                [python, "-c", _PROBE],
                env=environment,
                capture_output=True,
                stdin=subprocess.DEVNULL,
                timeout=20,
                check=False,
            )
        except (OSError, subprocess.TimeoutExpired):
            continue
        if tried.returncode == 0:
            return python, environment
    raise EngineError(
        "LibreOffice is here, but no Python with its module `uno`; install python3-uno (Debian, "
        "Ubuntu) or libreoffice-pyuno (Fedora), or name a Python in OFFICEDUO_PYTHON"
    )


def _pythons(program: Path) -> Iterator[tuple[str, dict[str, str]]]:
    """Where a Python with `uno` can be, the likely places first."""
    asked = os.environ.get("OFFICEDUO_PYTHON")
    if asked:
        yield asked, {}
        return
    beside = program.parent
    own = ("python.exe", "python", "../Resources/python")  # Windows, Linux, macOS
    yield from ((str(beside / name), {}) for name in own if (beside / name).is_file())
    for python in filter(None, ("/usr/bin/python3", shutil.which("python3"))):
        yield python, {}
        yield python, {"PYTHONPATH": str(beside)}
