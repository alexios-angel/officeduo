"""Microsoft Office: whether it is here, and how to start its helper on Windows, also from WSL."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from collections.abc import Mapping, Sequence
from contextlib import suppress
from pathlib import Path
from typing import ClassVar

from officeduo.engines.contract import Engine
from officeduo.engines.process import HelperSession
from officeduo.errors import EngineError
from officeduo.operations import HELPER

_PROGRAMS = ("Word", "Excel", "PowerPoint")
_FILES = ("WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE")
_FOLDERS = ("root/Office*", "Office*")
_PACKAGES = ("pywin32>=312",)


class MicrosoftOffice(Engine):
    """Word, Excel and PowerPoint for Windows, through COM."""

    name = "msoffice"
    title = "Microsoft Office"
    opens: ClassVar[Mapping[str, str]] = {
        **dict.fromkeys(
            (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".odt"), "text"
        ),
        **dict.fromkeys(
            (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlt", ".xlsb", ".csv", ".ods"),
            "spreadsheet",
        ),
        **dict.fromkeys(
            (".pptx", ".pptm", ".potx", ".ppsx", ".ppt", ".pps", ".pot", ".odp"), "presentation"
        ),
    }
    makes: ClassVar[Mapping[str, frozenset[str]]] = {
        "text": frozenset((".docx", ".docm", ".doc", ".rtf", ".odt", ".pdf")),
        "spreadsheet": frozenset((".xlsx", ".xlsm", ".xls", ".ods", ".csv", ".pdf")),
        "presentation": frozenset((".pptx", ".pptm", ".ppt", ".odp", ".pdf")),
    }
    owns: ClassVar[frozenset[str]] = frozenset(
        (
            *(".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf"),
            *(".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlt", ".xlsb"),
            *(".pptx", ".pptm", ".potx", ".ppsx", ".ppt", ".pps", ".pot"),
        )
    )

    def missing(self) -> str | None:
        """Why it cannot be used here, or None. This only looks for files and names."""
        if in_wsl():
            if shutil.which("uv.exe") is None:
                return "from WSL it needs uv on Windows; run winget install astral-sh.uv there"
            found = any(
                any(drive.glob(f"Program Files*/Microsoft Office/{folder}/{file}"))
                for drive in windows_drives()
                for folder in _FOLDERS
                for file in _FILES
            )
        elif sys.platform == "win32":
            found = _registered()
        else:
            return "it runs only on Windows, and from WSL"
        return None if found else "Word, Excel and PowerPoint were not found"

    def start(self, *, author: str, limit: float) -> HelperSession:
        """Start the helper. Each program is started when a document first needs it."""
        session = HelperSession(
            windows_python(HELPER, [self.name, "--author", author], _PACKAGES),
            self.title,
            limit=limit,
            environment=windows_environment(),
            there=windows_path,
            end_programs=end_programs,
        )
        session.load(self.name)
        return session


def _registered() -> bool:
    """Whether one of the programs is known to Windows."""
    if sys.platform != "win32":
        return False
    import winreg  # Windows only

    for program in _PROGRAMS:
        try:
            winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{program}.Application\CLSID").Close()
        except OSError:
            continue
        return True
    return False


_UV = ("uv.exe", "run", "--quiet", "--no-project")
"""--no-project: or uv would put a Windows environment into the `.venv` that WSL uses."""


def in_wsl() -> bool:
    """Whether this is a Linux inside Windows."""
    return sys.platform == "linux" and "WSL_DISTRO_NAME" in os.environ


def windows_python(script: Path, arguments: Sequence[str], packages: Sequence[str]) -> list[str]:
    """The command that runs a script in a Python on Windows, with these packages."""
    if not in_wsl():
        return [sys.executable, str(script), *arguments]
    given = [word for package in packages for word in ("--with", package)]
    return [*_UV, *given, "python", windows_path(script), *arguments]


def windows_environment() -> dict[str, str]:
    """The environment for that Python. WSLENV names the variables that cross into Windows."""
    crossing = [names for names in (os.environ.get("WSLENV"), "PYTHONUTF8") if names]
    return {**os.environ, "PYTHONUTF8": "1", "WSLENV": ":".join(crossing)}


def windows_path(place: Path) -> str:
    """A path as Windows writes it."""
    if not in_wsl():
        return str(place)
    try:
        done = subprocess.run(
            ["wslpath", "-a", "-w", "--", str(place)],
            capture_output=True,
            encoding="utf-8",
            errors="surrogateescape",
            stdin=subprocess.DEVNULL,
            timeout=30,
            check=False,
        )
    except (OSError, subprocess.TimeoutExpired) as error:
        raise EngineError(f"{place} has no path for Windows: {error}") from None
    if done.returncode or not done.stdout.strip():
        raise EngineError(f"{place} has no path for Windows")
    return done.stdout.rstrip("\n")


def windows_drives() -> list[Path]:
    """The folder of the Windows drive that has the programs, as WSL sees it."""
    uv = shutil.which("uv.exe")
    return [Path(*Path(uv).parts[:3])] if uv else []


def end_programs(programs: Mapping[str, str]) -> None:
    """End programs by process id. The name must fit too, for Windows gives ids to others again."""
    for pid, name in programs.items():
        command = ["taskkill.exe", "/F", "/PID", pid, "/FI", f"IMAGENAME eq {name}"]
        with suppress(OSError, subprocess.TimeoutExpired):
            subprocess.run(
                command,
                capture_output=True,
                stdin=subprocess.DEVNULL,
                timeout=30,
                check=False,
            )
