"""Writing a file whole, and leaving alone what somebody else is working on."""

from __future__ import annotations

import os
import tempfile
from collections.abc import Callable
from contextlib import suppress
from pathlib import Path
from typing import BinaryIO

from officeduo.errors import OfficeError


def locks(path: Path) -> list[Path]:
    """The files beside this one that say that it is open in a program.

    LibreOffice writes `.~lock.report.docx#`. Office writes `~$report.docx`, without the first
    one or two letters when the name is long.
    """
    names = [f".~lock.{path.name}#", *(f"~${path.name[cut:]}" for cut in range(3))]
    return [path.with_name(name) for name in names if path.with_name(name).exists()]


def refuse_locked(path: Path) -> None:
    """Raise OfficeError when a program has this file open."""
    found = locks(path)
    if found:
        raise OfficeError(
            f"{path.name} is open in a program ({found[0].name} is beside it); close it there, "
            "or save under another name"
        )


def make_folder(path: Path) -> None:
    """Make a folder, and those above it."""
    try:
        path.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise OfficeError(f"{path} cannot be a folder: {error.strerror or error}") from None


def refuse_no_file(path: Path) -> None:
    """Raise OfficeError when this is no file: nothing, a folder, or a pipe, which never ends."""
    if path.is_dir():
        raise OfficeError(f"{path} is a folder, not a file")
    if not path.is_file():
        what = "is not a file that can be read" if path.exists() else "is not there"
        raise OfficeError(f"{path} {what}")


def write_whole(path: Path, write: Callable[[BinaryIO], object]) -> Path:
    """Have `write` fill a file beside `path`, then move it there: the file is whole or as it was.

    A link stays a link, and the mode of a file that was there stays.
    """

    def fill(made: Path) -> None:
        with made.open("wb") as file:
            write(file)

    refuse_unwritable(path)
    return replace_whole(path, fill)


def replace_whole(path: Path, fill: Callable[[Path], object]) -> Path:
    """Have `fill` write a new file beside `path`, then move it there, unless `fill` raises."""
    try:
        _write_beside(path.resolve(), path.suffix, fill)
    except OSError as error:
        raise OfficeError(f"{path} cannot be written: {error.strerror or error}") from None
    return path


def refuse_unwritable(path: Path, *, ours: bool = False) -> None:
    """Raise OfficeError when nothing should be written to this place.

    With `ours`, the program that has the file open is the one that writes.
    """
    target = path.resolve()
    if not ours:
        refuse_locked(target)
    if not target.parent.is_dir():
        raise OfficeError(f"there is no folder {target.parent}")
    if not os.access(target.parent, os.W_OK):
        raise OfficeError(f"nothing can be written in the folder {target.parent}")
    if target.exists():
        refuse_no_file(target)
        if not os.access(target, os.W_OK):  # moving a file over it would work all the same
            raise OfficeError(f"{target} is read-only")


def _write_beside(target: Path, ending: str, fill: Callable[[Path], object]) -> None:
    """`ending` is that of the name that was asked for: a link can have another one."""
    mode = target.stat().st_mode & 0o777 if target.exists() else None
    handle, name = tempfile.mkstemp(dir=target.parent, prefix=".officeduo-", suffix=ending)
    os.close(handle)
    made = Path(name)
    try:
        fill(made)
        made.chmod(_new_mode() if mode is None else mode)
        made.replace(target)
    except BaseException:
        with suppress(OSError):  # the first error says more
            made.unlink()
        raise


def _new_mode() -> int:
    """The mode that a new file gets: mkstemp gives a stricter one."""
    mask = os.umask(0)
    os.umask(mask)
    return 0o666 & ~mask


ZIP, OLE = b"PK\x03\x04", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_OLD = {".doc", ".dot", ".xls", ".xlt", ".ppt", ".pps", ".pot"}
_ZIPPED = tuple([".do", ".xls", ".xlt", ".pp", ".pot", ".od", ".ot"])


def refuse_disguised(path: Path) -> None:
    """Raise OfficeError when the first bytes are not what the ending of the file promises."""
    ending = path.suffix.lower()
    with path.open("rb") as file:
        start = file.read(8)
    if ending == ".pdf" and not start.startswith(b"%PDF"):
        raise OfficeError(f"{path.name} is not a file of the kind that its ending says")
    if ending in _OLD:
        if not start.startswith((OLE, ZIP)):
            raise OfficeError(f"{path.name} is not a file of the kind that its ending says")
    elif ending.startswith(_ZIPPED):
        if start == OLE:
            raise OfficeError(
                f"{path.name} is locked with a password or in an old format; "
                "save it again without either"
            )
        if not start.startswith(ZIP):
            raise OfficeError(f"{path.name} is not a file of the kind that its ending says")
