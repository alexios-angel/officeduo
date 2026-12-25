"""One Python API for Microsoft Office and LibreOffice documents, as files and in the programs."""

from __future__ import annotations

import os
from collections.abc import Generator
from contextlib import contextmanager
from importlib.metadata import version
from pathlib import Path
from typing import Any

from officeduo.engines.office import Office
from officeduo.errors import (
    EngineError,
    OfficeError,
    PluginWarning,
    SignatureWarning,
    UnsafeFile,
)
from officeduo.formats import class_for
from officeduo.formats.compare import Difference
from officeduo.formats.compare import compare as _compare
from officeduo.formats.contract import Format
from officeduo.formats.docx import Docx
from officeduo.formats.odf import Odp, Ods, Odt
from officeduo.formats.pptx import Pptx
from officeduo.formats.xlsx import Xlsx

__all__ = [
    "Docx",
    "EngineError",
    "Odp",
    "Ods",
    "Odt",
    "OfficeError",
    "PluginWarning",
    "Pptx",
    "SignatureWarning",
    "UnsafeFile",
    "Xlsx",
    "__version__",
    "compare",
    "convert",
    "images",
    "live",
    "open",
    "session",
]
__version__ = version("officeduo")

AnyPath = str | os.PathLike[str]


def open(path: AnyPath) -> Format:
    """Read a file, without any program. What comes back is the class for its ending: `Docx`, ..."""
    return class_for(path)(path)


@contextmanager
def live(path: AnyPath, engine: str | None = None) -> Generator[Any]:
    """Open a document in Word, Excel, PowerPoint or LibreOffice, for the length of a `with` block.

    What it can do is in `officeduo.operations`. It is closed without saving: call `save` first.
    `engine` is "msoffice" or "libreoffice"; without it, the program that owns the format is used.
    """
    with session(engine) as office:
        yield office.open(path)


def session(engine: str | None = None) -> Office:
    """Programs for more than one document. In a `with` block, they end with it."""
    return Office(engine)


def convert(source: AnyPath, target: AnyPath, engine: str | None = None) -> Path:
    """Make another format of a file, such as a PDF; the ending of `target` says which."""
    with session(engine) as office:
        return office.convert(source, target)


def images(
    source: AnyPath, folder: AnyPath, width: int = 1600, engine: str | None = None
) -> list[Path]:
    """Draw each page or slide of a file as a PNG file, `width` dots wide; gives the files."""
    with session(engine) as office:
        return office.images(source, folder, width)


def compare(first: AnyPath, second: AnyPath) -> list[Difference]:
    """What differs between two files of one kind: words, formulas, comments and so on."""
    return _compare(open(first), open(second))
