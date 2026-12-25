"""Files: which class opens which ending."""

from __future__ import annotations

import os
from pathlib import Path

from officeduo.errors import OfficeError
from officeduo.formats.contract import Format
from officeduo.formats.docx import Docx
from officeduo.formats.odf import Odp, Ods, Odt
from officeduo.formats.pptx import Pptx
from officeduo.formats.xlsx import Xlsx
from officeduo.registry import Registry

FORMATS: Registry[type[Format]] = Registry("format", "officeduo.formats")


def register(format_class: type[Format]) -> type[Format]:
    """Add a file class for its endings. Also a decorator."""
    lacks = [word for word in ("endings", "kind") if not hasattr(format_class, word)]
    if lacks:
        raise OfficeError(f"the format {format_class.__name__} does not say its {lacks[0]}")
    for ending in format_class.endings:
        FORMATS.register(ending, format_class)
    return format_class


for _built_in in (Docx, Xlsx, Pptx, Odt, Ods, Odp):
    register(_built_in)


def class_for(path: str | os.PathLike[str]) -> type[Format]:
    """The class for the ending of a path. Raise OfficeError when there is none."""
    ending = Path(path).suffix.lower()
    if ending not in list(FORMATS):
        raise OfficeError(
            f"{Path(path).name} cannot be read as a file; that works for {', '.join(FORMATS)}. "
            "A program may open it: officeduo convert makes another format"
        )
    return FORMATS[ending]
