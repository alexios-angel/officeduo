"""What a presentation can do in a program."""

from __future__ import annotations

import re
from typing import ClassVar

from officeduo.errors import OfficeError
from officeduo.formats.abilities import Slide
from officeduo.operations.table import HELPER, Operations


class PresentationOperations(Operations):
    """The rows for presentations."""

    kind: ClassVar = "presentation"
    helpers: ClassVar = {
        "libreoffice": HELPER / "libreoffice" / "slides.py",
        "msoffice": HELPER / "msoffice" / "slides.py",
    }

    @property
    def slides(self) -> list[Slide]:
        """The slides in order."""
        return [Slide(**facts) for facts in self.ask("slides")]

    def add_slide(self, title: str, text: str = "") -> int:
        """Add a slide with a title and a text at the end; gives its number."""
        return self.ask("add_slide", title=title, text=text)

    def set_notes(self, slide: int, text: str) -> None:
        """Give a slide, counted from 1, other speaker's notes."""
        self.ask("set_notes", slide=slide, text=text)

    def _place(self, at: str) -> int:
        match = re.fullmatch(r"(?:slide )?(\d+)", at)
        if match is None:
            raise OfficeError(f"{at!r} is not a slide like 'slide 3'")
        return int(match[1])
