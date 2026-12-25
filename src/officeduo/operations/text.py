"""What a text document can do in a program."""

from __future__ import annotations

import os
from collections.abc import Generator
from contextlib import contextmanager
from pathlib import Path
from typing import ClassVar

from officeduo.formats.abilities import Change
from officeduo.formats.files import refuse_no_file
from officeduo.operations.table import HELPER, Operations


class _Tracking(Operations):
    """The same words as in a file. This is made of a row, and is none itself."""

    @contextmanager
    def tracking(self) -> Generator[None]:
        """Have the program mark what is changed inside this block.

        LibreOffice signs the changes with the author of the session, Word with its own user name.
        """
        before = self.ask("track_changes", on=True)
        try:
            yield
        finally:
            self.ask("track_changes", on=before)


class TextOperations(_Tracking):
    """The rows for text documents."""

    kind: ClassVar = "text"
    helpers: ClassVar = {
        "libreoffice": HELPER / "libreoffice" / "text.py",
        "msoffice": HELPER / "msoffice" / "text.py",
    }

    @property
    def text(self) -> str:
        """The words of the main text that show, a line for each paragraph."""
        return self.ask("text")

    def add_paragraph(self, text: str, style: str = "") -> None:
        """Add a paragraph at the end, in a style that the document has."""
        self.ask("add_paragraph", text=text, style=style)

    def track_changes(self, on: bool) -> bool:
        """Begin or stop to mark every change; gives whether that was on before."""
        return self.ask("track_changes", on=on)

    @property
    def changes(self) -> list[Change]:
        """The tracked changes. The place of each is its page."""
        return [Change(**facts) for facts in self.ask("changes")]

    def accept_changes(self) -> None:
        """Make every tracked change final."""
        self.ask("accept_changes")

    def reject_changes(self) -> None:
        """Take every tracked change back."""
        self.ask("reject_changes")

    def mark_changes(self, since: str | os.PathLike[str]) -> int:
        """Mark what differs from an earlier version as tracked changes; gives how many."""
        earlier = Path(since).absolute()
        refuse_no_file(earlier)
        return self.ask("mark_changes", since=earlier)
