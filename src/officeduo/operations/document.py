"""What every document can do in a program."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, ClassVar

from officeduo.errors import EngineError, OfficeError
from officeduo.formats.abilities import Comment, signed
from officeduo.formats.files import refuse_unwritable, replace_whole
from officeduo.formats.package import refuse_broken
from officeduo.operations.table import HELPER, Operations

COPIES = frozenset((".pdf", ".csv", ".txt"))
"""Endings that lose much. The document that is open does not become such a file."""


class DocumentOperations(Operations):
    """The rows for every kind."""

    helpers: ClassVar = {
        "libreoffice": HELPER / "libreoffice" / "document.py",
        "msoffice": HELPER / "msoffice" / "document.py",
    }

    def save(self, path: str | os.PathLike[str] | None = None) -> Path:
        """Save the document where it came from, or at `path`, whose ending decides the format.

        After that, the document is the file at `path`, except for .pdf, .csv (the first sheet) and
        .txt, which are copies.

        The program writes a new file beside `path`. Only when all of that can be read does it take
        the place of the one at `path`; else that stays, and an EngineError says so.
        """
        opened = self._opened
        target = opened.path if path is None else Path(path).absolute()
        if target is None:
            raise OfficeError("this document is new; say where to save it")
        ending = target.suffix.lower()
        if target != opened.path and ending not in opened.makes:
            known = ", ".join(sorted(opened.makes))
            raise OfficeError(f"a {self.kind} document cannot become {target.name}, but {known}")
        ours = target == opened.holds
        if ours:
            try:
                self.ask("save")  # the program refuses when it could only read the file
            except EngineError as error:
                raise EngineError(f"{target.name}: {error}") from None
        refuse_unwritable(target, ours=ours)
        replace_whole(target, self._write)
        if ending not in COPIES:
            opened.path = target
        return target

    def _write(self, made: Path) -> None:
        """Have the program write a new file, and read it."""
        if self.ask("save", path=made):
            self._opened.holds = None
        try:
            refuse_broken(made)
        except OfficeError as error:
            said = str(error).replace(made.name, "it")
            raise EngineError(
                f"the program wrote a file that is broken ({said}), so it was thrown away; what "
                "was there before is as it was"
            ) from None

    def close(self) -> None:
        """Close the document without saving it."""
        self.ask("close")

    @property
    def counts(self) -> dict[str, int]:
        """How big the document is: pages, words, paragraphs; or sheets and charts; or slides."""
        return self.ask("counts")

    def replace(self, what: str, new: str) -> int:
        """Put new words in place of the old ones, in their look; gives how many places changed.

        In a spreadsheet, only cells that hold text are changed.
        """
        if not what:
            raise OfficeError("there are no words to look for")
        return self.ask("replace", what=what, new=new)

    @property
    def comments(self) -> list[Comment]:
        """The comments. In a text document, the place of each is its page."""
        return [_comment(facts) for facts in self.ask("comments")]

    def add_comment(self, text: str, *, at: str, author: str = "") -> None:
        """Comment on some words, a cell ("Data!B2") or a slide ("slide 3")."""
        if not text.strip():
            raise OfficeError("a comment needs some words")
        author = author or self._opened.author or signed("")
        self.ask("add_comment", text=text, at=self._place(at), author=author)

    def _place(self, at: str) -> Any:
        """A place as the helpers want it. The groups for other kinds say how."""
        return at


def _comment(facts: dict[str, Any]) -> Comment:
    replies = [_comment(reply) for reply in facts.pop("replies", ())]
    return Comment(**facts, replies=replies)
