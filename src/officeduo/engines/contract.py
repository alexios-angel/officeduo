"""What a program must offer to be an engine."""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Mapping
from pathlib import Path
from typing import Any, ClassVar, Protocol


class Session(Protocol):
    """A program that is running, and the documents that are open in it."""

    def open(self, path: Path) -> int:
        """Open a document and give its number. Raise EngineError when that fails."""

    def new(self, kind: str) -> int:
        """Make an empty document and give its number."""

    def ask(self, operation: str, document: int, **arguments: Any) -> Any:
        """Do one row of the table of operations. The answer is made of what JSON knows.

        Raise EngineError with a reason when that fails or takes too long.
        """

    def stop(self) -> None:
        """Close everything without saving, and end the program. Safe to call twice."""


class Engine(ABC):
    """A program that can open documents."""

    name: ClassVar[str]
    """The word for settings and arguments: "libreoffice"."""
    title: ClassVar[str]
    """The name for people: "LibreOffice"."""
    opens: ClassVar[Mapping[str, str]]
    """The kind of document for each ending that it can open: {".docx": "text"}."""
    makes: ClassVar[Mapping[str, frozenset[str]]]
    """The endings that it can save each kind with."""
    owns: ClassVar[frozenset[str]]
    """The endings of its own formats. For these it is asked before other programs."""

    @abstractmethod
    def missing(self) -> str | None:
        """Why it cannot be used here, in one line, or None. This is quick and starts no program."""

    @abstractmethod
    def start(self, *, author: str, limit: float) -> Session:
        """Start the program without a window.

        `author` is the label for what it signs, `limit` the seconds to wait for each answer. Raise
        EngineError when it does not start.
        """
