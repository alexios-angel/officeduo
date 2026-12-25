"""What a format may do besides, a small class for each ability, and the facts that they give."""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Callable, Iterator, MutableMapping, Sequence
from contextlib import AbstractContextManager
from dataclasses import dataclass, field
from datetime import UTC, datetime
from typing import Any

from lxml import etree

from officeduo import settings
from officeduo.errors import OfficeError
from officeduo.formats.contract import Found
from officeduo.formats.xml import fit

Value = str | int | float | bool | None
"""What a cell can hold."""


def now() -> str:
    """The time that goes on a comment or a tracked change: always the real one."""
    return datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def signed(author: str) -> str:
    """The label for a comment or a tracked change: the one given, else the setting."""
    return fit(author or settings.load().author)


@dataclass
class _Remark:
    """What there is to say about a comment."""

    where: str
    text: str
    author: str = ""
    date: str = ""
    anchor: str = ""
    """The words that it is on."""
    resolved: bool = False


@dataclass
class Comment(_Remark):
    """A comment, as plain facts."""

    replies: list[Comment] = field(default_factory=list)


@dataclass(eq=False)
class FileComment(_Remark, ABC):
    """A comment in a file. It can be changed, and `save` writes that."""

    replies: list[FileComment] = field(default_factory=list)

    @abstractmethod
    def reword(self, text: str) -> None:
        """Give it other words. Its author, date and place stay."""

    @abstractmethod
    def remove(self) -> None:
        """Take it out, with its replies."""

    @abstractmethod
    def reply(self, text: str, author: str = "") -> None:
        """Answer it. Raise OfficeError for an old kind of comment that has no answers."""

    @abstractmethod
    def resolve(self, done: bool = True) -> None:
        """Mark it as resolved, or as open again. Raise OfficeError when its kind cannot."""


class Comments(ABC):
    """Comments that can be read, added and removed."""

    @property
    @abstractmethod
    def comments(self) -> list[FileComment]:
        """The comments in reading order. An answer is in the `replies` of its comment."""

    @abstractmethod
    def add_comment(self, text: str, *, at: str | Found, author: str = "") -> None:
        """Comment on some words, a cell ("Data!B2"), a slide ("slide 3"), or what `search` found.

        The author is only a label. The time is the real one. Raise OfficeError when there is no
        such place.
        """

    def remove_comments(self, *, author: str | None = None) -> int:
        """Remove all comments, or those with this author; gives how many, answers included."""
        gone = 0
        for comment in reversed(self.comments):  # the places behind one may move up
            if author in (None, comment.author):
                gone += 1 + len(comment.replies)
                comment.remove()
            else:
                answers = [reply for reply in comment.replies if reply.author == author]
                gone += len(answers)
                for reply in reversed(answers):
                    reply.remove()
        return gone


@dataclass
class Change:
    """A tracked change: "inserted", "deleted", "moved from", "moved to" or "formatted"."""

    where: str
    kind: str
    text: str
    author: str = ""
    date: str = ""


class Changes(ABC):
    """Tracked changes."""

    @property
    @abstractmethod
    def changes(self) -> list[Change]:
        """The tracked changes in reading order."""

    @abstractmethod
    def tracking(self, author: str = "") -> AbstractContextManager[None]:
        """Show what is changed inside this block as tracked changes.

        The author is only a label. The time is the real one. After an error inside the block the
        document is as it was before it.
        """


@dataclass
class Paragraph:
    """A paragraph: its place, words, style, and level (1 for a main heading, 0 for no heading)."""

    where: str
    text: str
    style: str = ""
    level: int = 0


@dataclass
class Table:
    """A table: its place, and the words of its cells, row by row."""

    where: str
    rows: list[list[str]]


class Outline(ABC):
    """The structure of a text document."""

    @property
    @abstractmethod
    def paragraphs(self) -> list[Paragraph]:
        """The paragraphs of the main text, those in tables included."""

    @property
    @abstractmethod
    def tables(self) -> list[Table]:
        """The tables of the main text."""

    @property
    def headings(self) -> list[Paragraph]:
        """The paragraphs that are headings."""
        return [paragraph for paragraph in self.paragraphs if paragraph.level]


class Picture(ABC):
    """A picture in a file."""

    where: str
    name: str
    part: str
    """The part of the package that holds it, or the address of a linked one."""

    @property
    @abstractmethod
    def alt(self) -> str:
        """The words that a screen reader says instead of the picture. They can be set."""

    @alt.setter
    @abstractmethod
    def alt(self, words: str) -> None: ...


class Pictures(ABC):
    """Pictures and their alternative text."""

    @property
    @abstractmethod
    def pictures(self) -> list[Picture]:
        """The pictures in reading order."""


class Cells(ABC):
    """The cells of a spreadsheet."""

    @property
    @abstractmethod
    def sheet_names(self) -> list[str]:
        """The names of the sheets, in order."""

    @abstractmethod
    def read(self, at: str) -> list[list[Value]]:
        """What the cells hold, row by row: a sheet ("Data"), a range ("Data!A1:C9") or a cell.

        A formula gives the result that was saved with it. A whole sheet is read up to its last
        used row and column.
        """

    @abstractmethod
    def formulas(self, at: str) -> list[list[str]]:
        """The formulas of the cells, row by row; an empty text where there is none."""

    @abstractmethod
    def write(self, at: str, rows: Sequence[Sequence[Value]]) -> None:
        """Fill cells, from the cell `at` to the right and down. The look of a cell stays.

        Text that starts with "=" is a formula. None empties a cell. Results are worked out when a
        program opens the file.
        """

    @property
    def waiting(self) -> int:
        """How many formulas have no result, after a change, until a program opens the file."""
        return 0


@dataclass
class Slide:
    """A slide: its number from 1, title, the words of its shapes, and the speaker's notes."""

    number: int
    title: str
    texts: list[str]
    notes: str = ""


class Slides(ABC):
    """The slides of a presentation."""

    @property
    @abstractmethod
    def slides(self) -> list[Slide]:
        """The slides in order."""

    @abstractmethod
    def set_notes(self, slide: int, text: str) -> None:
        """Give a slide, counted from 1, other speaker's notes."""


class Properties(ABC):
    """Title, author and the other things that a file says about itself."""

    @property
    @abstractmethod
    def properties(self) -> MutableMapping[str, str]:
        """The properties by name: title, author, subject, ... They can be set and deleted."""


class PropertyView(MutableMapping[str, str]):
    """A dict over the elements that hold the properties. A format says where these are."""

    def __init__(
        self,
        names: dict[str, str],
        root: etree._Element | None,
        new_root: Callable[[], etree._Element],
    ) -> None:
        """`names` gives the tag for each property; the elements are children of `root`.

        A file without any has no root. Only when something is set, `new_root` makes one.
        """
        self._names, self._root, self._new_root = names, root, new_root

    def _found(self, name: str) -> etree._Element | None:
        if name not in self._names:
            known = ", ".join(self._names)
            raise OfficeError(f"there is no property {name!r}; the properties are {known}")
        return None if self._root is None else self._root.find(self._names[name])

    def __getitem__(self, name: str) -> str:
        """Give the text of a property. KeyError when the file does not have it."""
        element = self._found(name)
        if element is None:
            raise KeyError(name)
        return element.text or ""

    def __setitem__(self, name: str, value: str) -> None:
        """Set a property."""
        element, value = self._found(name), fit(value)
        if self._root is None:
            self._root = self._new_root()
        if element is None:
            element = etree.SubElement(self._root, self._names[name])
            self.made(name, element)
        element.text = value

    def __delitem__(self, name: str) -> None:
        """Take a property out."""
        element = self._found(name)
        if element is None or self._root is None:
            raise KeyError(name)
        self._root.remove(element)

    def __iter__(self) -> Iterator[str]:
        """Give the names that this file has."""
        return (name for name in self._names if self._found(name) is not None)

    def __len__(self) -> int:
        """Count the properties that this file has."""
        return sum(1 for _ in self)

    def made(self, name: str, element: etree._Element) -> None:
        """Finish a new element, where a format wants more than its text."""


class Xml(ABC):
    """The XML itself, for what has no word of its own here."""

    @property
    @abstractmethod
    def parts(self) -> list[str]:
        """The names of the files inside the document."""

    @abstractmethod
    def xml(self, part: str) -> etree._Element:
        """The XML of a part. Changes to it are saved."""

    @abstractmethod
    def xpath(self, path: str, part: str | None = None, **variables: Any) -> list[Any]:
        """What an XPath finds in one part, or in those with the text, the sheets or the slides."""
