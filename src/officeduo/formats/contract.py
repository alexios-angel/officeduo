"""What every format does. A new one writes three methods; the rest follows from them."""

from __future__ import annotations

import os
import re
from abc import ABC, abstractmethod
from collections.abc import Callable, Iterator, Sequence
from pathlib import Path
from typing import BinaryIO, ClassVar, NamedTuple, Protocol

from officeduo.errors import OfficeError, told
from officeduo.formats.files import refuse_disguised, refuse_no_file, write_whole
from officeduo.formats.xml import fit

What = str | re.Pattern[str]
"""What to look for: words that mean themselves, or a compiled regular expression."""
New = str | Callable[[re.Match[str]], str]
"""What to put there: words, or a function of the match."""


class Span(NamedTuple):
    """New words for some of a piece's text."""

    start: int
    end: int
    new: str


class Piece(Protocol):
    """Text that is searched as one: a paragraph, a cell."""

    @property
    def where(self) -> str:
        """The place, in words: "paragraph 12", "Data!B2", "slide 3"."""

    @property
    def text(self) -> str:
        """The words that show."""

    def write(self, spans: Sequence[Span]) -> int:
        """Put the new words in. The spans are in order and do not overlap.

        Give how many were put in: none when this is no text that can be changed, such as a number,
        a formula's result, or the number of the page.
        """


class Found(NamedTuple):
    """One match: its place, and the `re.Match`, whose `string` is the whole piece."""

    where: str
    match: re.Match[str]


class Format(ABC):
    """A file of one kind, read whole when it is opened and written whole when it is saved."""

    endings: ClassVar[tuple[str, ...]]
    """The endings that it opens, in small letters: (".docx", ".docm")."""
    kind: ClassVar[str]
    """"text", "spreadsheet", "presentation", or a new one."""

    left_alone = 0
    """In how many pieces the last `replace` left a place alone, because it is worked out."""

    def __init__(self, path: str | os.PathLike[str]) -> None:
        """Read the file. Raise OfficeError when it cannot be used."""
        self.path = Path(path)
        refuse_no_file(self.path)
        try:
            refuse_disguised(self.path)
            with self.path.open("rb") as file:
                self.load(file)
        except OSError as error:
            raise OfficeError(f"{self.path} cannot be read: {error.strerror or error}") from None
        except OfficeError as error:
            name = self.path.name
            raise type(error)(f"{error}" if name in f"{error}" else f"{name}: {error}") from None
        except Exception as error:  # a file can be broken in ways that no format thought of
            what = f"{type(self).__name__} cannot read {self.path.name}"
            raise OfficeError(f"{what}: {told(error)}") from error

    @abstractmethod
    def load(self, file: BinaryIO) -> None:
        """Take in the file. Raise OfficeError when it is not one of this kind."""

    @abstractmethod
    def dump(self, file: BinaryIO) -> None:
        """Give out the file. What was not changed comes out byte for byte as it came in."""

    @abstractmethod
    def pieces(self) -> Iterator[Piece]:
        """Give every piece of text, in reading order."""

    @property
    def text(self) -> str:
        """All the words that show, a line for each piece."""
        return "\n".join(piece.text for piece in self.pieces())

    def search(self, what: What) -> list[Found]:
        """Every place that has these words, or matches this compiled pattern."""
        pattern = compiled(what)
        return [
            Found(piece.where, match)
            for piece in self.pieces()
            for match in pattern.finditer(piece.text)
        ]

    def replace(self, what: What, new: New) -> int:
        """Put new words in place of the old ones, in their look; gives how many places changed.

        Only words are changed: in a spreadsheet, numbers, dates, truth values and the results of
        formulas stay. `write` changes these.

        `left_alone` says how many cells or paragraphs had such places. Page numbers stay too.

        With a compiled pattern, `new` may use its groups as in `re.sub`: r"\\1".
        """
        pattern, count = compiled(what), 0
        self.left_alone, places = 0, []
        for piece in self.pieces():
            spans = [
                Span(*match.span(), words)
                for match in pattern.finditer(piece.text)
                if (words := _new_words(match, what, new)) != match.group()
            ]
            if spans:
                places.append((piece, spans))
        for piece, spans in places:  # the first change takes the results of formulas away
            done = piece.write(spans)
            count += done
            self.left_alone += done < len(spans)
        return count

    def save(self, path: str | os.PathLike[str] | None = None) -> Path:
        """Write the file where it came from, or at `path`. It is there whole or not at all."""
        target = self.path if path is None else Path(path)
        if target.suffix.lower() not in self.endings:
            raise OfficeError(
                f"a file can only be saved as what it is ({', '.join(self.endings)}), not "
                f"as {target.suffix or 'a name without an ending'}; "
                "officeduo.convert makes other formats"
            )
        return write_whole(target, self.dump)


def compiled(what: What) -> re.Pattern[str]:
    """What to look for, as a pattern."""
    if not isinstance(what, str):
        return what
    if not what:
        raise OfficeError("there are no words to look for")
    return re.compile(re.escape(what))


def _new_words(match: re.Match[str], what: What, new: New) -> str:
    if not isinstance(new, str):
        return fit(new(match))
    if isinstance(what, str):
        return fit(new)
    try:
        return fit(match.expand(new))
    except (re.error, IndexError) as error:
        raise OfficeError(f"the new words {new!r} do not fit the pattern: {error}") from None
