"""The table of what a document that is open in a program can do.

A class is a group of rows for one kind of document. Each public method written in it is a row: its
name, its arguments and their defaults, what comes back, and a sentence. The helper of each engine
has a function with the same name and arguments, and `check` compares them.
"""

from __future__ import annotations

import ast
import inspect
from collections.abc import Iterator, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any, ClassVar, Protocol

from officeduo.errors import OfficeError
from officeduo.formats.xml import fit
from officeduo.registry import Registry

HELPER = Path(__file__).parent.parent / "helper"


class Asker(Protocol):
    """What a session offers to the operations."""

    def ask(self, operation: str, document: int, **arguments: Any) -> Any:
        """Do one row. Raise EngineError with the reason when that fails."""


@dataclass
class Opened:
    """A document that is open in a program."""

    session: Asker
    number: int
    path: Path | None
    """Where it came from, or was saved last. None for a new one."""
    makes: frozenset[str]
    """The endings that the program can save it with."""
    author: str
    """The label for its comments."""
    holds: Path | None = None
    """The file that the program itself keeps open."""

    def __post_init__(self) -> None:
        """At first that is the file that it came from."""
        self.holds = self.path


class Operations:
    """A group of rows. A document has those for every kind and those for its own."""

    kind: ClassVar[str | None] = None
    """The kind of document that has these rows; None: every kind."""
    helpers: ClassVar[Mapping[str, Path]] = {}
    """For each engine, the file with the functions."""

    def __init__(self, opened: Opened) -> None:
        """Made by a session, not by you."""
        self._opened = opened

    @property
    def path(self) -> Path | None:
        """Where the document came from, or was saved last. None for a new one."""
        return self._opened.path

    def ask(self, operation: str, **arguments: Any) -> Any:
        """Have the program do a row, and give its answer. A path must be a `Path`."""
        for words in arguments.values():
            if isinstance(words, str):
                fit(words)
        return self._opened.session.ask(operation, self._opened.number, **arguments)


TABLES: Registry[type[Operations]] = Registry("group of operations", "officeduo.operations")


def register(table: type[Operations]) -> type[Operations]:
    """Add a group of rows. Also a decorator. A name that another group has is an OfficeError."""
    for other in TABLES.values():
        taken = rows(table).keys() & rows(other).keys()
        if taken and other.__name__ != table.__name__:
            raise OfficeError(f"{other.__name__} has {', '.join(sorted(taken))} already")
    TABLES.register(table.__name__, table)
    return table


def tables(kind: str) -> list[type[Operations]]:
    """The groups that a document of this kind has, its own first."""
    groups = TABLES.values()
    return [t for t in groups if t.kind == kind] + [t for t in groups if t.kind is None]


def document_class(kind: str) -> type[Operations]:
    """One class with all rows for a kind of document."""
    return type(f"Live{kind.title()}", tuple(tables(kind)) or (Operations,), {"kind": kind})


def rows(table: type[Operations]) -> dict[str, inspect.Signature]:
    """The rows of one group: their names and arguments."""
    found = {}
    for name, method in vars(table).items():
        function = method.fget if isinstance(method, property) else method
        if inspect.isfunction(function) and not name.startswith("_"):
            whole = inspect.signature(function)
            found[name] = whole.replace(parameters=list(whole.parameters.values())[1:])
    return found


def check(table: type[Operations]) -> list[str]:
    """What differs between a group and the functions of each engine; empty when all is well.

    The files of the helpers are read, not run: they need LibreOffice's Python, or Windows.
    """
    wrong = []
    for engine, path in table.helpers.items():
        has, wants = _functions(path), {n: _arguments(s) for n, s in rows(table).items()}
        for name in dict.fromkeys([*wants, *has]):
            if name not in has:
                wrong.append(f"{engine}: {path.name} has no function {name}")
            elif name not in wants:
                wrong.append(f"{engine}: {path.name} has {name}, which {table.__name__} has not")
            elif has[name] != wants[name]:
                wrong.append(
                    f"{engine}: {name} takes {has[name]}, and the table says {wants[name]}"
                )
    return wrong


def _arguments(signature: inspect.Signature) -> dict[str, Any]:
    empty = inspect.Parameter.empty
    given = signature.parameters.values()
    return {p.name: "needed" if p.default is empty else p.default for p in given}


def _functions(path: Path) -> dict[str, dict[str, Any]]:
    """The public functions of a helper's file, with their arguments behind the document."""
    try:
        tree = ast.parse(path.read_text("utf-8"))
    except (OSError, SyntaxError) as error:
        raise OfficeError(f"{path} cannot be read: {error}") from None
    return {
        node.name: dict(_parameters(node.args))
        for node in tree.body
        if isinstance(node, ast.FunctionDef) and not node.name.startswith("_")
    }


def _parameters(given: ast.arguments) -> Iterator[tuple[str, Any]]:
    names = [argument.arg for argument in given.args]
    without: list[ast.expr | None] = [None] * (len(names) - len(given.defaults))
    pairs = [*zip(names, [*without, *given.defaults], strict=True)][1:]
    pairs += zip([argument.arg for argument in given.kwonlyargs], given.kw_defaults, strict=True)
    for name, default in pairs:
        yield name, "needed" if default is None else ast.literal_eval(default)
