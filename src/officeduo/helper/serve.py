"""The conversation with the caller: each request and each answer is one line of JSON.

{"number": 1, "do": "load", "with": {"path": ...}}   read a file of functions
{"number": 2, "do": "open", "with": {"path": ...}}   open a document; the answer is its number
{"number": 3, "do": "new", "with": {"kind": "text"}} make one
{"number": 4, "do": "read", "document": 1, "with": {"at": ...}}   call a function that was loaded

An answer has the number of its question, `result` or `error`, and the `pids` of programs that the
caller must end when nothing answers any more. A line with a `note` has only these.
"""

from __future__ import annotations

import importlib.util
import json
import os
import queue
import signal
import subprocess
import sys
import threading
import traceback
from collections.abc import Callable, Iterable, Iterator, Sequence
from contextlib import suppress
from pathlib import Path
from typing import Any, NamedTuple

PATIENCE = 30.0  # seconds that the end may take after the caller has gone, with a last call


class Problem(Exception):
    """Something that the caller can put right. Its words go back as they are."""


class Office:
    """A program and the documents that are open in it. The base for both engines."""

    title = ""

    def __init__(self) -> None:
        """No document is open yet."""
        self.documents: dict[int, Any] = {}
        self.pids: dict[str, str] = {}
        """Programs that are no children of the helper, by process id, with the names of their
        files. The caller ends these when nothing answers."""
        self.tell: Callable[[], None] = lambda: None
        """Tells the caller the `pids` at once, before the answer. `serve` sets it."""
        self._count = 0

    def keep(self, document: Any) -> int:
        """Give a document its number."""
        self._count += 1
        self.documents[self._count] = document
        return self._count

    def document(self, number: int) -> Any:
        """An open document by its number."""
        if number not in self.documents:
            raise Problem("this document is closed")
        return self.documents[number]

    def forget(self, document: Any) -> None:
        """Say that a document is closed."""
        self.documents = {n: kept for n, kept in self.documents.items() if kept is not document}

    def open(self, path: str) -> Any:
        """Open a document."""
        raise NotImplementedError

    def new(self, kind: str) -> Any:
        """Make an empty document."""
        raise NotImplementedError

    def stop(self) -> None:
        """Close what is open without saving, and end the program."""
        raise NotImplementedError

    def refresh(self) -> None:
        """Bring `pids` up to date. This is called before each answer."""

    def give_up(self) -> None:
        """End everything by force. Another thread calls this while a call hangs."""
        end_group()

    def reason(self, error: BaseException) -> str:
        """What went wrong, in words."""
        return str(error)


class Target(NamedTuple):
    """What a function gets first: the program, and the document that it is about."""

    office: Any
    document: Any


def serve(start: Callable[[], Office]) -> None:
    """Start the program, answer until the caller goes, then end the program."""
    # The answers have standard output for themselves: what a library prints goes to standard error.
    wire = os.fdopen(os.dup(1), "w", encoding="utf-8", newline="\n")
    os.dup2(2, 1)

    def send(pids: dict[str, str], answer: dict[str, Any]) -> None:
        with suppress(BrokenPipeError):  # the caller has gone, and the next read says so
            wire.write(json.dumps({**answer, "pids": pids}) + "\n")
            wire.flush()

    try:
        office = start()
    except Exception as error:
        traceback.print_exc()
        send({}, {"error": str(error) or type(error).__name__})
        end_group()
        return
    office.tell = lambda: send(office.pids, {"note": True})
    functions: dict[str, Callable[..., Any]] = {}
    ended = threading.Event()
    try:
        send(office.pids, {"result": None})
        for request in _requests(office, ended):
            number = request["number"]  # the caller knows by this which question it is for
            said = answer(office, functions, request)
            office.refresh()
            send(office.pids, {"number": number, **said})
    finally:
        office.stop()
        ended.set()
    send({}, {"bye": True})


def refuse_hidden(rows: list[list[Any]], at: list[Any], merged: Iterable[Sequence[int]]) -> None:
    """Refuse a value for a cell behind merged ones: it would be kept, and nobody would see it.

    `at` is the sheet and the four sides of the rows, `merged` has the four sides of each block.
    """
    for top, left, bottom, right in merged:
        for number, row in enumerate(rows, at[1]):
            for column, value in enumerate(row, at[2]):
                inside = top <= number <= bottom and left <= column <= right
                if inside and (number, column) != (top, left) and value is not None:
                    cell, first = _name(number, column), _name(top, left)
                    last = _name(bottom, right)
                    raise Problem(
                        f"{cell} is hidden behind the merged cells {first}:{last}, where nobody "
                        f"sees what it holds; write to {first}"
                    )


def _name(row: int, column: int) -> str:
    letters = ""
    while column > 0:
        column, rest = divmod(column - 1, 26)
        letters = chr(65 + rest) + letters
    return f"{letters}{row}"


def end_group() -> None:
    """End this process and all that it started, but only when they have a group of their own."""
    if os.name == "nt":
        subprocess.run(["taskkill.exe", "/T", "/F", "/PID", str(os.getpid())], check=False)
    elif os.getpgrp() == os.getpid():
        os.killpg(os.getpid(), signal.SIGKILL)


def _requests(office: Office, ended: threading.Event) -> Iterator[dict[str, Any]]:
    """What the caller asks for. When it goes and the program hangs, all is ended by force."""
    lines: queue.Queue[str] = queue.Queue()

    def listen() -> None:
        for line in sys.stdin.buffer:
            lines.put(line.decode("utf-8"))
        lines.put("")
        if not ended.wait(PATIENCE):
            office.give_up()
            os._exit(1)

    threading.Thread(target=listen, daemon=True).start()
    while line := lines.get():
        yield json.loads(line)


def answer(
    office: Office, functions: dict[str, Callable[..., Any]], request: dict[str, Any]
) -> dict[str, Any]:
    """Do what one request asks for."""
    name, given = request["do"], request["with"]
    try:
        if name == "load":
            functions.update(load(given["path"]))
            return {"result": None}
        if name in ("open", "new"):
            return {"result": office.keep(getattr(office, name)(**given))}
        if name not in functions:
            raise Problem(f"{office.title} has no operation {name!r}")
        target = Target(office, office.document(request["document"]))
        return {"result": functions[name](target, **given)}
    except Problem as problem:
        return {"error": str(problem)}
    except (Exception, SystemExit) as error:
        traceback.print_exc()
        said = office.reason(error) or type(error).__name__
        return {"error": f"{office.title} cannot do {name!r}: {said}"}


def load(path: str) -> dict[str, Callable[..., Any]]:
    """The public functions of a file."""
    name = "_".join(Path(path).with_suffix("").parts[-2:])
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise Problem(f"{path} is not a Python file")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return {
        key: value
        for key, value in vars(module).items()
        if not key.startswith("_") and getattr(value, "__module__", "") == module.__name__
    }
