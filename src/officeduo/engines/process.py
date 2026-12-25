"""A session in a helper process: start it, ask it, end it. Every wait has a limit."""

from __future__ import annotations

import json
import os
import queue
import signal
import subprocess
import threading
import warnings
from collections import deque
from collections.abc import Callable, Mapping, Sequence
from contextlib import nullcontext, suppress
from pathlib import Path
from typing import Any

from officeduo.errors import EngineError, PluginWarning
from officeduo.operations import TABLES

START = 90.0
"""Seconds that a program may take to start, however short the limit for an answer is."""


class HelperSession:
    """One helper process, and the program that it started."""

    def __init__(
        self,
        command: Sequence[str],
        title: str,
        *,
        limit: float,
        environment: Mapping[str, str] | None = None,
        there: Callable[[Path], str] = str,
        end_programs: Callable[[Mapping[str, str]], None] | None = None,
    ) -> None:
        """Start the helper and wait until its program is ready.

        `there` writes a path as the helper's system wants it. `end_programs` ends, by their process
        ids, programs that are not children of the helper.
        """
        self.title, self._limit, self._there = title, limit, there
        self._end_programs = end_programs
        self._pids: dict[str, str] = {}
        self._answers: queue.Queue[dict[str, Any] | None] = queue.Queue()
        self._said: deque[str] = deque(maxlen=5)
        self._over = threading.Lock()
        self._asked = 0
        # In a group of its own, the helper and what it starts can be ended together, and only they.
        hidden = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        self._process = subprocess.Popen(
            command,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            encoding="utf-8",
            errors="replace",
            env=environment,
            start_new_session=True,
            creationflags=hidden,
        )
        for work in (self._listen, self._overhear):
            threading.Thread(target=work, daemon=True).start()
        try:
            self._answer("start", max(limit, START))
        except (KeyboardInterrupt, SystemExit):
            self._end()
            raise

    def load(self, engine: str) -> None:
        """Give the helper the functions of this engine, those from outside included.

        A file that cannot be loaded gives a warning, and the others are loaded all the same.
        """
        try:
            for name in TABLES:
                path = TABLES[name].helpers.get(engine)
                if path is not None:
                    self._load(name, path)
        except BaseException:  # nobody has this session yet, so nobody else can stop it
            self.stop()
            raise

    def _load(self, table: str, path: Path) -> None:
        try:
            self._ask("load", {"path": path})
        except EngineError as error:
            if self._process.returncode is not None:
                raise
            warnings.warn(
                f"the operations {table!r} cannot be used: {error}", PluginWarning, stacklevel=4
            )

    def open(self, path: Path) -> int:
        """Open a document."""
        return self._ask("open", {"path": path})

    def new(self, kind: str) -> int:
        """Make an empty document."""
        return self._ask("new", {"kind": kind})

    def ask(self, operation: str, document: int, **arguments: Any) -> Any:
        """Do one row of the table."""
        return self._ask(operation, arguments, document)

    def stop(self) -> None:
        """Have the helper end its program and itself, and make sure of it."""
        with self._over:
            if self._process.returncode is not None:
                return
            if self._process.stdin:
                with suppress(OSError):
                    self._process.stdin.close()  # no more requests: this is how the helper knows
            last: dict[str, Any] = {}
            with suppress(queue.Empty):
                while answer := self._answers.get(timeout=self._limit):
                    last = answer
            self._end(clean="bye" in last)

    def _ask(self, do: str, arguments: Mapping[str, Any], document: int = 0) -> Any:
        if self._process.returncode is not None or self._process.stdin is None:
            raise EngineError(f"the session with {self.title} has ended")
        given = {
            name: self._there(value) if isinstance(value, Path) else value
            for name, value in arguments.items()
        }
        self._asked += 1
        request = json.dumps({"number": self._asked, "do": do, "document": document, "with": given})
        try:
            with suppress(BrokenPipeError):  # it is gone, and the missing answer below says why
                self._process.stdin.write(request + "\n")
                self._process.stdin.flush()
            return self._answer(do, self._limit)
        except (KeyboardInterrupt, SystemExit):  # half a request may be on its way
            self._end()
            raise

    def _answer(self, do: str, limit: float) -> Any:
        try:
            answer = self._answers.get(timeout=limit)
        except queue.Empty:
            self._end()
            raise EngineError(
                f"{self.title} did not answer {do!r} in {limit:g} seconds and was stopped; "
                "the setting `timeout` gives it more time"
            ) from None
        if answer is None:
            self._end()
            said = self._said[-1] if self._said else "it gave no reason"
            raise EngineError(f"{self.title} ended during {do!r}: {said}")
        if answer.get("number", 0) != self._asked:
            self._end()
            raise EngineError(
                f"{self.title} answered another question than {do!r}, and was stopped"
            )
        if "error" in answer:
            if do == "start":
                self.stop()
            raise EngineError(answer["error"])
        return answer["result"]

    def _listen(self) -> None:
        with self._process.stdout or nullcontext(()) as lines:
            for line in lines:
                answer = json.loads(line)
                self._pids = answer["pids"]
                if "note" not in answer:
                    self._answers.put(answer)
        self._answers.put(None)

    def _overhear(self) -> None:
        with self._process.stderr or nullcontext(()) as lines:
            self._said.extend(line.strip() for line in lines if line.strip())

    def _end(self, *, clean: bool = False) -> None:
        """End what is left of the helper and its program, and nothing else.

        This comes before `wait`: until then the system gives the number of the group to nobody.
        """
        if os.name == "nt":
            end_tree(self._process.pid)
        else:
            with suppress(ProcessLookupError, PermissionError):  # macOS says this when all are gone
                os.killpg(self._process.pid, signal.SIGKILL)
        self._process.wait()
        if self._process.stdin:
            with suppress(OSError):  # what was not sent yet has no reader any more
                self._process.stdin.close()
        if self._end_programs and not clean:
            self._end_programs(self._pids)


def end_tree(pid: int) -> None:
    """End a process and its children on Windows."""
    command = ["taskkill.exe", "/T", "/F", "/PID", str(pid)]
    subprocess.run(command, capture_output=True, timeout=30, check=False)
