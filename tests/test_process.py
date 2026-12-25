"""A session in a helper process, with a small program in place of an office."""

import json
import os
import signal
import subprocess
import sys
import time
from contextlib import suppress
from pathlib import Path

import pytest

from officeduo.engines.process import HelperSession
from officeduo.errors import EngineError, PluginWarning
from officeduo.operations import TABLES, Operations, register

HERE = Path(__file__).parent


def alive(folder):
    """The processes of the stand-in that still run."""
    left = []
    for pid in (folder / "pids").read_text().split():
        with suppress(OSError):  # it ended
            if Path(f"/proc/{pid}/stat").read_text().rpartition(")")[2].split()[0] != "Z":
                left.append(pid)
    return left


def gone(folder, within=5.0):
    end = time.monotonic() + within
    while alive(folder) and time.monotonic() < end:
        time.sleep(0.02)
    return alive(folder) == []


pytestmark = pytest.mark.skipif(not Path("/proc/self/stat").exists(), reason="reads /proc")


@pytest.fixture
def start(tmp_path):
    sessions = []

    def begin(*options, limit=10.0, **more):
        command = [sys.executable, str(HERE / "stand_in.py"), str(tmp_path), *options]
        sessions.append(HelperSession(command, "Stand-in", limit=limit, **more))
        sessions[-1]._ask("load", {"path": HERE / "stand_in_rows.py"})
        return sessions[-1]

    yield begin
    for session in sessions:
        session.stop()
    assert gone(tmp_path)


def test_asking_and_a_clean_end(start, tmp_path):
    ended = []
    session = start(end_programs=ended.append, there=lambda path: f"{path.parent}/./{path.name}")
    (tmp_path / "a.txt").write_text("words")
    with pytest.raises(EngineError, match="No such file"):
        session.open(tmp_path / "b.txt")
    number = session.open(tmp_path / "a.txt")
    assert session.ask("say", number, words="é\n☂", path=tmp_path / "b") == [
        "words",
        "é\n☂",
        f"{tmp_path}/./b",
    ]
    with pytest.raises(EngineError, match="closed"):
        session.ask("say", 99, words="")
    session.stop()
    session.stop()
    assert (tmp_path / "ended").exists()
    assert ended == []  # the helper has ended its programs itself
    with pytest.raises(EngineError, match="session with Stand-in has ended"):
        session.ask("say", number, words="")


def test_arguments_can_have_any_name(start):
    session = start()
    given = {"number": 7, "do": "x", "with": "y", "pids": {}}
    assert session.ask("give_back", session.new("text"), **given) == given


def test_errors_leave_the_session_usable(start, tmp_path):
    session = start()
    number = session.new("text")
    with pytest.raises(EngineError, match=r"^not today$"):
        session.ask("refuse", number)
    with pytest.raises(EngineError, match="Stand-in cannot do 'fail': division by zero"):
        session.ask("fail", number)
    for name in ("nothing", "_hidden", "Problem"):
        with pytest.raises(EngineError, match=f"Stand-in has no operation '{name}'"):
            session.ask(name, number)
    with pytest.raises(EngineError, match="unexpected keyword"):
        session.ask("say", number, colour="red")
    assert session.ask("say", number, words="") == ["text", "", None]


def test_a_program_that_hangs_is_stopped(start, tmp_path):
    ended = []
    session = start(limit=0.5, end_programs=ended.append)
    number = session.new("text")
    begin = time.monotonic()
    with pytest.raises(EngineError, match=r"did not answer 'hang' in 0\.5 seconds and was stop"):
        session.ask("hang", number)
    assert time.monotonic() - begin < 3
    assert gone(tmp_path)
    assert ended == [{"1234": "standin.exe", "99": "later.exe"}]  # what is no child of the helper


def test_a_program_that_crashes(start, tmp_path):
    session = start()
    number = session.new("text")
    with pytest.raises(EngineError, match="Stand-in ended during 'crash'"):
        session.ask("crash", number)
    assert gone(tmp_path)


def test_a_start_that_fails_or_takes_too_long(start, tmp_path, monkeypatch):
    with pytest.raises(EngineError, match="the tide is out"):
        start("--fail")
    assert gone(tmp_path)
    monkeypatch.setattr("officeduo.engines.process.START", 1.0)
    with pytest.raises(EngineError, match="did not answer 'start'"):
        start("--slow-start", "30", limit=0.1)
    assert gone(tmp_path)


@pytest.fixture
def outside(tmp_path):
    """Give operations from outside, each with these words in its file."""

    def add(name, words):
        path = tmp_path / f"{name}.py"
        path.write_text(words)
        register(type(name, (Operations,), {"helpers": {"standin": path}}))
        names.append(name)

    names = []
    yield add
    for name in names:
        TABLES.unregister(name)


@pytest.mark.parametrize("words", ["import nothing_like_this", "raise SystemExit(1)", "def ("])
def test_functions_that_cannot_be_loaded_are_named_and_the_others_work(start, outside, words):
    outside("Broken", words)
    outside("Good", "def hello(it): return 'hello'")
    session = start()
    with pytest.warns(PluginWarning, match="the operations 'Broken' cannot be used"):
        session.load("standin")
    assert session.ask("hello", session.new("text")) == "hello"


def test_a_file_of_functions_that_ends_the_program_leaves_nothing_running(start, outside, tmp_path):
    outside("Broken", "import os; os._exit(3)")
    with pytest.raises(EngineError, match="ended during 'load'"):
        start().load("standin")
    assert gone(tmp_path)


def test_a_late_answer_is_never_taken_for_another(start, tmp_path):
    session = start()
    number = session.new("text")
    late = {"number": 0, "do": "say", "document": number, "with": {"words": "late"}}
    session._process.stdin.write(json.dumps(late) + "\n")
    with pytest.raises(EngineError, match="answered another question than 'say'"):
        session.ask("say", number, words="right")
    assert gone(tmp_path)


def test_ctrl_c_ends_the_session_and_does_not_reach_the_helper(start, tmp_path, monkeypatch):
    session = start()
    number = session.new("text")
    assert os.getpgid(session._process.pid) == session._process.pid != os.getpgrp()

    def interrupted(timeout):
        raise KeyboardInterrupt

    monkeypatch.setattr(session._answers, "get", interrupted)
    with pytest.raises(KeyboardInterrupt):
        session.ask("say", number, words="")
    assert gone(tmp_path)
    with pytest.raises(EngineError, match="has ended"):
        session.ask("say", number, words="")


@pytest.mark.parametrize(
    ("work", "end"), [("time.sleep(60)", 0), ("session.ask('hang', number)", 0), ("input()", 60)]
)
def test_when_the_caller_is_killed_everything_ends(tmp_path, work, end):
    """Also when the program hangs, in a call or while it is ended."""
    script = f"""
import sys, time
from pathlib import Path
from officeduo.engines.process import HelperSession
command = [sys.executable, {str(HERE / "stand_in.py")!r}, {str(tmp_path)!r}, "--slow-end", "{end}"]
session = HelperSession(command, "Stand-in", limit=60)
session._ask("load", {{"path": Path({str(HERE / "stand_in_rows.py")!r})}})
number = session.new("text")
print("ready", flush=True)
{work}
"""
    pipe = subprocess.PIPE
    with subprocess.Popen([sys.executable, "-c", script], stdin=pipe, stdout=pipe) as caller:
        assert caller.stdout and caller.stdout.readline() == b"ready\n"
        time.sleep(0.2)
        assert len(alive(tmp_path)) == 2
        os.kill(caller.pid, signal.SIGKILL)
    assert gone(tmp_path)
