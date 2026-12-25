"""A sheet with a million cells. Run it with `uv run pytest -m slow`."""

import subprocess
import sys

import pytest
from packages import xlsx

pytestmark = pytest.mark.slow
SCRIPT = """
import argparse, resource, time
from officeduo import Xlsx

parser = argparse.ArgumentParser()
parser.add_argument("path")
path = parser.parse_args().path

def step(name, work):
    start = time.perf_counter()
    found = work()
    seconds = time.perf_counter() - start
    memory = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss // 1024
    print(name, f"{seconds:.1f} s", memory, "MB", found, flush=True)

step("open", lambda: globals().setdefault("book", Xlsx(path)) and 1)
step("search", lambda: len(book.search("999,5")))
step("replace", lambda: book.replace("999,5", "999.5"))
step("save", lambda: book.save() and 1)
"""


def test_a_million_cells(tmp_path):
    rows = "".join(
        f'<row r="{r}">'
        + "".join(f'<c r="{c}{r}"><v>{r * n}</v></c>' for n, c in enumerate("ABCDEFGHI", 1))
        + f'<c r="J{r}" t="inlineStr"><is><t>{r % 1000},5</t></is></c></row>'
        for r in range(1, 100_001)
    )
    path = xlsx(tmp_path / "large.xlsx", rows)
    del rows
    done = subprocess.run(
        [sys.executable, "-c", SCRIPT, path], capture_output=True, text=True, timeout=100
    )
    print(done.stdout, done.stderr)
    lines = {line.split()[0]: line.split() for line in done.stdout.splitlines()}
    assert int(lines["search"][5]) == int(lines["replace"][5]) == 100
    assert int(lines["search"][3]) < 400  # MB: a search does not build the tree of the sheet
    assert done.returncode == 0
