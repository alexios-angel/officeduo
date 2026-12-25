"""A small program in place of an office: the real helper, with functions that misbehave.

python stand_in.py FOLDER [--slow-start SECONDS] [--fail] [--slow-end SECONDS]

It writes the process ids of itself and of a child, as a real helper has one, and says in the folder
that it ended well.
"""

import argparse
import os
import subprocess
import sys
import time
import types
from pathlib import Path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    parser.add_argument("--slow-start", type=float, default=0)
    parser.add_argument("--fail", action="store_true")
    parser.add_argument("--slow-end", type=float, default=0)
    options = parser.parse_args()
    front = types.ModuleType("officeduo")
    front.__path__ = [str(Path(__file__).parent.parent / "src" / "officeduo")]
    sys.modules["officeduo"] = front
    from officeduo.helper import serve

    class StandIn(serve.Office):
        title = "Stand-in"

        def __init__(self):
            super().__init__()
            command = [sys.executable, "-c", "import time; time.sleep(60)"]
            self.child = subprocess.Popen(command)
            (options.folder / "pids").write_text(f"{os.getpid()} {self.child.pid}")
            time.sleep(options.slow_start)
            if options.fail:
                raise serve.Problem("the tide is out")
            self.pids = {"1234": "standin.exe"}

        def open(self, path):
            print("libraries print where they should not")
            return Path(path).read_text()

        def new(self, kind):
            self.pids["99"] = "later.exe"  # it started something for this
            self.tell()
            return kind

        def stop(self):
            time.sleep(options.slow_end)
            self.child.kill()
            (options.folder / "ended").touch()

    serve.PATIENCE = 0.3
    serve.serve(StandIn)


if __name__ == "__main__":
    main()
