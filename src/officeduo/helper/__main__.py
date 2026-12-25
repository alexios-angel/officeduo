"""Start a helper: python .../helper ENGINE [--program PATH] [--profile FOLDER] [--author NAME].

It is started by its path in a Python that has no officeduo. So it makes an empty `officeduo` module
that points at the folder above, and what is in `helper/` can be imported by its full name.
"""

import argparse
import importlib
import sys
import types
from pathlib import Path


def main() -> None:
    """Start the program and answer until the caller is done."""
    parser = argparse.ArgumentParser(description="Answer requests about documents, a line for each")
    parser.add_argument("engine", choices=["libreoffice", "msoffice"])
    parser.add_argument("--program", default="")
    parser.add_argument("--profile", default="")
    parser.add_argument("--author", default="")
    parser.add_argument("--sockets", nargs="*", default=[])
    options = parser.parse_args()
    front = types.ModuleType("officeduo")
    front.__path__ = [str(Path(__file__).resolve().parent.parent)]
    sys.modules["officeduo"] = front
    serve = importlib.import_module("officeduo.helper.serve")
    office = importlib.import_module(f"officeduo.helper.{options.engine}.office")
    serve.serve(lambda: office.start(options))


if __name__ == "__main__":
    main()
