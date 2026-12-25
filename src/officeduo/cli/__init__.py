"""The command `officeduo`: one subcommand for each job."""

from __future__ import annotations

import argparse
import io
import os
import sys
import warnings
from collections.abc import Sequence
from contextlib import suppress

from officeduo import __version__
from officeduo.cli import change, programs, read
from officeduo.cli.show import complain
from officeduo.errors import CopyWarning, OfficeError, PluginWarning, SignatureWarning, told

_ABOUT = "Read, change and convert Microsoft Office and LibreOffice documents."
_AFTER = """example:
  officeduo replace teh the report.docx --dry-run

Exit codes: 0 done, 1 something failed, was not found or differs, 2 wrong usage, 130 stopped with
Ctrl+C. `officeduo COMMAND --help` says more about each command."""


def parser() -> argparse.ArgumentParser:
    """The options of all commands."""
    top = argparse.ArgumentParser(
        prog="officeduo",
        description=_ABOUT,
        epilog=_AFTER,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    top.add_argument("--version", action="version", version=f"officeduo {__version__}")
    commands = top.add_subparsers(metavar="COMMAND", required=True, title="commands")
    for group in (read, change, programs):
        group.add(commands)
    return top


def main(arguments: Sequence[str] | None = None) -> int:
    """Run one command and give its exit code. What goes wrong is one line on standard error."""
    _prepare_output()
    try:
        with warnings.catch_warnings(record=True) as caught:
            for ours in (PluginWarning, SignatureWarning, CopyWarning):
                warnings.simplefilter("always", ours)
            try:
                code = _run(arguments)
            finally:
                for warning in caught:
                    complain(f"warning: {warning.message}")
        if sys.stdout:
            sys.stdout.flush()
    except BrokenPipeError:  # the reader, such as `head`, has seen enough
        _drop_output()
        return 1
    except OSError as error:  # a full disk
        _drop_output()
        complain(f"the output cannot be written: {error.strerror or error}")
        return 1
    except KeyboardInterrupt:
        complain("stopped")
        return 130
    except OfficeError as error:
        complain(str(error))
        return 1
    except Exception as error:  # a mistake in officeduo or a plug-in: still one line
        complain(told(error))
        return 1
    return code


def _run(arguments: Sequence[str] | None) -> int:
    try:
        options = parser().parse_args(arguments)
        return options.run(options)
    except SystemExit as end:  # from argparse, after --help and after wrong usage
        return end.code if isinstance(end.code, int) else 0


def _drop_output() -> None:
    """Send what is still waiting nowhere, or Python complains about it when it ends."""
    with suppress(OSError, ValueError):
        os.dup2(os.open(os.devnull, os.O_WRONLY), sys.stdout.fileno())


def _prepare_output() -> None:
    """Write UTF-8 to files and pipes on every system, and what no terminal can show as a code."""
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            encoding = stream.encoding if stream.isatty() else "utf-8"
            stream.reconfigure(encoding=encoding, errors="backslashreplace")
