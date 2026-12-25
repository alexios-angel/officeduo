"""What the commands share: options, output, and going on after a file that fails."""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any

from officeduo.errors import OfficeError, told
from officeduo.formats.abilities import Comment, FileComment


def command(
    commands: Any, name: str, about: str, example: str, run: Callable[[Any], int]
) -> argparse.ArgumentParser:
    """Add a subcommand."""
    made = commands.add_parser(
        name,
        help=about,
        description=f"{about[:1].upper()}{about[1:]}.",
        epilog=f"example:\n  officeduo {example}",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    made.set_defaults(run=run, parser=made)
    return made


def filled(value: str) -> str:
    """The type of an option that must not be empty."""
    if not value.strip():
        raise argparse.ArgumentTypeError("this must not be empty")
    return value


def path(value: str) -> Path:
    """The type of an option that is a file or a folder."""
    return Path(filled(value))


def add_json(made: argparse.ArgumentParser) -> None:
    """Add --json."""
    made.add_argument("--json", action="store_true", help="give the result as JSON")


def add_saving(made: argparse.ArgumentParser) -> None:
    """Add the options of a command that changes a file."""
    made.add_argument(
        "-o", "--output", type=path, metavar="FILE", help="save there, and leave the file as it is"
    )
    made.add_argument("--dry-run", action="store_true", help="say what would change, write nothing")


def add_engine(made: argparse.ArgumentParser) -> None:
    """Add --engine."""
    made.add_argument(
        "--engine",
        type=filled,
        metavar="NAME",
        help="the program to use, such as msoffice or libreoffice; "
        "without this, the one that owns the format, else another that can do it",
    )


def complain(words: str) -> None:
    """Write one line to standard error."""
    print("officeduo:", " ".join(words.split()), file=sys.stderr)


def show(options: argparse.Namespace, facts: Any, lines: Iterable[str]) -> None:
    """Print the facts as JSON when that is asked for, else the lines."""
    if options.json:
        print(json.dumps(facts, ensure_ascii=False, indent=2))
        return
    for line in lines:
        print(line)


def each(files: Iterable[Path], work: Callable[[Path], None]) -> bool:
    """Do something with every file. One that fails is named, and the others go on.

    Say whether all went well.
    """
    well = True
    for file in files:
        try:
            work(file)
        except BrokenPipeError:
            raise
        except OfficeError as error:
            said = str(error)
            complain(said if file.name in said else f"{file}: {said}")
            well = False
        except Exception as error:  # a mistake in officeduo or a plug-in stops only this file
            complain(f"{file}: {told(error)}")
            well = False
    return well


def comment_facts(comment: Comment | FileComment) -> dict[str, Any]:
    """A comment as JSON has it."""
    return {
        "where": comment.where,
        "text": comment.text,
        "author": comment.author,
        "date": comment.date,
        "anchor": comment.anchor,
        "resolved": comment.resolved,
        "replies": [comment_facts(reply) for reply in comment.replies],
    }


def one_line(words: str) -> str:
    """Words without line breaks, for a list."""
    return " ".join(words.split())
