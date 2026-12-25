"""Commands that need a program: convert, images, engines."""

from __future__ import annotations

import argparse
import os
from pathlib import Path
from typing import Any

import officeduo
from officeduo.cli.show import add_engine, add_json, command, each, filled, path, show
from officeduo.engines import ENGINES, why_missing
from officeduo.errors import OfficeError
from officeduo.formats.files import make_folder, refuse_no_file


def add(commands: Any) -> None:
    """Add the commands of this file."""
    about = "make another format of files, such as PDF, in a program"
    made = command(commands, "convert", about, "convert *.docx --to pdf --into out", convert)
    made.add_argument("files", nargs="+", type=path, metavar="FILE")
    made.add_argument(
        "--to", required=True, type=_ending, metavar="ENDING", help="pdf, docx, odt, xlsx, csv, ..."
    )
    made.add_argument(
        "--into", type=path, metavar="FOLDER", help="where to; without this, beside each file"
    )
    add_engine(made)
    made.add_argument("--dry-run", action="store_true", help="say what would be written")
    add_json(made)

    about = "draw each page or slide as a PNG file, in a program"
    made = command(commands, "images", about, "images talk.pptx --into pictures", images)
    made.add_argument("files", nargs="+", type=path, metavar="FILE")
    made.add_argument("--into", required=True, type=path, metavar="FOLDER")
    made.add_argument("--width", type=_width, default=1600, metavar="DOTS", help="1600 when absent")
    add_engine(made)
    add_json(made)

    made = command(
        commands, "engines", "say which programs can be used here", "engines --json", engines
    )
    add_json(made)


def _ending(value: str) -> str:
    return f".{filled(value).strip().lower().lstrip('.')}"


def _width(value: str) -> int:
    if not value.isascii() or not value.isdigit() or not 0 < int(value) <= 20_000:
        raise argparse.ArgumentTypeError("this must be a number from 1 to 20000")
    return int(value)


def convert(options: argparse.Namespace) -> int:
    """Convert every file with one start of each program."""
    made = {
        file: (options.into or file.parent) / file.with_suffix(options.to).name
        for file in dict.fromkeys(options.files)
    }
    _refuse_lost_files(options, made)
    if options.dry_run:
        return _say_what_would_be_made(options, made)
    done = []
    if options.into:
        make_folder(options.into)
    with officeduo.session(options.engine) as office:

        def work(file: Path) -> None:
            refuse_no_file(file)
            if not options.into and not os.access(file.parent, os.W_OK):
                raise OfficeError(
                    f"nothing can be written beside {file}; say with --into where the new file goes"
                )
            done.append({"file": str(file), "made": str(office.convert(file, made[file]))})

        well = each(made, work)
    show(options, done, (d["made"] for d in done))
    return 0 if well else 1


def _say_what_would_be_made(options: argparse.Namespace, made: dict[Path, Path]) -> int:
    facts, lines = [], []

    def work(file: Path) -> None:
        refuse_no_file(file)
        target, there = made[file], made[file].exists()
        facts.append({"file": str(file), "made": str(target), "replaces": there})
        lines.append(f"{file} -> {target}{' (replaces the one that is there)' if there else ''}")

    well = each(made, work)
    show(options, facts, lines)
    return 0 if well else 1


def _refuse_lost_files(options: argparse.Namespace, made: dict[Path, Path]) -> None:
    """Two files must not become one, and a file must not be written over another that is read."""
    first: dict[str, Path] = {}
    read = {_same(file) for file in made}
    for file, target in made.items():
        place = _same(target)
        if place in first:
            options.parser.error(f"{first[place]} and {file} would both become {target}")
        if place in read:
            options.parser.error(f"{target} would be written over, and it is one of the files")
        first[place] = file


def _same(file: Path) -> str:
    """One form for a path. Some systems do not tell large letters from small ones."""
    return str(file.resolve()).casefold()


def images(options: argparse.Namespace) -> int:
    """Draw the pages of every file."""
    names: dict[str, Path] = {}
    files = list(dict.fromkeys(options.files))
    for file in files:
        name = file.stem.casefold()
        if name in names:
            options.parser.error(f"{names[name]} and {file} would both make {file.stem}-1.png")
        names[name] = file
    done = []
    with officeduo.session(options.engine) as office:

        def work(file: Path) -> None:
            made = office.images(file, options.into, options.width)
            done.append({"file": str(file), "made": [str(picture) for picture in made]})

        well = each(files, work)
    show(options, done, (picture for d in done for picture in d["made"]))
    return 0 if well else 1


def engines(options: argparse.Namespace) -> int:
    """List the programs, and why one cannot be used."""
    facts = [
        {
            "name": engine.name,
            "title": engine.title,
            "missing": why_missing(engine),
            "opens": sorted(engine.opens),
            "makes": {kind: sorted(endings) for kind, endings in engine.makes.items()},
        }
        for engine in ENGINES.values()
    ]
    lines = (f"{f['name']}: {f['title']}, {f['missing'] or 'can be used'}" for f in facts)
    show(options, facts, lines)
    return 0
