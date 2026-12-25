"""Commands that change files: replace, comments, changes."""

from __future__ import annotations

import argparse
import sys
from contextlib import nullcontext
from dataclasses import asdict
from pathlib import Path
from typing import Any

import officeduo
from officeduo.cli.read import add_regex, wanted
from officeduo.cli.show import (
    add_engine,
    add_json,
    add_saving,
    command,
    comment_facts,
    each,
    filled,
    one_line,
    path,
    show,
)
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Cells, Changes, Comment, Comments, FileComment
from officeduo.formats.contract import Format

_SINCE = (
    "mark the words that differ from this file; rejecting these changes brings back the old words, "
    "not a look or a link that they had"
)
_AUTHOR = "the label on what is added; it proves nothing about who made it"


def add(commands: Any) -> None:
    """Add the commands of this file."""
    about = "put new words in place of old ones, in their look; numbers, dates and formulas stay"
    made = command(commands, "replace", about, "replace teh the report.docx --track", replace)
    made.add_argument("old", type=filled, metavar="OLD")
    made.add_argument("new", metavar="NEW", help="with --regex, \\1 stands for the first group")
    made.add_argument("files", nargs="+", type=path, metavar="FILE")
    add_regex(made)
    made.add_argument("--track", action="store_true", help="show them as tracked changes")
    made.add_argument("--author", type=filled, metavar="NAME", help=_AUTHOR)
    add_saving(made)
    add_json(made)

    about = "list, add or remove comments"
    example = "comments report.docx --add 'Which year?' --at 'last spring'"
    made = command(commands, "comments", about, example, comments)
    made.add_argument("file", type=path, metavar="FILE")
    what = made.add_mutually_exclusive_group()
    what.add_argument("--add", type=filled, metavar="TEXT", help="comment on the place of --at")
    what.add_argument("--remove", action="store_true", help="remove all, or those of --author")
    made.add_argument(
        "--at", type=filled, metavar="PLACE", help='some words, a cell ("Data!B2") or "slide 3"'
    )
    made.add_argument(
        "--author", type=filled, metavar="NAME", help=f"{_AUTHOR}; without --add: only of this one"
    )
    add_saving(made)
    add_json(made)

    about = "list, make, accept or reject tracked changes"
    example = "changes report.docx --since old.docx -o marked.docx"
    made = command(commands, "changes", about, example, changes)
    made.add_argument("file", type=path, metavar="FILE")
    what = made.add_mutually_exclusive_group()
    what.add_argument("--since", type=path, metavar="OLD", help=_SINCE)
    what.add_argument("--accept", action="store_true", help="make all final, in a program")
    what.add_argument("--reject", action="store_true", help="take all back, in a program")
    made.add_argument("--author", type=filled, metavar="NAME", help=_AUTHOR)
    add_engine(made)
    add_saving(made)
    add_json(made)


def replace(options: argparse.Namespace) -> int:
    """Change words in every file."""
    if options.output and len(options.files) > 1:
        options.parser.error("-o takes one file")
    what, found = wanted(options, options.old), []

    def work(file: Path) -> None:
        document = officeduo.open(file)
        if options.track and not isinstance(document, Changes):
            raise OfficeError(f"{file.name} is of a kind that has no tracked changes")
        tracks = options.track and isinstance(document, Changes)
        with document.tracking(options.author or "") if tracks else nullcontext():
            count = document.replace(what, options.new)
        if count:
            _save(options, document)
        if document.left_alone:
            _say_what_stays(document, options.old)
        found.append({"file": str(file), "places": count})

    well = each(options.files, work)
    does = "would change" if options.dry_run else "changed"
    show(options, found, (f"{f['file']}: {does} {_places(f['places'])}" for f in found))
    return 0 if well and any(f["places"] for f in found) else 1


def _say_what_stays(document: Format, old: str) -> None:
    """Name the cells or paragraphs where the words are, and were not replaced."""
    if isinstance(document, Cells):
        thing = "cell"
        why = "a number, a date or the result of a formula; write() in Python changes cells"
    else:
        thing, why = "paragraph", "a page number, which programs work out"
    count = document.left_alone
    held = f"{count} {thing}{'' if count == 1 else 's'} with {old!r} left alone"
    print(f"officeduo: {document.path.name}: {held}: {why}", file=sys.stderr)


def _places(count: int) -> str:
    return f"{count} place{'' if count == 1 else 's'}"


def _save(options: argparse.Namespace, document: Format) -> None:
    if options.dry_run:
        return
    path = document.save(options.output)
    count = document.waiting if isinstance(document, Cells) else 0
    if count:
        what = f"{count} formula{'' if count == 1 else 's'} will be worked out"
        print(f"officeduo: {path.name}: {what} when a program opens the file", file=sys.stderr)


def comments(options: argparse.Namespace) -> int:
    """List the comments, those that were just added included."""
    if bool(options.add) != bool(options.at):
        options.parser.error("--add and --at go together")
    document = officeduo.open(options.file)
    if not isinstance(document, Comments):
        raise OfficeError(f"{options.file.name} is of a kind that has no comments")
    _no_output_alone(options, options.add or options.remove)
    found: list[FileComment] = document.comments
    if options.add:
        document.add_comment(options.add, at=options.at, author=options.author or "")
        found = document.comments
    elif options.author:
        found = [c for c in found if options.author in (c.author, *(r.author for r in c.replies))]
    facts = [comment_facts(comment) for comment in found]
    lines = [line for comment in found for line in _comment_lines(comment)]
    if options.remove:
        count = document.remove_comments(author=options.author)
        does = "would remove" if options.dry_run else "removed"
        lines = [f"{does} {count} comment{'' if count == 1 else 's'}"]
    if options.add or options.remove:
        _save(options, document)
    show(options, facts, lines)
    return 0


def _no_output_alone(options: argparse.Namespace, changes: Any) -> None:
    if options.output and not changes:
        options.parser.error("-o goes with an option that changes the file")


def _comment_lines(comment: Comment | FileComment, before: str = "") -> list[str]:
    done = " (resolved)" if comment.resolved else ""
    signed = " ".join(word for word in (comment.author, comment.date[:16]) if word)
    line = f"{before}{comment.where}, {signed}{done}: {one_line(comment.text)}"
    return [line, *(more for r in comment.replies for more in _comment_lines(r, f"{before}  "))]


def changes(options: argparse.Namespace) -> int:
    """List the tracked changes, those that were just made included."""
    document = officeduo.open(options.file)
    if not isinstance(document, Changes):
        raise OfficeError(f"{options.file.name} is of a kind that has no tracked changes")
    _no_output_alone(options, options.since or options.accept or options.reject)
    if isinstance(document, officeduo.Docx) and options.since:
        document.mark_changes(options.since, options.author or "")
        _save(options, document)
        found = document.changes
    elif options.since or (not options.dry_run and (options.accept or options.reject)):
        found = _in_a_program(options, document)
    else:
        found = document.changes
    lines = [f"{c.where}, {c.kind}, {c.author}: {one_line(c.text)}" for c in found]
    if options.accept or options.reject:
        word = "accept" if options.accept else "reject"
        does = f"would {word}" if options.dry_run else f"{word}ed"
        lines = [f"{does} {len(found)} change{'' if len(found) == 1 else 's'}"]
    show(options, [asdict(change) for change in found], lines)
    return 0


def _in_a_program(options: argparse.Namespace, document: Changes) -> list[Any]:
    """What a file cannot do by itself. Gives the changes that were made or settled."""
    found = document.changes
    with officeduo.live(options.file, options.engine) as live:
        if options.since:
            live.mark_changes(options.since)
            found = live.changes
        elif options.accept:
            live.accept_changes()
        else:
            live.reject_changes()
        if not options.dry_run:
            live.save(options.output)
    return found
