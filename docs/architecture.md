# How officeduo is built

officeduo has two halves that share their words:

- **Files.** Read and change a document directly. No program is needed.
- **Programs.** Have the real Word, Excel, PowerPoint or LibreOffice do what only a program can:
  lay out pages, work out formulas, draw charts, write a PDF or another format.

## The floor plan

```
cli/           the command: one subcommand for each job
__init__.py    the front door: open, live, session, convert, images, compare
engines/       programs: which one to use, start it, ask it, stop it
operations/    the table: what can be asked about a document that is open in a program
formats/       files: a folder for each format, and in it a file for each ability
errors.py  registry.py  settings.py  places.py     small things that all of them use

helper/        the other end of engines/: runs beside the program, in another Python
```

A module imports from its own folder and from the lines below it, never from above. So `formats/`
knows nothing about programs, and a file class can be used and tested alone. A test reads the
imports and holds this rule.

`helper/` stands apart. It runs in the Python that LibreOffice brings, or on Windows, where
officeduo and its dependencies are not installed. It uses only the standard library and `uno` or
`pywin32`, its syntax is that of Python 3.9, and it imports nothing from the rest of officeduo.

## Where to look

| To change | Look in |
| --- | --- |
| comments in Word files | `formats/docx/comments.py` |
| how any zip of parts is read and written | `formats/package.py` |
| what Word, Excel and PowerPoint files share | `formats/ooxml/` |
| what a spreadsheet in a program can do | `operations/cells.py`, and `cells.py` in both helper folders |
| how a program is started and stopped | `engines/process.py`, `engines/libreoffice.py`, `engines/msoffice.py` |
| what the command prints | `cli/` |

## The words

One word means one thing, in a file and in a program.

| Word | Meaning |
| --- | --- |
| `text` | all the words that show; tracked deletions do not |
| `search(what)` | files only: every place that has these words, or matches a compiled pattern |
| `replace(what, new)` | new words in the look of the old ones; gives how many places changed |
| `comments`, `add_comment(text, at=...)` | `at` is some words, a cell (`"Data!B2"`) or a slide (`"slide 3"`) |
| `changes`, `tracking()`, `mark_changes(since)` | tracked changes: list them, make them, mark what differs from an older version |
| `sheet_names`, `read(at)`, `formulas(at)`, `write(at, rows)` | cells, as lists of rows |
| `slides`, `set_notes(slide, text)` | slides, counted from 1 |
| `save(path=None)` | nothing reaches the disk before this; without a path it goes back where it came from. In a program the ending of the path decides the format |

A place is always plain text: `"paragraph 12"`, `"Data!B2"`, `"slide 3"`. A program does not count
paragraphs quickly, so there the place in a text document is its page: `"page 2"`. Colours are `"#RRGGBB"`,
sizes are in inches.

What both halves hand out (`Comment`, `Change`, `Slide`, `Chart`) are plain facts. A comment in a
file is a `FileComment`: it can also `reply`, `resolve`, `reword` and `remove`.

## Formats: the class for a file ending

`formats/contract.py` says what every format does. A new one starts with three methods:

- `load(file)` takes in the file, or says why it cannot.
- `dump(file)` gives it out. What was not changed comes out byte for byte.
- `pieces()` gives each piece of text (a paragraph, a cell), which can put new words in itself.

`text`, `search`, `replace` and `save` come from these. All else is an ability in
`formats/abilities.py`, a small abstract class each: `Comments`, `Changes`, `Outline`, `Pictures`,
`Cells`, `Slides`, `Properties`, `Xml`. A format takes the ones it has. The command asks
`isinstance(document, Comments)` and never looks at the ending.

| | Comments | Changes | Outline | Pictures | Cells | Slides | Properties | Xml |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `Docx` | yes | yes | yes | yes | | | yes | yes |
| `Xlsx` | yes | | | yes | yes | | yes | yes |
| `Pptx` | yes | | | yes | | yes | yes | yes |
| `Odt` | yes | words | yes | yes | | | yes | yes |
| `Ods` | yes | | | yes | yes | | yes | yes |
| `Odp` | yes | | | yes | | yes | yes | yes |

"Words": in `.odt` files `tracking()` marks only words that `replace` changes, those in headers and
footers included. In `.docx` files it also marks paragraphs, table rows, pictures, notes and other
things that were added or removed. For that, everything in a paragraph that is no text counts as one
letter when two versions are compared. `styles`, `sections` and `mark_changes` are only in `Docx`, so they are no ability.

The author of a comment or a change is a label that the caller can choose. Its time is always the
real one: no argument, option or setting can give another.

`officeduo.open(path)` picks the class. A type checker knows only the common part of what it gives,
so typed code uses `officeduo.Docx(path)`, or narrows with `isinstance`.

### How a package is read and written

Every built-in format is a zip of parts. `formats/package.py` keeps each part as the bytes that were
read, and parses a part when it is first asked for. When it writes, a part whose XML is the same as
before goes out as the same bytes. So parts that officeduo does not know, macros, the order of the
parts and their compression survive. A signature stays in the file but is void after any change;
`save` gives a warning that says so.

A large sheet is read as a stream, row by row. Its tree is built once, when a cell is first changed.
The first change also takes the saved results of all formulas out of the file. They may be wrong
from then on, and LibreOffice would show them.

A replaced word leaves everything else in its run alone: a run is cut between its text and a
picture, the sign of a note or a field before anything is struck out or taken away.

One rule says where new words go, in every format: they stand where the old ones ended, never across
a tab, a line break, a picture or a note. Where no text stands there, a run is made for them. A page
number is no word: a change that cuts into one, or would take it out, is not made.

## Engines: a program

`engines/contract.py` has two small contracts. An `Engine` says what it is called, which endings it
opens and makes, which it owns, and `missing()`: why it cannot be used here, in one line, or `None`.
Its `start()` gives a `Session`, which can `open`, `new`, `ask` and `stop`.

The engine is the one asked for; else the setting; else the program that owns the format (Word for
`.docx`, LibreOffice for `.odt`); else another one that can do the job.

Both built-in engines work through a helper process. `engines/process.py` starts it, writes one line
of JSON for each request, reads one line for each answer, and puts a time limit on every wait.
Questions and answers have numbers, so a late answer is never taken for another.
`helper/serve.py` is the other end. When its input closes, because the caller stopped or died, the
helper stops its program and ends.

- **LibreOffice** is driven through UNO, its own interface, with no library in between. A layer such
  as `ooo-dev-tools` would need an environment of its own in LibreOffice's Python. Its new profile
  gets a few settings: no macros, nothing from the network, and who signs. It is also told not to
  look for Java, which took 10 seconds at each start.
- **Microsoft Office** is driven through COM on Windows. From WSL the same helper is run on Windows
  by `uv.exe`.

`images` makes a PDF in the program and draws its pages with `pypdfium2`, so page pictures look
alike whichever program made them.

## Operations: the one table

`operations/` lists everything a live document can do. A class is a group of rows for one kind of
document, and each public method written in it is a row: a name, typed arguments, a result and a
sentence. Each engine's helper has a function with the same name and arguments, in the file with the
same name. What it gets first is `it`, with the program (`it.office`) and the document as the program
gives it (`it.document`):

```
operations/document.py    helper/libreoffice/document.py    helper/msoffice/document.py
operations/text.py        helper/libreoffice/text.py        helper/msoffice/text.py
operations/cells.py       helper/libreoffice/cells.py       helper/msoffice/cells.py
operations/slides.py      helper/libreoffice/slides.py      helper/msoffice/slides.py
```

`operations.check()` compares them without starting a program, and a test calls it. To add an
operation, add a row, a function for each engine, and a test. An engine without one of them answers
with a sentence that says so.

## Adding from outside

What ships with officeduo goes through the same registries as what others add
([extending.md](extending.md) has a complete example of each):

| | From Python | Entry point group |
| --- | --- | --- |
| a format | `officeduo.formats.register(Class)` | `officeduo.formats` |
| an engine | `officeduo.engines.register(engine)` | `officeduo.engines` |
| operations | `officeduo.operations.register(Class)` | `officeduo.operations` |

A plug-in that cannot be loaded gives one warning that names it. The others go on working.

## Settings

`[tool.officeduo]` in the nearest `pyproject.toml` has four keys: `engine`, `author`, `timeout`
(seconds) and `max-unpacked-mb`. An environment variable wins over it: `OFFICEDUO_ENGINE` and so on.
An argument wins over both. Where a program is, is read only from the environment
(`OFFICEDUO_SOFFICE`, `OFFICEDUO_PYTHON`), so that a downloaded folder cannot name a program to run.

## Safeguards

Each of these has a test. Do not remove one because it looks unneeded.

### The user's programs and unsaved work

Both programs:

1. officeduo works in programs that it started itself, without a window.
2. Every wait has a limit. After it, only the helper and the programs that it started are ended, by
   their process ids. The helper tells the ids before it opens anything. PowerPoint is never ended
   this way, and Word and Excel not when the user has opened something in them, as far as the last
   answer knew. This is looked up once more before they are quit.
3. When the caller ends or is killed, the helper stops the program and ends too. If the program
   hangs then, it is ended by force after 30 seconds, under the same conditions.
4. A document is closed without saving. Only `save` writes.

LibreOffice:

5. Each session has its own new profile folder, so a LibreOffice that the user has open is neither
   used nor changed. The folder is deleted at the end, and so are the two sockets in `/tmp` that
   LibreOffice leaves there when it is ended by force.
6. It listens on a pipe with a random name, never on a network port.
7. The helper and LibreOffice are in one process group, so they end together.
8. A file that somebody else has open can be read, but not saved over. Its lock is left alone.

Microsoft Office:

9. Word and Excel are started as new processes. PowerPoint allows only one, so it is shared with the
   user: it is quit only if officeduo started it and no other document is open at that moment.
10. A file that the user has open, or has in Protected View, is refused. The error asks them to
    close it. Only to convert it, a copy of what is saved is opened instead.
11. Before Word or Excel is quit, its open documents are counted. If one is not officeduo's, the
    program is made visible and left running. If Windows hands out one that already has documents
    open, it is not used at all.
12. Questions are switched off, and a file with a password is refused, so that no hidden window waits
    for an answer.
13. No lasting setting is changed, not even the user name, so changes that Word tracks and comments
    that Excel makes carry the user's own. What is changed to open a file, such as the rule for
    macros, is put back at once.
14. Files do not appear in the recent documents of Word and Excel. The clipboard is never used.

### Files on the disk

15. A file is written to a temporary file beside it, then moved over it. It keeps its mode, and a
    symbolic link stays a link. A file that is read-only is not replaced.
    This holds for programs too: they save to the temporary file, and all of it is read, every XML
    part included. If it is broken, it is deleted and the original stays. Office keeps open what it
    has saved, so there the document moves to a second temporary file, which is deleted when the
    document is saved again or closed.
16. A file is not saved over while a lock beside it says that a program has it open.
17. A file whose folder is read-only, or that has a lock beside it, is converted from a temporary
    copy. The lock is never touched: somebody may have the file open.
18. `images` and `chart_images` write only the pictures that they name in their answer. They never
    clear a folder. `convert` and `images` refuse two files that would get the same name.

### Documents from strangers

19. The sizes that a zip declares are added up before anything is unpacked. Python's `zipfile` never
    gives more than an entry declares, so a zip bomb is refused at once.
20. XML that declares entities is refused, also before a program opens the file. Nothing outside the
    file is ever read.
21. A path with `..`, an absolute path, or the same name twice is refused.
22. A file whose first bytes do not fit its ending is refused before a program sees it.
23. Macros never run, links are not updated, and LibreOffice does not fetch linked pictures from the
    network. A program has more code that can go wrong than officeduo: for files that you do not
    trust at all, use the files half only, or a virtual machine.

## What is refused, with a reason

Whatever would be lost without a word: a value behind merged cells or in a part of an array formula,
a table heading that Excel would not open, a sign that XML cannot hold, and a tracked deletion of a
picture or a note that only another file still has.

Files with a password, the old binary formats (`.doc`, `.xls`, `.ppt`) and Office's "Strict" variant
cannot be opened as files. The first need the password removed; a program can convert the others.

## What is public

The names in `officeduo.__all__`; of the file classes, what the table in the README lists; the
contracts (`formats.contract`, `formats.abilities`, `engines.contract`, `operations`) and their
`register` functions. Everything else may change in any release, all of `helper/` and the lines
that it exchanges included.
