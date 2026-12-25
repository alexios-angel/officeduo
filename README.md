# officeduo

officeduo reads, changes and converts Microsoft Office and LibreOffice documents, from the command
line and from Python. It works on the files themselves, with no program installed, and it can have
the real Word, Excel, PowerPoint or LibreOffice do what only a program can, such as a PDF.

```sh
officeduo replace teh the report.docx --track -o corrected.docx
```

This corrects a word in a Word document, also where bold type or a link cuts it in two. The new
words get the look of the old ones, and Word shows them as tracked changes. All else in the file
stays as it was, byte for byte. Without `-o`, the file itself is changed.

## Install

It is not on PyPI. You need [uv](https://docs.astral.sh/uv/) and a copy of this folder. In it, run:

```sh
uv tool install '.[images]'
```

`[images]` adds pypdfium2, which only `officeduo images` needs. To use officeduo in a Python project
of yours, run `uv add ./officeduo` there, with the path to this folder.

Files need nothing else. For what a program does, you also need one of these:

- **LibreOffice** on Linux, Windows or macOS. On Debian and Ubuntu, install `libreoffice` and
  `python3-uno`; on Fedora, `libreoffice` and `libreoffice-pyuno`. Elsewhere, take LibreOffice 24.8
  or newer from libreoffice.org.
- **Microsoft Office** on Windows. From WSL it works too, when
  [uv is installed on Windows](https://docs.astral.sh/uv/getting-started/installation/).

`officeduo engines` says which can be used, and why not.

## Commands

| Command | What it does |
| --- | --- |
| `info` | say what is in a file: its kind, counts, properties, macros, signatures |
| `text` | print the words of a file |
| `search` | list the places with some words |
| `replace` | put new words in place of old ones, in their look |
| `comments` | list, add or remove comments |
| `changes` | list, make, accept or reject tracked changes |
| `compare` | list what differs between two files |
| `xpath` | list what an XPath finds in the XML of a file |
| `convert` | make another format, such as PDF, in a program |
| `images` | draw each page or slide as a PNG file, in a program |
| `engines` | say which programs can be used here |

```sh
officeduo search boats report.docx boats.xlsx
officeduo search '(?i)BOATS' report.docx --regex
officeduo replace '(\d+) boats' '\1 ships' report.docx --regex --dry-run
officeduo comments report.docx --add 'Which year?' --at 'last spring'
officeduo changes report.docx --since old.docx -o marked.docx
officeduo compare old.docx report.docx --json
officeduo convert report.docx boats.xlsx --to pdf --into out
```

`officeduo COMMAND --help` lists the options. Three are the same everywhere: `--json` where a command
shows something, `--dry-run` where it changes a file or makes others from it, and `-o` to save a
changed file under another name. `convert` and `images` write over files that have the names of
their results.

Exit codes: 0 done; 1 something failed, was not found, or differs (`compare`); 2 wrong usage; 130
stopped with Ctrl+C.

## From Python

Files:

```python
import re

import officeduo

report = officeduo.Docx("report.docx")
print(report.text)
for found in report.search(re.compile(r"\d+ boats")):
    print(found.where, found.match.group())

with report.tracking(author="Ann"):
    report.replace("last spring", "in May")
report.add_comment("Is this so?", at="in May", author="Ann")
report.properties["title"] = "Harbour report"
report.save("checked.docx")

boats = officeduo.Xlsx("boats.xlsx")
boats.write("Data!A5", [["Tern", 7, "=B5*2"]])
boats.save()
```

There is a class for each kind of file: `Docx`, `Xlsx`, `Pptx`, `Odt`, `Ods` and `Odp`.
`officeduo.open(path)` takes the one for the ending. What each can do:

| | Docx | Xlsx | Pptx | Odt | Ods | Odp |
| --- | --- | --- | --- | --- | --- | --- |
| `text`, `search`, `replace`, `save` | yes | yes | yes | yes | yes | yes |
| `comments`, `add_comment`, `remove_comments` | yes | yes | yes | yes | yes | yes |
| `changes`, `tracking` | yes | | | words | | |
| `mark_changes` | yes | | | | | |
| `paragraphs`, `headings`, `tables` | yes | | | yes | | |
| `styles`, `sections` | yes | | | | | |
| `sheet_names`, `read`, `formulas`, `write` | | yes | | | yes | |
| `slides`, `set_notes` | | | yes | | | yes |
| `pictures` and their alternative text | yes | yes | yes | yes | yes | yes |
| `properties`, `parts`, `xml`, `xpath` | yes | yes | yes | yes | yes | yes |

Programs, with the same words:

```python
import officeduo

with officeduo.live("boats.xlsx") as boats:
    boats.write("Data!B2", [[15]])
    print(boats.read("Data!A1:C3"))  # the formulas are worked out again
    boats.add_chart("Data!A1:B3", title="Trips")
    boats.save()
    boats.save("boats.pdf")

officeduo.convert("report.docx", "report.pdf")
officeduo.images("report.docx", "pages", width=1200)
```

A live document is closed without saving; only `save` writes. What it can do:

| Kind | What |
| --- | --- |
| every kind | `save`, `close`, `counts`, `replace`, `comments`, `add_comment` |
| text | `text`, `add_paragraph`, `track_changes`, `tracking`, `changes`, `accept_changes`, `reject_changes`, `mark_changes` |
| spreadsheet | `sheet_names`, `add_sheet`, `remove_sheet`, `read`, `formulas`, `write`, `format`, `recalculate`, `add_chart`, `charts`, `chart_images` |
| presentation | `slides`, `add_slide`, `set_notes` |

For more than one document, `with officeduo.session() as office:` keeps the program running, and has
`open`, `new`, `convert` and `images`.

What goes wrong is an `officeduo.OfficeError`. `EngineError` is one about a program, and `UnsafeFile`
one about a file that could do harm. `officeduo.compare(first, second)` gives the differences.

## Settings

In the `pyproject.toml` of the folder you work in, or of one above it. An environment variable wins
over the file, and an argument over both.

```toml
[tool.officeduo]
engine = "libreoffice"
author = "Ann"
timeout = 90
max-unpacked-mb = 1024
```

| Setting | Variable | Meaning |
| --- | --- | --- |
| `engine` | `OFFICEDUO_ENGINE` | the program to use; without it, the one that owns the format, else the other |
| `author` | `OFFICEDUO_AUTHOR` | the label on comments and tracked changes; "officeduo" when not set |
| `timeout` | `OFFICEDUO_TIMEOUT` | seconds to wait for each answer of a program |
| `max-unpacked-mb` | `OFFICEDUO_MAX_UNPACKED_MB` | the most that a file may unpack to |

Two more are only variables, so that a downloaded folder cannot name a program to run:
`OFFICEDUO_SOFFICE` (where `soffice` is) and `OFFICEDUO_PYTHON` (a Python that has `uno`).

## Good to know

- **Your open programs are safe.** officeduo starts Word, Excel and LibreOffice as new, hidden ones.
  PowerPoint allows only one, so that one is shared, and it stays open when you use it. A file that
  you have open in Word, Excel or PowerPoint is refused; `convert` takes what is saved of it.
- **The author is only a label.** Anybody can write any name there, so it proves nothing. The time of
  a comment or a tracked change is always the real one, and cannot be set. In programs, Word signs
  tracked changes with its own user name, and Excel its comments; the author then stands in front of
  the words of such a comment.
- **A signature is void after a change.** It stays in the file, and officeduo warns.
- **Large spreadsheets need memory to be changed.** With a million cells, opening took 0.1 s and a
  search 2.8 s and 180 MB. Changing 100 of the cells took 5.2 s and 750 MB, on a laptop.
- **`replace` changes words only.** In spreadsheets it leaves numbers, dates, truth values and
  formulas alone, and says how many cells it left; `write` in Python changes these. Page numbers
  stay too. Large and small letters count; with `--regex`, `(?i)` at the start ignores them.
- **Formulas.** After a change to a spreadsheet file, the results of its formulas are gone until a
  program opens it and works them out: `read` gives None for them, and the command says how many
  wait. A newer function needs its stored
  name there, such as `=_xlfn.STDEV.S(A1:A9)`; in a program the plain name works. Functions have
  their English names, with commas between the arguments.
- **What nobody would see is refused:** a value behind merged cells, in a part of an array formula,
  or in the heading of a table that Excel would not open.
- **What rejecting brings back.** Rejecting the changes that `replace --track` makes gives the old
  words with their look, and notes, pictures and fields stay in their places. `changes --since`
  compares words, and what stands between them: rejecting brings the old words back, not a look or a
  link that they had. A picture or a note that is gone from the newer file cannot be brought back,
  and is refused; `officeduo.live(...).mark_changes(...)` has a program do it. LibreOffice does not
  understand tracked equations.
- **Text boxes** are in a Word or PowerPoint file twice, once for old programs. Both are changed.
  When the two say different things, officeduo changes the one that shows, and warns.
- **Saving replaces the file**, and only with a whole one. What a program saves is first written
  beside the file and read. LibreOffice 24.2 writes a broken `.docx` for a few rare documents: then
  there is an error, and the file is as it was. A symbolic link stays one, but another hard link to the file keeps
  the old document.
- **A `.csv` file has only the first sheet.**
- **Files from strangers.** Zip bombs, entities in XML and paths out of the document are refused,
  macros never run, and LibreOffice fetches no linked pictures. A program is large, though, and can
  have holes of its own. Open what you do not trust at all only as a file, or in a virtual machine.
- **Not possible:** files with a password; as a file also `.doc`, `.xls`, `.ppt` and the "Strict"
  kind of `.docx`, which a program can convert first.
- **Tested** with LibreOffice 24.2 on Linux, and from WSL with Word, Excel and PowerPoint 16.0 on
  Windows. The promises about documents that you have open yourself are tested with small stand-ins.
  The tests that need no program also pass on macOS and Windows. Nobody has tried LibreOffice with
  it there.

Other tools do some things better. To build a long document from nothing, take
[python-docx](https://python-docx.readthedocs.io), [openpyxl](https://openpyxl.readthedocs.io) or
[python-pptx](https://python-pptx.readthedocs.io); to turn Markdown into documents,
[pandoc](https://pandoc.org); to work with tables of data, [pandas](https://pandas.pydata.org). Only
converting? `soffice --convert-to pdf report.docx` does it too.

## More

[docs/extending.md](docs/extending.md) shows how to add a format, a program or an operation,
[docs/architecture.md](docs/architecture.md) how the parts fit, and
[CONTRIBUTING.md](CONTRIBUTING.md) how to work on it. The licence is Apache-2.0 with the LLVM
exception.
