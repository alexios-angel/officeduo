# Contributing

You need [uv](https://docs.astral.sh/uv/) and git. Then:

```sh
uv sync
uv run pytest
```

Before you open a pull request, run what CI runs:

```sh
uv run ruff check
uv run ruff format --check
uv run ty check
uv run pytest
```

[docs/architecture.md](docs/architecture.md) says how the parts fit, and
[docs/extending.md](docs/extending.md) shows how to add one.

## What a change needs

- **A test** that fails without it. It says what a user would see.
- **Small parts.** Ruff refuses a function that is too long or has too many branches. Split it, and
  give the parts names, instead of switching the rule off.
- **Types** on every function, and a docstring on everything public.
- **The documents**, when a command or an option changes. The tests run the examples in them.
- **A line in [CHANGELOG.md](CHANGELOG.md)**, when a user would notice it.

A new dependency has to earn its place: say in the pull request what it saves.

## Tests with real programs

`uv run pytest` starts no program. These do, without a window:

```sh
uv run pytest -m libreoffice
uv run pytest -m msoffice
uv run pytest -m slow
```

`slow` is a spreadsheet with a million cells, which needs about 1 GB of memory, and thousands of
random edits. `msoffice` needs Windows, or WSL with uv on Windows. Save your work first, and do not
use Office meanwhile. All files are small ones that the tests make in pytest's own folder for
temporary files. What opens:

| File | Tests | Opens |
| --- | --- | --- |
| `tests/test_live.py` | text | Word: `paper.docx`, `a.docx`, `old.docx`, and a new document |
| | spreadsheets | Excel: `boats.xlsx` |
| | presentations | PowerPoint: a new presentation, saved as `days.pptx` |
| | converting | Word: `paper.docx`; Excel: `boats.xlsx` |
| `tests/test_engine_contract.py` | a session | each of the three: two new documents, and one that it saved |
| | the example in a program | Word: a new document |
| `tests/test_msoffice_live.py` | a new process | Word and Excel: a new document each |
| | the rest | PowerPoint: a new presentation; Word: `a.docx`; Excel: `a.xlsx` |

`tests/test_msoffice.py` holds the promises about the user's own Word, Excel and PowerPoint with small
stand-ins, on every system.
