# Adding to officeduo

There are three things that you can add, from your own code or from a package of your own, without
changing officeduo: a format, an engine and operations. What ships with officeduo is added the same
way.

## A format

A format is a class for one or more file endings. Three methods are enough: `load`, `dump` and
`pieces`. Reading the file safely, writing it whole, `text`, `search` and `replace` come with
`Format`.

This one reads lists of tides, such as `04:10 high at the old pier`. The words behind the time can
be changed, the time cannot. It also has one ability, `Comments`: a line that starts with `#` is a
comment on the line above it. Each line is kept as a list with one text in it. So a piece and a
comment hold their line itself, and still find it when lines above it came or went.

```python
from officeduo.errors import OfficeError
from officeduo.formats import register
from officeduo.formats.abilities import Comments, FileComment
from officeduo.formats.contract import Format


class Line:
    """The words of one tide."""

    def __init__(self, line, number):
        self._line = line
        self.where = f"line {number}"
        self.text = line[0][6:]

    def write(self, spans):
        for start, end, new in reversed(spans):
            self.text = self.text[:start] + new + self.text[end:]
        self._line[0] = self._line[0][:6] + self.text
        return len(spans)


class Remark(FileComment):
    """A line that starts with #."""

    def reword(self, text):
        self.line[0] = f"# {text}"
        self.text = text

    def remove(self):
        self.lines[:] = [line for line in self.lines if line is not self.line]

    def reply(self, text, author=""):
        raise OfficeError("a list of tides has no answers to comments")

    def resolve(self, done=True):
        raise OfficeError("a comment in a list of tides cannot be resolved")


@register
class Tides(Format, Comments):
    """A list of tides."""

    endings = (".tides",)
    kind = "tides"

    def load(self, file):
        try:
            self.lines = [[text] for text in file.read().decode("utf-8").split("\n")]
        except UnicodeDecodeError:
            raise OfficeError("it is not a list of tides") from None

    def dump(self, file):
        file.write("\n".join(text for (text,) in self.lines).encode("utf-8"))

    def pieces(self):
        for number, line in enumerate(self.lines, 1):
            if line[0] and not line[0].startswith("#"):
                yield Line(line, number)

    @property
    def comments(self):
        found = []
        for number, line in enumerate(self.lines):
            if line[0].startswith("#"):
                remark = Remark(f"line {number}", line[0][1:].strip())
                remark.lines, remark.line = self.lines, line
                found.append(remark)
        return found

    def add_comment(self, text, *, at, author=""):
        where = at if isinstance(at, str) else at.where
        for piece in self.pieces():
            if where == piece.where or where in piece.text:
                self.lines.insert(int(piece.where.split()[1]), [f"# {text}"])
                return
        raise OfficeError(f"there is no line with {where!r}")
```

After this, `officeduo.open("june.tides")` gives a `Tides`. The other abilities are in
`officeduo.formats.abilities`, each a small abstract class whose docstrings say what a method must
do, return and raise.

## An engine

An engine is a program that can open documents. It says what it opens and makes, whether it is here,
and it starts a session. The session gives each open document a number and does what it is asked.

This one is no program at all, only Python, but the rest of officeduo cannot tell. It opens the
lists of tides from above and makes `.csv` files of them:

```python
import csv

from officeduo.engines import register
from officeduo.engines.contract import Engine
from officeduo.errors import EngineError


class TideSession:
    """The lists of tides that are open."""

    def __init__(self):
        self.documents = {}
        self.ended = False

    def _keep(self, path, lines):
        if self.ended:
            raise EngineError("this session has ended")
        self.documents[len(self.documents) + 1] = [path, lines]
        return len(self.documents)

    def open(self, path):
        return self._keep(path, path.read_text("utf-8").splitlines())

    def new(self, kind):
        return self._keep(None, [])

    def ask(self, operation, document, **arguments):
        work = getattr(self, f"do_{operation}", None)
        if work is None:
            raise EngineError(f"Tide Tables cannot do {operation!r}")
        if self.ended or not self.documents.get(document):
            raise EngineError("this document is closed")
        return work(self.documents[document], **arguments)

    def stop(self):
        self.ended = True

    def do_counts(self, document):
        return {"lines": len(document[1])}

    def do_replace(self, document, what, new):
        count = sum(line.count(what) for line in document[1])
        document[1] = [line.replace(what, new) for line in document[1]]
        return count

    def do_save(self, document, path=None):
        if path is None:
            return  # nothing speaks against saving it where it was
        if path.suffix == ".tides":
            path.write_text("\n".join(document[1]), "utf-8")
        else:
            with path.open("w", encoding="utf-8", newline="") as file:
                csv.writer(file).writerows(line.split(" ", 1) for line in document[1])

    def do_close(self, document):
        document.clear()


class TideTables(Engine):
    """Makes tables of lists of tides."""

    name = "tidetables"
    title = "Tide Tables"
    opens = {".tides": "tides"}
    makes = {"tides": frozenset((".tides", ".csv"))}
    owns = frozenset((".tides",))

    def missing(self):
        return None

    def start(self, *, author, limit):
        return TideSession()


register(TideTables())
```

To save over the file that a document came from, `save` is first asked without a path: raise an
EngineError if that file must not be changed. Then, as always, it gets the path of a new file. That
takes the place of the old one only when it can be read whole.

After this, `officeduo.convert("june.tides", "june.csv")` works. A real program is better kept in a
process of its own, which can be ended when it hangs: `officeduo.engines.process.HelperSession` does
that, and both engines that ship with officeduo use it.

## An operation

An operation is something that a live document can do. It is a row in the table: a class with a
method, whose arguments are sent to the program. Beside it stands one file of functions for each
engine, with a function of the same name and the same arguments.

This adds bookmarks to text documents. The row, in `bookmarks.py`:

```python
from pathlib import Path

from officeduo.operations import Operations, register

HERE = Path(__file__).parent


@register
class Bookmarks(Operations):
    """Bookmarks in a text document."""

    kind = "text"
    helpers = {
        "libreoffice": HERE / "bookmarks_libreoffice.py",
        "msoffice": HERE / "bookmarks_msoffice.py",
    }

    def add_bookmark(self, name: str, at: str) -> list[str]:
        """Put a bookmark on the first place with these words; gives the names of all."""
        return self.ask("add_bookmark", name=name, at=at)
```

The function for LibreOffice, in `bookmarks_libreoffice.py`. `it.document` is the document as the
program gives it, here through UNO. A `Problem` is something that the caller can put right:

```python
from officeduo.helper.serve import Problem


def add_bookmark(it, name, at):
    search = it.document.createSearchDescriptor()
    search.SearchString = at
    place = it.document.findFirst(search)
    if place is None:
        raise Problem(f"the document has no words {at!r}")
    mark = it.document.createInstance("com.sun.star.text.Bookmark")
    mark.Name = name
    place.Text.insertTextContent(place, mark, True)
    return list(it.document.Bookmarks.ElementNames)
```

The function for Word, in `bookmarks_msoffice.py`, through COM:

```python
from officeduo.helper.serve import Problem


def add_bookmark(it, name, at):
    place = it.document.Content
    if not place.Find.Execute(at):
        raise Problem(f"the document has no words {at!r}")
    it.document.Bookmarks.Add(name, place)
    return [mark.Name for mark in it.document.Bookmarks]
```

After `import bookmarks`, every text document that `officeduo.live` opens has `add_bookmark`. These
two files run in the program's own Python: LibreOffice's can be as old as 3.9, and neither has your
packages. `officeduo.operations.check(Bookmarks)` lists what does not agree between the row and the
functions, without starting a program. Call it in a test.

Three rules: the name of a row must be new, an argument or a result is something that JSON can hold
(a path must be a `pathlib.Path`, so that it can be translated for Windows), and what is registered
after a session has started is not known to that session.

## From a package

To have your additions in the command too, put them in a package. This one has all of the above:

```
tidetools/
  pyproject.toml
  src/tidetools/__init__.py                  empty
  src/tidetools/tides.py                     the format
  src/tidetools/engine.py                    the engine
  src/tidetools/bookmarks.py                 the operation: its row,
  src/tidetools/bookmarks_libreoffice.py     and its functions
  src/tidetools/bookmarks_msoffice.py
```

The whole `pyproject.toml`:

```toml
[project]
name = "tidetools"
version = "0.1.0"
description = "Lists of tides for officeduo"
requires-python = ">=3.11"
dependencies = ["officeduo"]

[project.entry-points."officeduo.formats"]
tides = "tidetools.tides"

[project.entry-points."officeduo.engines"]
tidetables = "tidetools.engine"

[project.entry-points."officeduo.operations"]
bookmarks = "tidetools.bookmarks"

[tool.uv.sources]
officeduo = { path = "../officeduo" }

[build-system]
requires = ["uv_build>=0.12,<0.13"]
build-backend = "uv_build"
```

officeduo is not on PyPI, so `[tool.uv.sources]` says where its folder is. Without that line, uv would
look for the name on PyPI, where anybody could register it. Install both from their folders:

```sh
uv tool install ./officeduo --with ./tidetools
```

An entry point names a module. officeduo imports it when it first looks for a format, an engine or an
operation, and the module registers what it has, as in the examples. When it cannot be imported,
officeduo gives one warning that names it, and goes on without it.

## Holding yours to the contract

officeduo's own tests hold every format and every engine to the same behaviour, the examples of this
page included. You can do the same with yours: copy `tests/test_format_contract.py` or
`tests/test_engine_contract.py`, and add a sample of your own to the list at the top.
