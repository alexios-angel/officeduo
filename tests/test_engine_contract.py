"""What every engine must do: those that ship, and the one of docs/extending.md."""

import re
from typing import ClassVar

import pytest
from tides import example

import officeduo
from officeduo.engines import ENGINES, choose
from officeduo.engines import register as register_engine
from officeduo.engines.contract import Engine
from officeduo.errors import EngineError
from officeduo.operations import HELPER, TABLES, Operations, check, register


@pytest.fixture(autouse=True, scope="module")
def outside():
    exec(example("class TideTables"), {})
    yield
    ENGINES.unregister("tidetables")


@pytest.fixture(
    params=[
        "tidetables",
        pytest.param("libreoffice", marks=pytest.mark.libreoffice),
        pytest.param("msoffice", marks=pytest.mark.msoffice),
    ]
)
def engine(request):
    return ENGINES[request.param]


@pytest.mark.parametrize("name", ["tidetables", "libreoffice", "msoffice"])
def test_it_says_what_it_can(name):
    engine = ENGINES[name]
    assert engine.name == name
    assert engine.title
    assert set(engine.opens.values()) == set(engine.makes)
    assert engine.owns <= set(engine.opens)
    endings = {*engine.opens, *(ending for made in engine.makes.values() for ending in made)}
    assert all(re.fullmatch(r"\.[a-z0-9]+", ending) for ending in endings)
    reason = engine.missing()
    assert reason is None or (reason and "\n" not in reason)


def test_a_session(engine, tmp_path):
    session = engine.start(author="Ann", limit=60)
    try:
        for kind, endings in engine.makes.items():
            first, second = session.new(kind), session.new(kind)
            assert first != second
            path = tmp_path / f"{kind}{sorted(endings & engine.owns)[0]}"
            session.ask("save", first, path=path)
            assert path.is_file()
            session.ask("close", first)  # Microsoft Office opens no file twice
            again = session.open(path)
            assert session.ask("counts", again)
            assert session.ask("replace", again, what="whale", new="x") == 0
            session.ask("close", again)
            with pytest.raises(EngineError):
                session.ask("counts", again)
            with pytest.raises(EngineError):
                session.ask("sing", second)
            assert session.ask("counts", second)
    finally:
        session.stop()
    session.stop()
    with pytest.raises(EngineError):
        session.new(kind)


def test_the_example_converts(tmp_path):
    (tmp_path / "june.tides").write_text("04:10 high at the pier\n16:40 low")
    made = officeduo.convert(tmp_path / "june.tides", tmp_path / "june.csv")
    assert made.read_text() == "04:10,high at the pier\n16:40,low\n"
    with officeduo.live(tmp_path / "june.tides") as tides:
        assert tides.replace("high", "low") == 1
        assert tides.counts == {"lines": 2}
        tides.save()
    assert "low at the pier" in (tmp_path / "june.tides").read_text()


# which engine


class Known:
    """Both real engines, with a say in whether they are here."""

    def __init__(self, monkeypatch):
        self.patch = monkeypatch
        self.missing(libreoffice=None, msoffice=None)

    def missing(self, **reasons):
        for name, reason in reasons.items():
            self.patch.setattr(type(ENGINES[name]), "missing", lambda self, reason=reason: reason)


@pytest.fixture
def known(monkeypatch):
    return Known(monkeypatch)


def test_the_one_asked_for_then_the_setting_then_the_owner(known, monkeypatch):
    assert choose(".docx").name == "msoffice"
    assert choose(".odt").name == "libreoffice"
    assert choose(".docx", engine="libreoffice").name == "libreoffice"
    monkeypatch.setenv("OFFICEDUO_ENGINE", "libreoffice")
    assert choose(".docx").name == "libreoffice"
    assert choose(".odt", engine="msoffice").name == "msoffice"


def test_another_one_when_the_owner_is_not_here(known):
    known.missing(msoffice="it runs only on Windows")
    assert choose(".docx").name == "libreoffice"
    known.missing(libreoffice="it was not found")
    with pytest.raises(EngineError) as error:
        choose(".docx")
    assert "Microsoft Office: it runs only on Windows. LibreOffice: it was" in str(error.value)


def test_a_job_that_no_program_does(known):
    with pytest.raises(EngineError, match=r"LibreOffice: it cannot open \.pages files"):
        choose(".pages")
    with pytest.raises(EngineError, match=r"cannot make a \.csv file of a text document"):
        choose(".docx", ".csv")
    with pytest.raises(officeduo.OfficeError, match="there is no engine 'word'; there are"):
        choose(".docx", engine="word")
    assert choose(".docx", ".txt").name == "libreoffice"


# the table


def test_the_built_in_groups_agree_with_the_helpers():
    groups = [table for table in TABLES.values() if table.__module__.startswith("officeduo.")]
    assert len(groups) == 4
    for table in groups:
        assert set(table.helpers) == {"libreoffice", "msoffice"}
        assert check(table) == []


def test_a_wrong_group_is_described(tmp_path):
    (tmp_path / "rows.py").write_text(
        "def one(it, a, b=1): ...\ndef extra(it): ...\ndef _own(it): ...\n"
    )

    class Wrong(Operations):
        helpers: ClassVar = {"libreoffice": tmp_path / "rows.py"}

        def one(self, a, b=2): ...
        def two(self): ...

    needed = "'a': 'needed'"
    assert check(Wrong) == [
        f"libreoffice: one takes {{{needed}, 'b': 1}}, and the table says {{{needed}, 'b': 2}}",
        "libreoffice: rows.py has no function two",
        "libreoffice: rows.py has extra, which Wrong has not",
    ]


def test_a_name_can_be_taken_only_once():
    class More(Operations):
        kind = "text"

        def save(self): ...

    with pytest.raises(officeduo.OfficeError, match="DocumentOperations has save already"):
        register(More)


def test_every_row_says_what_it_does():
    from officeduo.operations import rows

    for table in TABLES.values():
        for name in rows(table):
            assert getattr(table, name).__doc__, name
    assert HELPER.is_dir()


@pytest.fixture
def bookmarks(tmp_path, monkeypatch):
    """The example with an operation, in the files that the page names."""
    for name, word in {
        "bookmarks": "class Bookmarks",
        "bookmarks_libreoffice": "createSearchDescriptor",
        "bookmarks_msoffice": "Bookmarks.Add",
    }.items():
        (tmp_path / f"{name}.py").write_text(example(word))
    monkeypatch.syspath_prepend(tmp_path)
    monkeypatch.delitem(__import__("sys").modules, "bookmarks", raising=False)
    yield __import__("bookmarks").Bookmarks
    TABLES.unregister("Bookmarks")


def test_the_example_agrees_with_its_helpers(bookmarks):
    assert check(bookmarks) == []


@pytest.mark.parametrize(
    "name",
    [
        pytest.param("libreoffice", marks=pytest.mark.libreoffice),
        pytest.param("msoffice", marks=pytest.mark.msoffice),
    ],
)
def test_the_example_in_a_program(bookmarks, name):
    with officeduo.session(name) as office:
        paper = office.new("text")
        paper.add_paragraph("Boats in the bay")
        assert paper.add_bookmark("harbour", at="the bay") == ["harbour"]
        with pytest.raises(EngineError, match="no words 'whale'"):
            paper.add_bookmark("x", at="whale")


def test_an_engine_from_outside_that_fails_is_named_and_the_others_work(known, tmp_path):
    class Broken(Engine):
        name, title = "broken", "Broken Office"
        opens: ClassVar = {".odt": "text"}
        makes: ClassVar = {"text": frozenset((".odt",))}
        owns = frozenset((".odt",))

        def missing(self):
            raise ValueError("no wind")

        def start(self, *, author, limit):
            raise ValueError("no sail")

    register_engine(Broken())
    try:
        assert choose(".odt").name == "libreoffice"
        known.missing(libreoffice="gone", msoffice="gone")
        with pytest.raises(EngineError, match=r"Broken Office: .* \(ValueError: no wind\)"):
            choose(".odt")
        known.patch.setattr(Broken, "missing", lambda self: None)
        with pytest.raises(EngineError, match="Broken Office did not start: ValueError: no sail"):
            officeduo.session("broken").new("text")
    finally:
        ENGINES.unregister("broken")
    del Broken.owns
    with pytest.raises(officeduo.OfficeError, match="Broken does not say its owns"):
        register_engine(Broken())
