"""Settings, plug-ins, places and the layers of the package."""

import ast
from importlib.metadata import EntryPoint
from pathlib import Path

import pytest

import officeduo
from officeduo import places, settings
from officeduo.errors import OfficeError, PluginWarning
from officeduo.registry import Registry

SOURCE = Path(officeduo.__file__).parent


def project(folder, text):
    (folder / "pyproject.toml").write_text(f"[tool.officeduo]\n{text}\n")
    return folder


def test_settings_from_the_project_and_the_environment(tmp_path, monkeypatch):
    below = tmp_path / "a" / "b"
    below.mkdir(parents=True)
    project(tmp_path, 'author = "Ann"\ntimeout = 5\nmax-unpacked-mb = 10')
    assert settings.load(below) == settings.Settings("", "Ann", 5, 10)
    monkeypatch.setenv("OFFICEDUO_AUTHOR", "Ben")
    monkeypatch.setenv("OFFICEDUO_MAX_UNPACKED_MB", "7.5")
    assert settings.load(below) == settings.Settings("", "Ben", 5, 7.5)


@pytest.mark.parametrize(
    ("text", "message"),
    [
        ("colour = 1", "no setting 'colour'; the settings are engine, author, timeout, max-unp"),
        ("timeout = 0", "'timeout' must be a number above 0"),
        ("timeout = true", "must be a number"),
        ('timeout = "soon"', "must be a number"),
        ("author = 3", "'author' must be text"),
        ("author =", "cannot be read"),
    ],
)
def test_wrong_settings(tmp_path, text, message):
    with pytest.raises(OfficeError, match=message):
        settings.load(project(tmp_path, text))


@pytest.fixture
def plugins(tmp_path, monkeypatch):
    """A registry with three plug-ins, of which one works."""
    (tmp_path / "good_plugin.py").write_text("import shelf\nshelf.things.register('b', 2)\n")
    (tmp_path / "bad_plugin.py").write_text("raise RuntimeError('no wind')\n")
    (tmp_path / "shelf.py").write_text(
        "from officeduo.registry import Registry\nthings = Registry('thing', 'shelf.things')\n"
    )
    monkeypatch.syspath_prepend(tmp_path)
    (tmp_path / "leaving_plugin.py").write_text("raise SystemExit(3)\n")
    names = ("bad", "leaving", "good")
    found = [EntryPoint(n, f"{n}_plugin", "shelf.things") for n in names]
    monkeypatch.setattr("officeduo.registry.entry_points", lambda group: found)
    import shelf  # ty: ignore[import-not-found] this test has just written it

    return shelf.things


def test_a_broken_plugin_is_named_and_the_others_work(plugins):
    plugins.register("a", 1)
    with pytest.warns(PluginWarning) as said:
        assert plugins.values() == [1, 2]
    assert [str(warning.message) for warning in said] == [
        "the thing plug-in 'bad' (bad_plugin) cannot be used: RuntimeError: no wind",
        "the thing plug-in 'leaving' (leaving_plugin) cannot be used: SystemExit: 3",
    ]
    with pytest.raises(OfficeError, match="there is no thing 'c'; there are a, b"):
        plugins["c"]
    plugins.unregister("b")
    plugins.unregister("b")
    assert list(plugins) == ["a"]


def test_two_registries_share_nothing():
    first, second = Registry[int]("x", "none.x"), Registry[int]("x", "none.x")
    first.register("a", 1)
    assert list(second) == []


@pytest.mark.parametrize(("number", "text"), [(1, "A"), (26, "Z"), (27, "AA"), (16384, "XFD")])
def test_columns_both_ways(number, text):
    assert places.letters(number) == text
    assert places.column_of(text) == number


@pytest.mark.parametrize(
    ("at", "found"),
    [
        ("Data!B2", ("Data", (2, 2, 2, 2))),
        ("data!C3:A1", ("Data", (1, 1, 3, 3))),
        ("$B$2", ("Data", (2, 2, 2, 2))),
        ("'It''s!'!A1", ("It's!", (1, 1, 1, 1))),
        ("It's!", ("It's!", None)),
    ],
)
def test_places(at, found):
    name, area = places.find(at, ["Data", "It's!"])
    assert (name, area and tuple(area)[1:]) == found


@pytest.mark.parametrize("at", ["Nothing!A1", "Data!A0", "Data!XFE1", "Data!A1048577", "Data!B2:C"])
def test_no_such_place(at):
    with pytest.raises(OfficeError):
        places.find(at, ["Data"])


def test_colours():
    assert places.colour("#1F6FB2") == (0x1F, 0x6F, 0xB2)
    with pytest.raises(OfficeError):
        places.colour("red")


LAYERS = [  # each may import from its own and from the later ones
    {"cli", "__main__"},
    {"__init__"},
    {"engines"},
    {"operations"},
    {"formats"},
    {"settings", "registry", "places"},
    {"errors"},
]


def imported(path):
    """The parts of officeduo that a module imports, by their first name."""
    for node in ast.walk(ast.parse(path.read_text("utf-8"))):
        if isinstance(node, ast.ImportFrom) and node.level:
            raise AssertionError(f"{path} has a relative import")
        if isinstance(node, ast.ImportFrom) and node.module == "officeduo":
            names = [alias.name for alias in node.names]
            yield from (
                n if (SOURCE / n).exists() or (SOURCE / f"{n}.py").exists() else "__init__"
                for n in names
            )
        elif (
            isinstance(node, ast.ImportFrom)
            and node.module
            and node.module.startswith("officeduo.")
        ):
            yield node.module.split(".")[1]
        elif isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name.partition(".")[0] == "officeduo":
                    yield [*alias.name.split("."), "__init__"][1]


def test_modules_import_downwards_only():
    rank = {name: number for number, layer in enumerate(LAYERS) for name in layer}
    for path in SOURCE.rglob("*.py"):
        top = path.relative_to(SOURCE).parts[0].removesuffix(".py")
        if top == "helper":
            assert set(imported(path)) <= {"helper"}, f"{path} runs where officeduo is not"
            continue
        for name in imported(path):
            assert rank[name] >= rank[top], f"{path} imports {name}, which is above it"


def test_no_module_is_too_long():
    for path in SOURCE.rglob("*.py"):
        assert len(path.read_text("utf-8").splitlines()) <= 400, path


def test_a_wrong_import_would_be_seen(tmp_path):
    (tmp_path / "x.py").write_text("import officeduo.engines\nfrom officeduo import places, Docx\n")
    assert list(imported(tmp_path / "x.py")) == ["engines", "places", "__init__"]
