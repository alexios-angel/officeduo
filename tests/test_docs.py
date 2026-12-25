"""What the documents say is true: their examples run, and nothing is left out of them."""

import os
import re
import shlex
import subprocess
import sys
import tomllib
from dataclasses import fields
from pathlib import Path

import pytest
from packages import docx, para, xlsx
from tides import blocks, example

import officeduo
from officeduo.cli import main, parser
from officeduo.formats import FORMATS
from officeduo.operations import TABLES, rows
from officeduo.settings import Settings

ROOT = Path(__file__).parent.parent
README = (ROOT / "README.md").read_text("utf-8")
GUIDE = (ROOT / "docs" / "extending.md").read_text("utf-8")
IN_PROGRAMS = ("convert", "images")
COMMANDS = [
    line
    for block in re.findall(r"^```sh\n(.*?)^```$", README, re.S | re.M)
    for line in block.splitlines()
    if line.startswith("officeduo ")
]


@pytest.fixture
def files(tmp_path):
    """The files that the examples name, in the current folder."""
    return make_files(tmp_path)


def make_files(tmp_path):
    words = ("We saw 12 boats last spring.", "They rose in teh bay.")
    docx(tmp_path / "report.docx", *map(para, words))
    docx(tmp_path / "old.docx", para(words[0]), para("They fell in teh bay."))
    xlsx(tmp_path / "boats.xlsx")
    return tmp_path


def table(first):
    """The rows of the table in the README whose first heading is this, without the headings."""
    lines = (
        README[README.index(f"\n| {first} |".replace("|  |", "| |")) + 1 :]
        .partition("\n\n")[0]
        .splitlines()
    )
    return [[cell.strip() for cell in line.strip("|").split("|")] for line in lines[2:]]


def named(text):
    return set(re.findall(r"`([^`]+)`", text))


def test_the_commands_of_the_readme(files, capsys):
    shown = [line for line in COMMANDS if shlex.split(line)[1] not in IN_PROGRAMS]
    assert len(shown) == 7
    for line in shown:  # one after the other, as somebody may type them
        code = main(shlex.split(line)[1:])
        said = capsys.readouterr()
        assert (code, said.err) == ("compare" in line, ""), line
        assert said.out


@pytest.mark.libreoffice
def test_the_commands_of_the_readme_that_need_a_program(files, monkeypatch):
    monkeypatch.setenv("OFFICEDUO_ENGINE", "libreoffice")
    (line,) = [line for line in COMMANDS if shlex.split(line)[1] in IN_PROGRAMS]
    assert main(shlex.split(line)[1:]) == 0
    assert {path.name for path in (files / "out").iterdir()} == {"report.pdf", "boats.pdf"}


def test_the_python_of_the_readme(files):
    first, _ = blocks(ROOT / "README.md")
    exec(first, {})
    checked = officeduo.Docx("checked.docx")
    assert checked.text.startswith("We saw 12 boats in May.")
    assert (len(checked.changes), len(checked.comments)) == (2, 1)
    assert officeduo.Xlsx("boats.xlsx").formulas("Data!C5") == [["=B5*2"]]


@pytest.mark.libreoffice
def test_the_python_of_the_readme_that_needs_a_program(files, monkeypatch):
    monkeypatch.setenv("OFFICEDUO_ENGINE", "libreoffice")
    _, second = blocks(ROOT / "README.md")
    exec(second, {})
    assert officeduo.Xlsx("boats.xlsx").read("Data!B2:C2") == [[15, 225]]
    assert (files / "pages" / "report-1.png").exists()


def test_every_command_is_in_the_readme():
    (commands,) = [action for action in parser()._actions if action.choices]
    assert {named(row[0]).pop() for row in table("Command")} == set(commands.choices or ())


def test_every_ability_is_in_the_readme():
    names = ("Docx", "Xlsx", "Pptx", "Odt", "Ods", "Odp")
    for words, *marks in table(""):
        for name, mark in zip(names, marks, strict=True):
            for method in named(words):
                assert hasattr(getattr(officeduo, name), method) is bool(mark), (name, method)


def test_every_operation_is_in_the_readme():
    listed = {row[0]: named(row[1]) for row in table("Kind")}
    ours = [group for group in TABLES.values() if group.__module__.startswith("officeduo.")]
    found = {group.kind or "every kind": set(rows(group)) for group in ours}
    found["text"].add("tracking")
    assert listed == found


def test_every_setting_is_in_the_readme():
    settings = [(field.name.replace("_", "-"), field.name.upper()) for field in fields(Settings)]
    assert [(named(row[0]).pop(), named(row[1]).pop()) for row in table("Setting")] == [
        (name, f"OFFICEDUO_{variable}") for name, variable in settings
    ]
    (block,) = re.findall(r"^```toml\n(.*?)^```$", README, re.S | re.M)
    assert list(tomllib.loads(block)["tool"]["officeduo"]) == [name for name, _ in settings]


def test_every_link_leads_somewhere():
    for page in (*ROOT.glob("*.md"), *(ROOT / "docs").glob("*.md")):
        text = page.read_text("utf-8")
        for target in re.findall(r"\]\((?!https?://)([^)#]+)", text):
            assert (page.parent / target).exists(), f"{page.name}: {target}"
    for file in re.findall(r"`(tests/\S+\.py)`", (ROOT / "CONTRIBUTING.md").read_text("utf-8")):
        assert (ROOT / file).is_file()


# a package with additions


@pytest.fixture
def package(tmp_path):
    """The package that the guide describes, in the state in which an installer leaves it."""
    (settings,) = re.findall(r"^```toml\n(.*?)^```$", GUIDE, re.S | re.M)
    project = tomllib.loads(settings)["project"]
    (tree,) = re.findall(r"^```\n(tidetools/.*?)^```$", GUIDE, re.S | re.M)
    files = re.findall(r"src/tidetools/(\w+)\.py", tree)
    words = {
        "__init__": None,
        "tides": "class Tides(",
        "engine": "class TideTables",
        "bookmarks": "class Bookmarks",
        "bookmarks_libreoffice": "createSearchDescriptor",
        "bookmarks_msoffice": "Bookmarks.Add",
    }
    assert files == list(words)
    folder = tmp_path / "site"
    (folder / "tidetools").mkdir(parents=True)
    for name, word in words.items():
        (folder / "tidetools" / f"{name}.py").write_text(example(word) if word else "", "utf-8")
    facts = folder / f"{project['name']}-{project['version']}.dist-info"
    facts.mkdir()
    (facts / "METADATA").write_text(f"Name: {project['name']}\nVersion: {project['version']}\n")
    lines = []
    for group, entries in project["entry-points"].items():
        lines += [f"[{group}]", *(f"{name} = {module}" for name, module in entries.items())]
    (facts / "entry_points.txt").write_text("\n".join(lines))
    return folder


def run(folder, *arguments):
    done = subprocess.run(
        [sys.executable, "-m", "officeduo", *arguments],
        capture_output=True,
        env={**os.environ, "PYTHONPATH": str(folder)},
        encoding="utf-8",
        timeout=60,
        check=False,
    )
    return done.returncode, done.stdout, done.stderr


def test_a_package_adds_to_the_command(package, tmp_path):
    (tmp_path / "june.tides").write_text("04:10 high at the pier")
    assert "tidetables: Tide Tables, can be used" in run(package, "engines")[1]
    code, out, err = run(package, "text", "june.tides")
    assert (code, out, err) == (0, "high at the pier\n", "")
    assert run(package, "convert", "june.tides", "--to", "csv")[0] == 0
    assert (tmp_path / "june.csv").read_text("utf-8") == "04:10,high at the pier\n"


def test_a_package_that_is_broken_does_not_stop_the_command(package, files):
    (package / "tidetools" / "tides.py").write_text("raise RuntimeError('no\\nmoon')")
    code, out, err = run(package, "text", "report.docx")
    assert (code, out.startswith("We saw")) == (0, True)
    assert err == (
        "officeduo: warning: the format plug-in 'tides' (tidetools.tides) cannot be used: "
        "RuntimeError: no moon\n"
    )


def test_the_guide_names_every_extension_point():
    from officeduo.engines import ENGINES

    for registry in (FORMATS, ENGINES, TABLES):
        assert f'[project.entry-points."{registry.group}"]' in GUIDE
