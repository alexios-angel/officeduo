"""Many small edits of made-up documents: whatever is not replaced stays, and stays in its place.

`uv run pytest -m slow` makes more of them.
"""

import random
import re
from itertools import groupby

import pytest
from made_up import (
    Token,
    bare,
    copies_agree,
    edit_docx,
    make_docx,
    make_odt,
    make_pptx,
    read_docx,
    read_odt,
    read_pptx,
    settle_docx,
    settle_odt,
)

import officeduo
from officeduo.errors import OfficeError
from officeduo.formats.abilities import Changes

MANY = pytest.param(range(10_000, 13_000), marks=pytest.mark.slow)
SEEDS = [range(300), MANY]
FEWER = [range(100), MANY]


# the edits


def said(tokens):
    return "".join(token.value for token in tokens if token.kind != "thing")


def survives(tokens, new):
    """Whether the page numbers among some letters are in the new words too, in their order."""
    at = 0
    for field, letters in groupby(tokens, lambda token: token.kind == "page" and token.look):
        number = said(letters)
        if field and (at := new.find(number, at) + len(number)) < len(number):
            return False
    return True


def in_a_page(tokens, at):
    """Whether a place is between two letters of one page number."""
    two = tokens[at - 1 : at + 1] if at else []
    return len(two) == 2 and two[0].kind == two[1].kind == "page" and two[0].look == two[1].look


def check(before, after, old, new, *, looks):
    """Compare a paragraph before and after a replacement; gives how many places had to change."""
    places = [n for n, token in enumerate(before) if token.kind != "thing"]
    count = done = at = 0
    for match in re.finditer(re.escape(old), said(before)):
        first, last = places[match.start()], places[match.end() - 1] + 1
        assert after[at : at + first - done] == before[done:first]
        at, done = at + first - done, last
        gone = before[first:last]
        if in_a_page(before, first) or in_a_page(before, last) or not survives(gone, new):
            assert after[at : at + len(gone)] == gone
            at += len(gone)
            continue
        things = [token for token in gone if token.kind == "thing"]
        came = after[at : at + len(new) + len(things)]
        at, count = at + len(came), count + 1
        assert said(came) == new
        assert [token for token in came if token.kind == "thing"] == things
        assert [t for t in came if t.kind == "page"] == [t for t in gone if t.kind == "page"]
        for sign in {token.value for token in gone if token.kind == "sign"}:
            stays = [token for token in gone if token.kind == "sign" and token.value == sign]
            if len(stays) <= new.count(sign):
                assert all(token in came for token in stays)
        if looks and all(token.kind in ("letter", "thing") for token in gone + came):
            assert {t.look for t in came if t.kind == "letter"} <= {gone[0].look}
    assert after[at:] == before[done:]
    return count


def choose(rng, lines):
    """Some words that are there, and others for them."""
    text = said(rng.choice([line for line in lines if said(line)] or [[Token("letter", "a")]]))
    start = rng.randrange(len(text))
    old = text[start : start + rng.randint(1, 9)]
    if rng.random() < 0.5:
        old = rng.choice(re.findall(r"\w+", text) or [old])
    others = (
        "X",
        "",
        "spring tide",
        f"{old}s",
        f"q{old}",
        f"{old[:-1]}Z",
        old.upper(),
        "a  b",
        "m\tn",
        f"{old}\n",
        f"\t{old}",
    )
    return old, rng.choice([new for new in others if new != old])


FORMATS = {
    "docx": (make_docx, read_docx, settle_docx),
    "odt": (make_odt, read_odt, settle_odt),
    "pptx": (make_pptx, read_pptx, None),
}


@pytest.mark.parametrize("seeds", SEEDS)
@pytest.mark.parametrize("kind", FORMATS)
def test_only_the_words_change(tmp_path, kind, seeds):
    make, tokens, settle = FORMATS[kind]
    for seed in seeds:
        rng = random.Random(seed)
        document = make(rng, tmp_path / f"a.{kind}")
        before = tokens(document)
        old, new = choose(rng, before)
        if kind == "pptx":
            new = new.replace("\t", " ")
        try:
            tries = [(document, None)]
            if settle:
                twin = officeduo.open(document.path)
                assert isinstance(twin, Changes)
                with twin.tracking():
                    marked = twin.replace(old, new)
                tries += [(twin, True), (twin, False)]
            count = document.replace(old, new)
            for changed, accept in tries:
                after = (
                    settle(changed, accept) if settle and accept is not None else tokens(changed)
                )
                if accept is False:
                    assert after == before
                    continue
                assert len(after) == len(before)
                pairs = zip(before, after, strict=True)
                wanted = sum(check(a, b, old, new, looks=accept is None) for a, b in pairs)
                assert wanted == (count if accept is None else marked)
                if kind == "docx":
                    copies_agree(changed)
        except AssertionError as error:
            raise AssertionError(f"seed {seed}: {old!r} -> {new!r}: {error}") from error


@pytest.mark.parametrize("seeds", FEWER)
def test_an_earlier_version_comes_back(tmp_path, seeds):
    refused = 0
    for seed in seeds:
        rng = random.Random(seed)
        document = make_docx(rng, tmp_path / "old.docx")
        old = read_docx(document)
        for _ in range(rng.randint(1, 3)):
            edit_docx(rng, document.body)
        document = officeduo.Docx(document.save(tmp_path / "new.docx"))
        new = read_docx(document)
        try:
            document.mark_changes(tmp_path / "old.docx")
        except OfficeError as error:
            assert "cannot be brought back" in str(error)
            refused += 1
            continue
        copies_agree(document)
        assert settle_docx(document, True) == new, f"accepted, seed {seed}"
        assert bare(settle_docx(document, False)) == bare(old), f"rejected, seed {seed}"
    assert refused < len(seeds) / 5
