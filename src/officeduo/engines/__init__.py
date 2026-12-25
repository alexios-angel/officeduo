"""Programs: which one opens a file."""

from __future__ import annotations

from officeduo import settings
from officeduo.engines.contract import Engine
from officeduo.engines.libreoffice import LibreOffice
from officeduo.engines.msoffice import MicrosoftOffice
from officeduo.errors import EngineError, OfficeError, told
from officeduo.registry import Registry

ENGINES: Registry[Engine] = Registry("engine", "officeduo.engines")


def register(engine: Engine) -> Engine:
    """Add a program, under its `name`."""
    needed = ("name", "title", "opens", "makes", "owns")
    lacks = [word for word in needed if not hasattr(engine, word)]
    if lacks:
        raise OfficeError(f"the engine {type(engine).__name__} does not say its {lacks[0]}")
    return ENGINES.register(engine.name, engine)


for _built_in in (MicrosoftOffice(), LibreOffice()):
    register(_built_in)


def choose(
    opens: str = "", makes: str = "", *, kind: str = "", engine: str | None = None
) -> Engine:
    """The program for a job: open files with one ending, or make a `kind`, and save it as another.

    It is the one asked for, else the one in the settings, else the one that owns the ending, else
    another that can do it. Raise EngineError, with the reason of each, when there is none.
    """
    asked = settings.load().engine or None if engine is None else engine
    found = ENGINES.values() if asked is None else [ENGINES[asked]]
    if asked is None:
        found.sort(key=lambda known: (opens or makes) not in known.owns)
    reasons = []
    for known in found:
        reason = _unable(known, opens, makes, kind) or why_missing(known)
        if reason is None:
            return known
        reasons.append(f"{known.title}: {reason}")
    raise EngineError("no program here can do this. " + ". ".join(reasons))


def why_missing(engine: Engine) -> str | None:
    """Why a program cannot be used here, also when the engine itself fails to say it."""
    try:
        return engine.missing()
    except Exception as error:  # one that others added can fail in any way
        return f"its engine is broken ({told(error)})"


def _unable(engine: Engine, opens: str, makes: str, kind: str) -> str | None:
    """Why a program cannot do a job, wherever it is installed."""
    if opens and opens not in engine.opens:
        return f"it cannot open {opens} files"
    kind = kind or engine.opens.get(opens, "")
    if kind not in engine.makes:
        return f"it has no {kind} documents"
    if makes and makes not in engine.makes[kind]:
        return f"it cannot make a {makes} file of a {kind} document"
    return None
