"""The settings: `[tool.officeduo]` in the nearest pyproject.toml, and environment variables."""

from __future__ import annotations

import os
import tomllib
from dataclasses import dataclass, fields
from pathlib import Path
from typing import Any

from officeduo.errors import OfficeError


@dataclass(frozen=True)
class Settings:
    """What a project can set. An environment variable (OFFICEDUO_ENGINE and so on) wins."""

    engine: str = ""
    """The program to use when none is asked for; empty: the one that owns the format."""
    author: str = "officeduo"
    """The label on comments and tracked changes. It proves nothing about who made them."""
    timeout: float = 90
    """Seconds to wait for one answer of a program."""
    max_unpacked_mb: float = 1024
    """The most that a file may unpack to, in megabytes."""


def load(folder: Path | None = None) -> Settings:
    """Read the settings that hold in a folder (the current one when none is given)."""
    names = {field.name.replace("_", "-"): field for field in fields(Settings)}
    given = _from_project(folder or Path.cwd())
    for name in given:
        if name not in names:
            known = ", ".join(names)
            raise OfficeError(f"[tool.officeduo] has no setting {name!r}; the settings are {known}")
    for field in names.values():
        value = os.environ.get(f"OFFICEDUO_{field.name.upper()}")
        if value is not None:
            given[field.name.replace("_", "-")] = value
    return Settings(
        **{names[name].name: _checked(name, names[name].default, v) for name, v in given.items()}
    )


def _from_project(folder: Path) -> dict[str, Any]:
    for place in (folder, *folder.parents):
        file = place / "pyproject.toml"
        if file.is_file():
            try:
                return dict(
                    tomllib.loads(file.read_text("utf-8")).get("tool", {}).get("officeduo", {})
                )
            except (tomllib.TOMLDecodeError, UnicodeDecodeError) as error:
                raise OfficeError(f"{file} cannot be read: {error}") from None
    return {}


def _checked(name: str, default: Any, value: Any) -> Any:
    """A value as the kind of thing the setting is."""
    if isinstance(default, str):
        if isinstance(value, str):
            return value
        raise OfficeError(f"the setting {name!r} must be text, not {value!r}")
    try:
        number = float(value)
    except (TypeError, ValueError):
        number = 0
    if isinstance(value, bool) or not 0 < number < float("inf"):
        raise OfficeError(f"the setting {name!r} must be a number above 0, not {value!r}")
    return number
