"""Named things that other packages can add to: formats, engines, operations."""

from __future__ import annotations

import warnings
from collections.abc import Iterator
from importlib.metadata import EntryPoint, entry_points
from typing import Generic, TypeVar

from officeduo.errors import OfficeError, PluginWarning, told

T = TypeVar("T")


class Registry(Generic[T]):
    """Things by name. What comes with the package is registered the same way as what others add."""

    def __init__(self, what: str, group: str) -> None:
        """`what` is the word for messages, `group` the name of the entry points."""
        self.what, self.group = what, group
        self._things: dict[str, T] = {}
        self._asked = False

    def register(self, name: str, thing: T) -> T:
        """Add a thing, or put it in place of the one that has this name."""
        self._things[name] = thing
        return thing

    def unregister(self, name: str) -> None:
        """Take a thing out again. Nothing happens when it is not there."""
        self._things.pop(name, None)

    def __getitem__(self, name: str) -> T:
        """Give the thing with this name, or raise OfficeError with the names there are."""
        self._ask_plugins()
        if name not in self._things:
            known = ", ".join(self._things)
            raise OfficeError(f"there is no {self.what} {name!r}; there are {known}")
        return self._things[name]

    def __iter__(self) -> Iterator[str]:
        """Give every name."""
        self._ask_plugins()
        return iter(list(self._things))

    def values(self) -> list[T]:
        """Every thing, in the order in which they were added."""
        return [self[name] for name in self]

    def _ask_plugins(self) -> None:
        """Load the entry points of installed packages, once."""
        if self._asked:
            return
        self._asked = True
        for entry in entry_points(group=self.group):
            self._load(entry)

    def _load(self, entry: EntryPoint) -> None:
        """Import what an entry point names. Its module registers things; a broken one is named."""
        try:
            entry.load()
        except (Exception, SystemExit) as error:  # it must not stop the others
            what = f"the {self.what} plug-in {entry.name!r} ({entry.value})"
            words = f"{what} cannot be used: {told(error)}"
            warnings.warn(words, PluginWarning, stacklevel=2)
