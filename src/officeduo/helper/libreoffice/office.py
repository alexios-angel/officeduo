"""LibreOffice itself: start it without a window, open documents, end it."""

from __future__ import annotations

import datetime
import os
import re
import shutil
import subprocess
import time
from contextlib import suppress
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException

from officeduo.helper.serve import Office, Problem

INCH = 2540  # LibreOffice counts in hundredths of a millimetre
FACTORY = {"text": "swriter", "spreadsheet": "scalc", "presentation": "simpress"}
_START, _STOP = 80.0, 15.0  # seconds
_FLAGS = ("--headless", "--norestore", "--nologo", "--nodefault")
_NO_JAVA = "-env:UNO_JAVA_JFW_ENV_JREHOME=true"  # a new profile looks for Java for 10 seconds
_SETTINGS = {
    ("Office.Common/Security/Scripting", "DisableMacrosExecution"): "true",
    ("Office.Common/Security/Scripting", "BlockUntrustedRefererLinks"): "true",
    ("Office.Common/Misc", "FirstRun"): "false",
}


def start(options: Any) -> LibreOffice:
    """Start LibreOffice with a profile folder of its own."""
    return LibreOffice(options.program, options.profile, options.author, options.sockets)


class LibreOffice(Office):
    """LibreOffice without a window."""

    title = "LibreOffice"

    def __init__(self, program: str, profile: str, author: str, sockets: list[str]) -> None:
        """Start the program, and wait until it answers."""
        super().__init__()
        self.profile, self.sockets = Path(profile), sockets
        _write_settings(self.profile, author)
        pipe = self.profile.name
        where = f"-env:UserInstallation={url(profile)}"
        accept = f"--accept=pipe,name={pipe};urp;"
        self.process = subprocess.Popen(
            [program, *_FLAGS, accept, where, _NO_JAVA],
            stdin=subprocess.DEVNULL,
            env={**os.environ, "TMPDIR": profile},  # what is left there goes with the profile
        )
        self.context = self._connect(pipe)
        self.desktop = self.create("com.sun.star.frame.Desktop")

    def _connect(self, pipe: str) -> Any:
        here = uno.getComponentContext()
        name = "com.sun.star.bridge.UnoUrlResolver"
        resolver = here.ServiceManager.createInstanceWithContext(name, here)
        end = time.monotonic() + _START
        while True:
            try:
                return resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            except NoConnectException:
                if self.process.poll() is not None:
                    code = self.process.returncode
                    raise Problem(f"LibreOffice ended at once, with exit code {code}") from None
                if time.monotonic() > end:
                    raise Problem(f"LibreOffice did not start in {_START:.0f} seconds") from None
                time.sleep(0.05)

    def open(self, path: str) -> Any:
        """Open a document. Its macros never run, and its links are not followed."""
        never = uno.getConstantByName("com.sun.star.document.MacroExecMode.NEVER_EXECUTE")
        csv = {"FilterName": "Text - txt - csv (StarCalc)", "FilterOptions": "44,34,76,1"}
        more = csv if path.lower().endswith(".csv") else {}
        how = options(Hidden=True, MacroExecutionMode=never, UpdateDocMode=0, **more)
        document = self.desktop.loadComponentFromURL(url(path), "_blank", 0, how)
        if document is None:
            raise Problem(f"LibreOffice cannot open {Path(path).name}")
        return document

    def new(self, kind: str) -> Any:
        """Make an empty document."""
        address = f"private:factory/{FACTORY[kind]}"
        return self.desktop.loadComponentFromURL(address, "_blank", 0, options(Hidden=True))

    def stop(self) -> None:
        """Close the documents without saving, and end the program."""
        for document in self.documents.values():
            with suppress(Exception):  # it is gone already
                document.close(True)
        with suppress(Exception):  # the connection breaks when the program goes
            self.desktop.terminate()
        try:
            self.process.wait(_STOP)
        except subprocess.TimeoutExpired:
            self.give_up()
        self._clean()

    def give_up(self) -> None:
        """Clean first: ending the group ends the helper too."""
        self._clean()
        super().give_up()

    def _clean(self) -> None:
        shutil.rmtree(self.profile, ignore_errors=True)
        for socket in self.sockets:
            with suppress(FileNotFoundError):
                Path(socket).unlink()

    def reason(self, error: BaseException) -> str:
        """UNO's own words, without the long name of its error."""
        said = str(getattr(error, "Message", "") or error)
        if "0x4c0c" in said:  # the code for a file that is in use
            return "the file is open in another program, or must not be changed"
        return re.sub(r"(^|\s)at \S*\.cxx:\d+", "", said).strip()

    # for the functions

    def create(self, service: str) -> Any:
        """A UNO service by its name."""
        return self.context.ServiceManager.createInstanceWithContext(service, self.context)

    def menu(self, document: Any, command: str, **values: Any) -> None:
        """Do what a menu entry does."""
        frame, helper = document.CurrentController.Frame, "com.sun.star.frame.DispatchHelper"
        self.create(helper).executeDispatch(frame, f".uno:{command}", "", 0, options(**values))

    def sign(self, author: str) -> None:
        """Set the name that LibreOffice puts on what it makes. It is that of its own profile."""
        provider = self.create("com.sun.star.configuration.ConfigurationProvider")
        access = provider.createInstanceWithArguments(
            "com.sun.star.configuration.ConfigurationUpdateAccess",
            options(nodepath="/org.openoffice.UserProfile/Data"),
        )
        access.setPropertyValue("givenname", author)
        access.commitChanges()


def _write_settings(profile: Path, author: str) -> None:
    """Fill a new profile: no macros, nothing from the network, and who signs."""
    settings = {**_SETTINGS, ("UserProfile/Data", "givenname"): escape(author)}
    items = "".join(
        f'<item oor:path="/org.openoffice.{path}"><prop oor:name="{name}" oor:op="fuse">'
        f"<value>{value}</value></prop></item>"
        for (path, name), value in settings.items()
    )
    (profile / "user").mkdir(parents=True, exist_ok=True)
    (profile / "user" / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<oor:items xmlns:oor="http://openoffice.org/2001/registry">{items}</oor:items>',
        "utf-8",
    )


def options(**values: Any) -> tuple[Any, ...]:
    """Options as UNO wants them."""
    return tuple(PropertyValue(Name=name, Value=value) for name, value in values.items())


def url(path: str) -> str:
    """A path as UNO wants it."""
    return Path(path).as_uri()  # it knows names that are not UTF-8, and UNO does not


def each(held: Any) -> Any:
    """What is in a UNO collection, whichever way it is offered."""
    if not hasattr(held, "Count"):
        walk = held if hasattr(held, "nextElement") else held.createEnumeration()
        while walk.hasMoreElements():
            yield walk.nextElement()
    else:
        for number in range(held.Count):
            yield held.getByIndex(number)


def address(cells: Any) -> str:
    """Cells as people write them: "B2:C3"."""
    return cells.AbsoluteName.rpartition(".")[2].replace("$", "")


def position(document: Any, place: Any) -> tuple[int, int, int]:
    """Where some words are: the page, and the place on it."""
    cursor = document.CurrentController.ViewCursor
    cursor.gotoRange(place.Start, False)
    return cursor.Page, cursor.Position.Y, cursor.Position.X


def date(moment: Any) -> str:
    """A UNO time as "2026-01-31T10:20:30"; empty when there is none."""
    if moment is None or not moment.Year:
        return ""
    day = (moment.Year, moment.Month, moment.Day, moment.Hours, moment.Minutes, moment.Seconds)
    return datetime.datetime(*day).isoformat()


def now() -> Any:
    """The real time, for UNO."""
    moment, made = datetime.datetime.now(), uno.createUnoStruct("com.sun.star.util.DateTime")
    made.Year, made.Month, made.Day = moment.year, moment.month, moment.day
    made.Hours, made.Minutes, made.Seconds = moment.hour, moment.minute, moment.second
    return made
