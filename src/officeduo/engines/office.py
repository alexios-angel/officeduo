"""Programs at work: open documents in them, make new ones, convert, draw pages."""

from __future__ import annotations

import os
import shutil
import struct
import tempfile
import zlib
from collections.abc import Generator
from contextlib import contextmanager
from pathlib import Path
from types import TracebackType
from typing import Any

from officeduo import settings
from officeduo.engines import choose
from officeduo.engines.contract import Engine, Session
from officeduo.errors import EngineError, OfficeError, told
from officeduo.formats.files import (
    locks,
    make_folder,
    refuse_disguised,
    refuse_no_file,
    refuse_unwritable,
    write_whole,
)
from officeduo.formats.package import refuse_unsafe
from officeduo.operations import Opened, document_class


class Office:
    """The programs that a job needs. Each is started once, when a document first needs it."""

    def __init__(self, engine: str | None = None) -> None:
        """With `engine`, every document is opened in that program."""
        self._engine, self._settings = engine, settings.load()
        self._sessions: dict[str, Session] = {}
        self._ended = False

    def __enter__(self) -> Office:
        """Nothing is started yet."""
        return self

    def __exit__(
        self,
        kind: type[BaseException] | None,
        error: BaseException | None,
        trace: TracebackType | None,
    ) -> None:
        """Close all documents without saving, and end the programs."""
        self.stop()

    def stop(self) -> None:
        """Close all documents without saving, and end the programs."""
        self._ended = True
        while self._sessions:
            self._sessions.popitem()[1].stop()

    def _session(self, engine: Engine) -> Session:
        if self._ended:
            raise EngineError("this session has ended")
        if engine.name not in self._sessions:
            author, limit = self._settings.author, self._settings.timeout
            try:
                self._sessions[engine.name] = engine.start(author=author, limit=limit)
            except (OfficeError, KeyboardInterrupt):
                raise
            except Exception as error:  # an engine that others added can fail in any way
                raise EngineError(f"{engine.title} did not start: {told(error)}") from error
        return self._sessions[engine.name]

    def open(self, path: str | os.PathLike[str]) -> Any:
        """Open a document in a program."""
        return self._open(Path(path).absolute())

    def _open(self, path: Path, makes: str = "") -> Any:
        refuse_no_file(path)
        ending = path.suffix.lower()
        engine = choose(ending, makes, engine=self._engine)
        refuse_disguised(path)
        refuse_unsafe(path)
        session = self._session(engine)
        return self._document(engine, session, session.open(path), engine.opens[ending], path)

    def new(self, kind: str) -> Any:
        """Make an empty document: a "text", a "spreadsheet" or a "presentation"."""
        engine = choose(kind=kind, engine=self._engine)
        session = self._session(engine)
        return self._document(engine, session, session.new(kind), kind, None)

    def _document(
        self, engine: Engine, session: Session, number: int, kind: str, path: Path | None
    ) -> Any:
        author = self._settings.author
        return document_class(kind)(Opened(session, number, path, engine.makes[kind], author))

    def convert(self, source: str | os.PathLike[str], target: str | os.PathLike[str]) -> Path:
        """Make another format of a file; the ending of `target` says which. Gives its path."""
        start, end = Path(source).absolute(), Path(target).absolute()
        if start.resolve() == end.resolve():
            raise OfficeError(f"{start.name} cannot be converted to itself")
        refuse_unwritable(end)  # before a program is started
        with _at_rest(start) as path:
            document = self._open(path, end.suffix.lower())
            try:
                return document.save(end)
            finally:
                document.close()

    def images(
        self, source: str | os.PathLike[str], folder: str | os.PathLike[str], width: int = 1600
    ) -> list[Path]:
        """Draw each page or slide as a PNG file, `width` dots wide: `report-1.png` and so on.

        Give the files. Others in the folder are left alone. A PDF needs no program for this.
        """
        start, place = Path(source).absolute(), Path(folder).absolute()
        if start.suffix.lower() == ".pdf":
            return pdf_pages(start, place, start.stem, width)
        with tempfile.TemporaryDirectory(prefix="officeduo-") as between:
            pdf = self.convert(start, Path(between, "pages.pdf"))
            return pdf_pages(pdf, place, start.stem, width)


@contextmanager
def _at_rest(path: Path) -> Generator[Path]:
    """The file, or a copy when a program may have it open, or cannot put its lock beside it."""
    refuse_no_file(path)
    if os.access(path.parent, os.W_OK) and not locks(path):
        yield path
        return
    with tempfile.TemporaryDirectory(prefix="officeduo-") as between:
        try:
            yield Path(shutil.copyfile(path, Path(between, path.name)))
        except OSError as error:
            raise OfficeError(f"{path} cannot be read: {error.strerror or error}") from None


def pdf_pages(source: Path, folder: Path, name: str, width: int) -> list[Path]:
    """Draw each page of a PDF as `name-1.png` and so on, `width` dots wide; gives the files."""
    try:
        import pypdfium2  # an extra: most uses of officeduo need no pictures of pages
    except ImportError:
        raise OfficeError(
            "pictures of pages need pypdfium2; install officeduo with its extra `images`"
        ) from None
    if not 0 < width <= 20_000:
        raise OfficeError(f"a picture can be 1 to 20,000 dots wide, not {width}")
    make_folder(folder)
    made = []
    try:
        document = pypdfium2.PdfDocument(source)
    except pypdfium2.PdfiumError as error:
        raise OfficeError(f"{source.name} is not a PDF that can be read: {error}") from None
    try:
        for number, page in enumerate(document, 1):
            picture = page.render(scale=width / page.get_width(), rev_byteorder=True)
            target = folder / f"{name}-{number:0{len(str(len(document)))}}.png"
            data = bytes(picture.buffer)
            drawn = png(data, picture.width, picture.height, picture.stride)
            made.append(write_whole(target, lambda file, drawn=drawn: file.write(drawn)))
    finally:
        document.close()
    return made


def png(data: bytes, width: int, height: int, stride: int) -> bytes:
    """A PNG file of rows of dots, 3 bytes each: red, green, blue. A row takes `stride` bytes."""
    rows = b"".join(b"\0" + data[at * stride : at * stride + width * 3] for at in range(height))
    head = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)  # 8 bits a colour, no transparency
    parts = [(b"IHDR", head), (b"IDAT", zlib.compress(rows, 6)), (b"IEND", b"")]
    return b"\x89PNG\r\n\x1a\n" + b"".join(
        struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
        for kind, body in parts
    )
