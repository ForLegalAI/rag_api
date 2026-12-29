"""Reading the XML inside Office files (.xlsx, .pptx) safely.

The files are untrusted: a few KB can unpack to gigabytes. What is read is
counted while it is read (declared sizes can lie), what is held at once is
bounded, and XML with a DOCTYPE is refused, so no entity is expanded.
Tags are compared by their local names, because Strict Open XML files use
other namespaces for the same elements.
"""

import io
import posixpath
import re
import traceback
import xml.etree.ElementTree as ET
import zipfile
import zlib
from contextlib import contextmanager
from typing import Dict, Iterator, List, NamedTuple, Optional, Tuple

from app.config import logger

MAX_HELD_ELEMENTS = 1_000_000  # XML elements at once, some 100 bytes each
MAX_HELD_BYTES = 32 * 1024 * 1024  # of XML held at once
MAX_SILENT_BYTES = 1024 * 1024  # of XML without a tag

ZIP = b"PK\x03\x04"
OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class Budget:
    """What is left of the limits for a file, and the errors of its format.

    A subclass sets at least ``elements`` and ``part_bytes``.
    """

    elements: int
    part_bytes: int
    parts: int = 100_000  # opened, some of them again and again

    def damaged(self) -> ValueError:
        raise NotImplementedError

    def encrypted(self) -> ValueError:
        raise NotImplementedError

    def too_large(self) -> ValueError:
        raise NotImplementedError

    def take(self, what: str, amount: int = 1) -> None:
        left = getattr(self, what) - amount
        if left < 0:
            raise self.too_large()
        setattr(self, what, left)


@contextmanager
def reading(budget: Budget) -> Iterator[None]:
    """Turns what a damaged file makes the libraries raise into its error."""
    try:
        yield
    except (
        zipfile.BadZipFile,
        zlib.error,
        ET.ParseError,
        EOFError,
        OSError,
        UnicodeDecodeError,  # the name of an entry
        LookupError,  # an unknown encoding of the XML
        NotImplementedError,  # a compression method zipfile does not have
    ):
        raise budget.damaged() from None
    except RecursionError:
        raise budget.too_large() from None
    except RuntimeError:  # an entry flagged as encrypted
        raise budget.encrypted() from None
    except (ArithmeticError, ValueError) as e:  # a number nobody expects
        if isinstance(e, type(budget.damaged())):
            raise
        # Where, but not the message: it can quote the document.
        at = traceback.extract_tb(e.__traceback__)[-1]
        logger.warning(
            "Office file with an unexpected value | %s in %s, line %s",
            type(e).__name__,
            at.name,
            at.lineno,
        )
        raise budget.damaged() from None


def has_encrypted_package(source, budget: Budget) -> bool:
    """Whether an OLE file is an Office file with a password."""
    import olefile

    try:
        with olefile.OleFileIO(source) as ole:
            return ole.exists("EncryptedPackage")
    except Exception:  # olefile lets errors of any kind out of a damaged file
        raise budget.damaged() from None


# --- parts ----------------------------------------------------------------------------
class Part(io.RawIOBase):
    """One part of the ZIP, counted as it is read."""

    def __init__(self, stream, budget: Budget, limit: str):
        self._stream = stream
        self._budget = budget
        self._limit = limit
        self._tail = b""

    def read(self, size: int = -1) -> bytes:
        data = self._stream.read(1 << 16 if size is None or size < 0 else size)
        self._budget.take(self._limit, len(data))
        # In UTF-8 a DOCTYPE cannot hide, and without one no entity is expanded.
        seen = self._tail + data
        if b"<!DOCTYPE" in seen or b"<!ENTITY" in seen or b"\x00" in data:
            raise self._budget.damaged()
        self._tail = data[-8:]
        return data


class Events:
    """The parser's events for one part, with what it holds bounded.

    Counted per piece of the file, before the events are looked at: a text
    without an end, or elements that hold nothing, must not get far either.
    """

    def __init__(self, part: Part, budget: Budget):
        self._part = part
        self._budget = budget
        self.root: Optional[ET.Element] = None
        self.release()

    def release(self) -> None:
        """Says that what was read so far has been dropped."""
        self._elements = self._bytes = 0

    def __iter__(self) -> Iterator[Tuple[str, ET.Element]]:
        parser = ET.XMLPullParser(("start", "end"))
        silent = 0
        while data := self._part.read(1 << 16):
            parser.feed(data)
            events = list(parser.read_events())
            silent = 0 if events else silent + len(data)
            self._elements += len(events) // 2
            self._bytes += len(data)
            self._budget.take("elements", len(events) // 2)
            if (
                silent > MAX_SILENT_BYTES
                or self._elements > MAX_HELD_ELEMENTS
                or self._bytes > MAX_HELD_BYTES
            ):
                raise self._budget.too_large()
            if self.root is None and events:
                self.root = events[0][1]
            yield from events
        parser.close()
        yield from parser.read_events()


class Relation(NamedTuple):
    kind: str  # the last word of its type: worksheet, comments, drawing
    target: str


class Package:
    """The parts of an Office file and what they refer to."""

    def __init__(self, archive: zipfile.ZipFile, budget: Budget):
        self.archive = archive
        self.budget = budget
        self.names = {name.lower(): name for name in archive.namelist()}

    def open(self, name: str, limit: str = "part_bytes") -> Part:
        found = self.names.get(name.lower())
        if found is None:
            raise self.budget.damaged()
        self.budget.take("parts")
        return Part(self.archive.open(found), self.budget, limit)

    def tree(self, name: str) -> ET.Element:
        with self.open(name) as part:
            events = Events(part, self.budget)
            for _ in events:
                pass
            return events.root

    def relations(self, name: str) -> Dict[str, Relation]:
        folder, base = posixpath.split(name)
        path = posixpath.join(folder, "_rels", f"{base}.rels")
        relations = {}
        if path.lower() in self.names:
            for e in self.tree(path):
                target = (e.get("Target") or "").replace("\\", "/")
                if e.get("TargetMode") != "External":
                    target = posixpath.normpath(posixpath.join("/", folder, target))
                    relations[e.get("Id", "")] = Relation(
                        (e.get("Type") or "").rpartition("/")[2], target.lstrip("/")
                    )
        return relations

    def main_part(self, default: str) -> str:
        for relation in self.relations("").values():
            if relation.kind == "officeDocument":
                return relation.target
        return default


# --- elements -------------------------------------------------------------------------
def local(tag: str) -> str:
    """A tag without its namespace."""
    return tag.rpartition("}")[2]


def child(e: ET.Element, name: str) -> Optional[ET.Element]:
    for found in e:
        if local(found.tag) == name:
            return found
    return None


def children(e: ET.Element, name: str) -> List[ET.Element]:
    """What the first element of this name holds."""
    found = child(e, name)
    return list(found) if found is not None else []


def relation_id(e: ET.Element, name: str = "id") -> str:
    """``r:id`` or another reference.

    ``id`` alone is something else on a slide, but some programs mean it so.
    """
    for key, value in e.attrib.items():
        if key.startswith("{") and local(key) == name:
            return value
    return e.get(name, "")


def is_true(value: Optional[str]) -> bool:
    return value in ("1", "true", "on")


def integer(value: Optional[str], default: int = 0) -> int:
    # Longer ones are no number of anything, and too much for a float.
    try:
        return int(value) if value and len(value) <= 18 else default
    except ValueError:
        return default


# --- text -----------------------------------------------------------------------------
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_LINE_END = re.compile(r"\r\n?|\n")


def clean(text: str) -> str:
    # Spaces are not left to the expression: a long run takes it forever.
    lines = _LINE_END.split(_CONTROL.sub("", text))
    return "\n".join(line.strip(" \t") for line in lines).strip()


def in_cell(text: str) -> str:
    """A text as it stands in a cell of a Markdown table."""
    return text.replace("|", "\\|").replace("\n", "<br>")


def comment(author: str, text: str) -> str:
    text = clean(text)
    # Excel starts a note with its author's name.
    if author and text.startswith(f"{author}:"):
        text = text[len(author) + 1 :].lstrip()
    if not text:
        return ""
    return f"[comment {author}: {text}]" if author else f"[comment: {text}]"
