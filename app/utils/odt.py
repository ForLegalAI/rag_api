# app/utils/odt.py
"""Reading OpenDocument text files (``.odt``).

Pandoc has an ODT reader, but it drops what it does not know: table header
rows, nested tables, dates and other fields, text boxes, deleted text,
comments, headers and footers. So the document is walked here and written as
simple HTML, which pandoc turns into the same Markdown a ``.docx`` gives (or
into plain text, for embedding). An element this module does not know is
walked through, so its text is kept; what is left out on purpose is listed
in :data:`_SKIPPED`.

The file is untrusted. Its parts are read by name into memory, never
extracted; their size and nesting, the HTML written, and pandoc's time and
memory are bounded; XML with a DOCTYPE is refused; and everything taken from
the document is escaped before it becomes HTML.
"""

from __future__ import annotations

import html
import re
import subprocess
import threading
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass, field
from itertools import groupby
from typing import Dict, Iterator, List, Optional, Tuple

from langchain_core.documents import Document

from app.config import (
    DOCX_TEXT_CLEANUP,
    DOCX_TEXT_DROP_TOC,
    DOCX_TEXT_INCLUDE_HEADERS_FOOTERS,
    DOCX_TEXT_STRIP_HEADING_ANCHORS,
    DOCX_TEXT_TABLE_STYLE,
    DOCX_TEXT_TRACK_CHANGES,
    logger,
)
from app.utils.errors import ReaderMisconfigured

ODT_EXTENSIONS = frozenset({"odt"})
ODT_MEDIA_TYPE = "application/vnd.oasis.opendocument.text"

# Uncompressed size of one XML part, and its elements: parsed, each takes some
# 250 bytes however short it is. 1,200 pages have about 10,000.
_MAX_PART_BYTES = 16 * 1024 * 1024
_MAX_ELEMENTS = 500_000
_MAX_DEPTH = 200  # XML nesting; a real document stays well below 50
_MAX_HTML_CHARS = 32 * 1024 * 1024
_MAX_REPEAT = 64  # copies written of one repeated cell or row
_PANDOC_TIMEOUT_SECONDS = 60
_PANDOC_HEAP = "1g"
_MAX_AUTHOR_CHARS = 200  # repeated at every mark of a tracked change
# Files read at once: a dense one takes hundreds of MB, in pandoc up to its heap.
_CONVERSIONS = threading.BoundedSemaphore(2)

_DAMAGED = "This .odt file is damaged and cannot be read."
_ENCRYPTED = (
    "This .odt file is password-protected. Please upload it without a password."
)
_TOO_COMPLEX = "This .odt file is too large or too complex to read."
_NOT_TEXT = "This file is not an OpenDocument text document."


class OdtError(ValueError):
    """The file cannot be read; the message is meant for the person."""


def _ns(name: str) -> str:
    return "{urn:oasis:names:tc:opendocument:xmlns:%s:1.0}" % name


_OFFICE = _ns("office")
_TEXT = _ns("text")
_TABLE = _ns("table")
_DRAW = _ns("drawing")
_STYLE = _ns("style")
_FO = _ns("xsl-fo-compatible")
_SVG = _ns("svg-compatible")
_DC = "{http://purl.org/dc/elements/1.1/}"
_XML_ID = "{http://www.w3.org/XML/1998/namespace}id"

_P = _TEXT + "p"
_H = _TEXT + "h"
_LIST = _TEXT + "list"
_TABLE_TABLE = _TABLE + "table"
_BLOCKS = frozenset({_P, _H, _LIST, _TABLE_TABLE, _TEXT + "numbered-paragraph"})

# Elements whose text is not the document's, or is read elsewhere.
_SKIPPED = frozenset(
    {
        _TEXT + "tracked-changes",  # read by _regions()
        _TEXT + "note-citation",  # pandoc numbers the notes
        _TEXT + "ruby-text",
        _TEXT + "script",
        _TEXT + "sequence-decls",
        _TEXT + "variable-decls",
        _TEXT + "user-field-decls",
        _TEXT + "dde-connection-decls",
        _OFFICE + "forms",
        _OFFICE + "event-listeners",
        _OFFICE + "binary-data",
        _DRAW + "object",
        _DRAW + "object-ole",
        _SVG + "title",
        _SVG + "desc",
        # The settings an index is built from; its text is in text:index-body.
        _TEXT + "table-of-content-source",
        _TEXT + "alphabetical-index-source",
        _TEXT + "illustration-index-source",
        _TEXT + "table-index-source",
        _TEXT + "object-index-source",
        _TEXT + "user-index-source",
        _TEXT + "bibliography-source",
    }
)

_SPACES = re.compile(r"[ \t\r\n]+")
_TAG = re.compile(r"<[^>]*>")
# What pandoc writes between two lists that follow each other directly.
# (indented when they are inside a list item).
_LIST_SEPARATOR = re.compile(
    r"\n+([ \t]*)```\{=html\}\n\1<!-- -->\n\1```\n+|\n+[ \t]*<!-- -->\n+"
)

# Pandoc keeps "data-" on an id only; .docx comments have a plain one.
_COMMENT_ID = re.compile(r'(\{\.comment-(?:start|end) )data-(id="\d+")')


# --- the ZIP and its XML ----------------------------------------------------------
class _LimitedBuilder(ET.TreeBuilder):
    """Refuses deep nesting while parsing, before anything recurses into it,
    and more elements than fit in memory."""

    _depth = 0
    _count = 0

    def start(self, tag, attrs):
        self._depth += 1
        self._count += 1
        if self._depth > _MAX_DEPTH or self._count > _MAX_ELEMENTS:
            raise OdtError(_TOO_COMPLEX)
        return super().start(tag, attrs)

    def end(self, tag):
        self._depth -= 1
        return super().end(tag)


def _read_part(archive: zipfile.ZipFile, name: str) -> bytes:
    """One part of the ZIP, counted as it is read: declared sizes can lie."""
    with archive.open(name) as part:
        data = part.read(_MAX_PART_BYTES + 1)
    if len(data) > _MAX_PART_BYTES:
        raise OdtError(_TOO_COMPLEX)
    return data


def _parse(data: bytes) -> ET.Element:
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise OdtError(_DAMAGED) from None
    # Checked in the text the parser gets, so another encoding cannot hide a
    # DOCTYPE; without one no entity is ever expanded or fetched.
    if "\x00" in text or "<!DOCTYPE" in text or "<!ENTITY" in text:
        raise OdtError(_DAMAGED)
    parser = ET.XMLParser(target=_LimitedBuilder())
    try:
        parser.feed(text)
        return parser.close()
    except ET.ParseError:
        raise OdtError(_DAMAGED) from None


def _read_archive(filepath: str) -> Tuple[ET.Element, Optional[ET.Element]]:
    """The document's content and, when it can be read, its styles."""
    try:
        with zipfile.ZipFile(filepath) as archive:
            names = set(archive.namelist())
            if "encrypted-package" in names or (
                "META-INF/manifest.xml" in names
                and b"encryption-data" in _read_part(archive, "META-INF/manifest.xml")
            ):
                raise OdtError(_ENCRYPTED)
            content = _read_part(archive, "content.xml")
            styles = None
            try:
                styles = _parse(_read_part(archive, "styles.xml"))
            except Exception as e:
                logger.warning(
                    "odt styles cannot be read; headers, footers and list styles "
                    "may be missing: %s",
                    type(e).__name__,
                )
    except (
        zipfile.BadZipFile,
        zlib.error,
        KeyError,
        EOFError,
        OSError,
        UnicodeDecodeError,  # the name of an entry
        NotImplementedError,  # a compression method zipfile does not have
    ):
        raise OdtError(_DAMAGED) from None
    except RuntimeError:  # an entry flagged as encrypted
        raise OdtError(_ENCRYPTED) from None
    return _parse(content), styles


# --- styles -----------------------------------------------------------------------
@dataclass
class _Level:
    """How a list style numbers one level; ``kind`` None for bullets."""

    kind: Optional[str] = None  # an <ol type>
    start: int = 1


def _int(value: Optional[str], default: int) -> int:
    try:
        return int(value) if value is not None else default
    except ValueError:
        return default


# What a style can say about a run of text: the HTML tags, inside out. In a
# style None means "as around it".
_FORMATS = ("sub", "sup", "del", "strong", "em")
_PLAIN = (False,) * len(_FORMATS)


class _Styles:
    """The format of the text styles, and the list styles' levels."""

    def __init__(self, *roots: Optional[ET.Element]):
        self._text: Dict[str, Tuple[Tuple[Optional[bool], ...], Optional[str]]] = {}
        self._lists: Dict[str, Dict[int, _Level]] = {}
        for root in roots:
            if root is None:
                continue
            for style in root.iter(_STYLE + "style"):
                if style.get(_STYLE + "family") == "text":
                    self._text[style.get(_STYLE + "name", "")] = (
                        self._format(style.find(_STYLE + "text-properties")),
                        style.get(_STYLE + "parent-style-name"),
                    )
            for style in root.iter(_TEXT + "list-style"):
                self._lists[style.get(_STYLE + "name", "")] = {
                    _int(level.get(_TEXT + "level"), 0): self._level(level)
                    for level in style
                }

    @staticmethod
    def _format(properties: Optional[ET.Element]) -> Tuple[Optional[bool], ...]:
        if properties is None:
            return (None,) * len(_FORMATS)
        weight = properties.get(_FO + "font-weight")
        slant = properties.get(_FO + "font-style")
        line = properties.get(_STYLE + "text-line-through-style")
        # "super 58%", "sub 58%", or how far it is raised: "33% 58%", "-33% 58%"
        position = (properties.get(_STYLE + "text-position") or "").split()[:1]
        raised = {"super": 1, "sub": -1}.get("".join(position))
        if raised is None and position:
            raised = _int(position[0].rstrip("%").split(".")[0], 0)
        return (
            None if raised is None else raised < 0,
            None if raised is None else raised > 0,
            None if line is None else line != "none",
            None if weight is None else weight == "bold" or _int(weight, 0) >= 600,
            None if slant is None else slant in ("italic", "oblique"),
        )

    @staticmethod
    def _level(level: ET.Element) -> _Level:
        number_format = level.get(_STYLE + "num-format")
        if level.tag != _TEXT + "list-level-style-number" or not number_format:
            return _Level()
        return _Level(
            number_format if number_format in ("a", "A", "i", "I") else "1",
            _int(level.get(_TEXT + "start-value"), 1),
        )

    def text(self, name: Optional[str], outer: Tuple[bool, ...]) -> Tuple[bool, ...]:
        """The format of a span with this style inside ``outer``."""
        known: Tuple[Optional[bool], ...] = (None,) * len(_FORMATS)
        for _ in range(20):  # styles can name each other in a circle
            if name not in self._text or None not in known:
                break
            own, name = self._text[name]
            known = tuple(o if k is None else k for k, o in zip(known, own))
        return tuple(o if k is None else k for k, o in zip(known, outer))

    def level(self, style: Optional[str], level: int) -> _Level:
        return self._lists.get(style or "", {}).get(level) or _Level()


# --- what the walk builds ---------------------------------------------------------
@dataclass
class _Region:
    """One tracked insertion or deletion."""

    kind: str  # "insertion" or "deletion"
    author: str
    date: str
    blocks: List[ET.Element]  # what was deleted


@dataclass
class _Paragraph:
    tag: str
    html: str


class _Chain:
    """The counters of one list of the document, by level. A list is written
    as several <text:list> when other text stands between its items."""

    def __init__(self, known: bool = True) -> None:
        self.counts: Dict[int, int] = {}
        # Levels below this one start from their first number; the others are
        # not known when the list goes on from one that cannot be found.
        self.known_below = 0 if known else _MAX_DEPTH


@dataclass(eq=False)
class _Place:
    """The list item a paragraph stands in."""

    chain: _Chain
    level: int
    look: _Level
    numbered: bool  # False for a <text:list-header>
    restart: Optional[int]
    counted: bool  # False for a deleted item that is only shown
    above: Tuple[int, ...]  # the first numbers of the levels above
    new: bool = True  # nothing of the item is written yet

    def take_number(self) -> Tuple[Optional[str], int]:
        """The item's <ol type> and number; the type is None for a bullet. A
        wrong clause number is worse than none, so one that is not known, or
        that pandoc cannot write (letters after z), becomes a bullet."""
        if not self.counted:
            return None, 0
        chain, level = self.chain, self.level
        known = (
            self.restart is not None
            or level in chain.counts
            or level > chain.known_below
        )
        number = chain.counts.get(level, self.look.start - 1) + 1
        if self.restart is not None:
            number = self.restart
        chain.counts = {k: v for k, v in chain.counts.items() if k <= level}
        # A level skipped on the way down counts as an item: after 1.1.1 comes
        # 1.2, also when there is no 1.1.
        for skipped, start in enumerate(self.above, 1):
            if skipped > chain.known_below:
                chain.counts.setdefault(skipped, start)
        chain.known_below = min(chain.known_below, level)
        if self.look.kind is None or not self.numbered or not known:
            return None, 0
        chain.counts[level] = number
        if self.look.kind in "aA" and not 1 <= number <= 26:
            return None, 0
        return self.look.kind, number


@dataclass
class _ListBlock:
    kind: Optional[str]  # <ol type>, None for bullets
    start: int
    chain: _Chain
    level: int
    items: List[List[object]] = field(default_factory=list)  # blocks of each


@dataclass
class _Table:
    head: List[List["_Flow"]]
    body: List[List["_Flow"]]


# (format, tracked change) of a run of text
_Format = Tuple[Tuple[bool, ...], Optional[_Region]]


class _Flow:
    """The blocks of one container (the body, a cell, a note), and the
    paragraph being written into it."""

    def __init__(self) -> None:
        self.blocks: List[object] = []
        self.lists: List[_ListBlock] = []  # the open ones, outermost first
        self.place: Optional[_Place] = None  # where the walk is
        self.at: Optional[_Place] = None  # where the open paragraph stands
        self.tag = "p"
        self.runs: List[Tuple[_Format, str]] = []
        self.floats: List[object] = []  # text boxes, put after their paragraph
        # The paragraph ended inside a rejected insertion: the next one goes on.
        self.pending = False

    def add(self, block: Optional[object], place: Optional[_Place]) -> None:
        """Put a block where it stands; None for an item without text."""
        target = self.blocks
        if place is None:
            self.lists = []
        elif place.new:
            place.new = False
            target = self._new_item(place)
        else:
            while self.lists and self.lists[-1].level > place.level:
                self.lists.pop()
            if self.lists and self.lists[-1].chain is place.chain:
                target = self.lists[-1].items[-1]
            else:
                self.lists = []
        if block is not None:
            target.append(block)

    def _new_item(self, place: _Place) -> List[object]:
        kind, number = place.take_number()
        chain, level, lists = place.chain, place.level, self.lists
        while lists and (lists[-1].chain is not chain or lists[-1].level >= level):
            lists.pop()
        if not lists and level > 1:
            # Goes on after other text: a bullet stands for the item above, so
            # that 1.2 is not read as clause 2.
            lists.append(_ListBlock(None, 0, chain, 1, [[]]))
            self.blocks.append(lists[0])
        siblings = lists[-1].items[-1] if lists else self.blocks
        block = siblings[-1] if siblings else None
        if not (
            isinstance(block, _ListBlock)
            and block.chain is chain
            and (block.level, block.kind) == (level, kind)
            and (kind is None or number == block.start + len(block.items))
        ):
            block = _ListBlock(kind, number, chain, level)
            siblings.append(block)
        block.items.append([])
        lists.append(block)
        return block.items[-1]

    def begin(self) -> None:
        if not self.pending:
            self.end()

    def has_text(self) -> bool:
        return any(text.strip() for _, text in self.runs)

    def close_paragraph(self, keep_empty: bool = False) -> None:
        """Write the current paragraph, but keep its text boxes for later.
        With ``keep_empty`` an item without text still takes its number."""
        text = _render_runs(self.runs).strip()
        self.runs = []
        at = self.at
        if text:
            self.add(_Paragraph(self.tag, text), at)
        elif keep_empty and at is not None and at.new and at.counted:
            self.add(None, at)
        self.tag = "p"

    def end(self, keep_empty: bool = False) -> None:
        self.close_paragraph(keep_empty)
        self.pending = False
        for block in self.floats:
            self.add(block, self.at)
        self.floats = []
        self.at = self.place


def _attributes(author: str, date: str) -> str:
    return f'data-author="{html.escape(author)}" data-date="{html.escape(date)}"'


def _label(kind: str, number: int) -> str:
    """A list number as text, for a list inside a line of a table."""
    if kind in "aA":
        return f"{chr(ord(kind) + number - 1)}."
    if kind in "iI" and 0 < number < 4000:
        label = ""
        for value, digits in _ROMAN:
            label += digits * (number // value)
            number %= value
        return f"{label.lower() if kind == 'i' else label}."
    return f"{number}."


_ROMAN = list(
    zip(
        (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1),
        "M CM D CD C XC L XL X IX V IV I".split(),
    )
)


def _render_runs(runs: List[Tuple[_Format, str]]) -> str:
    parts = []
    # By identity: two changes by one author on one day stay two changes.
    for _, group in groupby(runs, key=lambda run: (run[0][0], id(run[0][1]))):
        group = list(group)
        formats, region = group[0][0]
        text = "".join(part for _, part in group)
        if text.strip():
            for tag, wanted in zip(_FORMATS, formats):
                if wanted:
                    text = f"<{tag}>{text}</{tag}>"
            if region is not None:
                attributes = _attributes(region.author, region.date)
                text = f'<span class="{region.kind}" {attributes}>{text}</span>'
        parts.append(text)
    return "".join(parts)


class _Converter:
    """Walks one document; ``changes`` is all, accept or reject.

    With ``flat_tables`` each table row becomes one paragraph: pandoc's plain
    text pads every cell to the widest one of its column.
    """

    def __init__(
        self,
        root: ET.Element,
        styles: _Styles,
        changes: str = "accept",
        flat_tables: bool = False,
        drop_toc: bool = False,
    ):
        self.styles = styles
        self.changes = changes
        self.flat_tables = flat_tables
        self.drop_toc = drop_toc
        self.regions = self._regions(root) if changes != "accept" else {}
        # A mark that is never closed would claim the rest of the document.
        self.closed = {
            e.get(_TEXT + "change-id") for e in root.iter(_TEXT + "change-end")
        }
        self.open: Dict[str, int] = {}  # insertions being read
        self.deleting: Optional[_Region] = None
        self.format = _PLAIN
        self.label: Optional[str] = None  # the number of the next paragraph
        self.notes: List[str] = []
        self.in_note = False
        self.comments: Dict[str, int] = {}
        self.comment_count = 0
        self.chains_by_id: Dict[str, _Chain] = {}
        self.chains_by_style: Dict[str, _Chain] = {}
        # A deleted item that began its list keeps the id the list goes by.
        self.deleted_lists = {
            e.get(_XML_ID)
            for changes in root.iter(_TEXT + "tracked-changes")
            for e in changes.iter(_LIST)
        }
        self.written = 0

    # tracked changes
    @staticmethod
    def _regions(root: ET.Element) -> Dict[str, _Region]:
        """Insertions and deletions by id. Other kinds (a change of format)
        are left out, so their text stays unmarked in every mode."""
        regions = {}
        for changed in root.iter(_TEXT + "changed-region"):
            identifier = changed.get(_TEXT + "id") or changed.get(_XML_ID)
            for change in changed:
                kind = change.tag[len(_TEXT) :]
                if change.tag not in (_TEXT + "insertion", _TEXT + "deletion"):
                    continue
                info = change.find(_OFFICE + "change-info")
                info = info if info is not None else change
                regions[identifier] = _Region(
                    kind,
                    (info.findtext(_DC + "creator") or "")[:_MAX_AUTHOR_CHARS],
                    (info.findtext(_DC + "date") or "")[:_MAX_AUTHOR_CHARS],
                    [b for b in change if b.tag != _OFFICE + "change-info"],
                )
        return regions

    def _hidden(self) -> bool:
        return self.changes == "reject" and bool(self.open)

    def _region(self) -> Optional[_Region]:
        """The change the text being read belongs to, when changes are shown."""
        if self.changes != "all":
            return None
        if self.deleting is not None:
            return self.deleting
        return self.regions[next(reversed(self.open))] if self.open else None

    def _start_change(self, e: ET.Element) -> None:
        identifier = e.get(_TEXT + "change-id")
        region = self.regions.get(identifier)
        if region and region.kind == "insertion" and identifier in self.closed:
            self.open[identifier] = self.open.get(identifier, 0) + 1

    def _end_change(self, e: ET.Element) -> None:
        identifier = e.get(_TEXT + "change-id")
        if identifier in self.open:
            self.open[identifier] -= 1
            if not self.open[identifier]:
                del self.open[identifier]

    def _deletion(self, e: ET.Element, flow: _Flow, inside_paragraph: bool) -> None:
        """Put deleted text back where it was.

        Several deleted blocks split the paragraph the mark is in: the text
        before the mark belongs to the first of them, the text after it to
        the last. The paragraph keeps its own list item for the part it began
        with; the other parts stand where the deleted blocks stood. Each
        region is written once, however many marks name it.
        """
        region = self.regions.get(e.get(_TEXT + "change-id"))
        if region is None or region.kind != "deletion" or self._hidden():
            return
        blocks, region.blocks = region.blocks, []
        outer, self.deleting = self.deleting, self.deleting or region
        place, flow.place = flow.place, None
        leaves = [
            leaf
            for block in blocks
            for leaf in (
                self._list_blocks(block) if block.tag == _LIST else [(None, block)]
            )
        ]
        if not inside_paragraph:
            for flow.place, block in leaves:
                self._block(block, flow)
        elif len(leaves) == 1 and leaves[0][1].tag in (_P, _H):
            self._inline(leaves[0][1], flow)
        elif leaves:
            self._split(leaves, flow)
        flow.place = place
        self.deleting = outer

    def _split(
        self, leaves: List[Tuple[Optional[_Place], ET.Element]], flow: _Flow
    ) -> None:
        own, own_tag, at_start = flow.at, flow.tag, not flow.has_text()
        for position, (place, block) in enumerate(leaves):
            is_text = block.tag in (_P, _H)
            if position or not is_text:
                flow.close_paragraph(keep_empty=bool(position))
            if not is_text:
                floats, flow.floats, flow.place = flow.floats, [], place
                self._block(block, flow)
                flow.floats = floats + flow.floats
                flow.at, flow.tag = own, own_tag
                continue
            if position or at_start:
                flow.at, flow.tag = place, self._paragraph_tag(block)
            if position == len(leaves) - 1 and position and at_start:
                # The remaining paragraph can have the first one's style and
                # list level; the original ones are with the deleted text.
                known = place is not None or "".join(block.itertext()).strip()
                if self.changes == "reject" and known:
                    if own is not None:
                        own.new = False
                else:
                    flow.at, flow.tag = own, own_tag
            self._inline(block, flow)

    # text
    def _spend(self, characters: int) -> None:
        self.written += characters
        if self.written > _MAX_HTML_CHARS:
            raise OdtError(_TOO_COMPLEX)

    def _write(self, flow: _Flow, markup: str, own_format: bool = False) -> None:
        """Add markup (already escaped) to the current paragraph."""
        self._spend(len(markup))
        region = None if own_format else self._region()
        if region is not None:  # written with every run, see _render_runs()
            self._spend(len(region.author) + len(region.date))
        flow.runs.append(((_PLAIN if own_format else self.format, region), markup))

    def _characters(self, text: Optional[str], flow: _Flow) -> None:
        if text and not self._hidden():
            self._write(flow, html.escape(_SPACES.sub(" ", text)))

    def _inline(self, e: ET.Element, flow: _Flow) -> None:
        """The content of a paragraph, a span or a field."""
        self._characters(e.text, flow)
        for child in e:
            self._inline_child(child, flow)
            self._characters(child.tail, flow)

    def _inline_child(self, e: ET.Element, flow: _Flow) -> None:
        tag = e.tag
        if tag in _SKIPPED:
            return
        if tag == _TEXT + "span":
            outer = self.format
            self.format = self.styles.text(e.get(_TEXT + "style-name"), outer)
            self._inline(e, flow)
            self.format = outer
        elif tag in (_TEXT + "s", _TEXT + "tab"):
            self._characters(" ", flow)
        elif tag == _TEXT + "line-break":
            if not self._hidden():
                self._write(flow, " " if self.flat_tables else "<br>")
        elif tag == _TEXT + "note":
            self._note(e, flow)
        elif tag == _TEXT + "change-start":
            self._start_change(e)
        elif tag == _TEXT + "change-end":
            self._end_change(e)
        elif tag == _TEXT + "change":
            self._deletion(e, flow, inside_paragraph=True)
        elif tag == _OFFICE + "annotation":
            self._comment(e, flow)
        elif tag == _OFFICE + "annotation-end":
            self._comment_end(e, flow)
        elif tag.startswith(_DRAW) or tag in _BLOCKS:
            # A text box, a shape, or a group of them: after the paragraph.
            inner = _Flow()
            outer, self.format = self.format, _PLAIN
            self._block(e, inner)
            inner.end()
            self.format = outer
            flow.floats.extend(inner.blocks)
        else:
            foreign = not tag.startswith(_TEXT) or tag == _TEXT + "number"
            if foreign:
                self._characters(" ", flow)
            self._inline(e, flow)
            if foreign:
                self._characters(" ", flow)

    def _note(self, e: ET.Element, flow: _Flow) -> None:
        body = e.find(_TEXT + "note-body")
        if body is None or self._hidden():
            return
        if self.in_note:  # pandoc drops a note inside a note
            flow.floats.extend(self._container(body).blocks)
            return
        number = len(self.notes)
        self.notes.append("")
        self.in_note = True
        outer, self.format = self.format, _PLAIN
        self.notes[number] = self._render(self._container(body).blocks)
        self.format = outer
        self.in_note = False
        self._write(flow, f'<a epub:type="noteref" href="#n{number}">{number + 1}</a>')

    def _comment(self, e: ET.Element, flow: _Flow) -> None:
        if self.changes != "all":
            return
        number = self.comment_count
        self.comment_count += 1
        if e.get(_OFFICE + "name"):
            self.comments[e.get(_OFFICE + "name")] = number
        text = " ".join(
            _SPACES.sub(" ", "".join(paragraph.itertext())).strip()
            for paragraph in e.iter()
            if paragraph.tag in (_P, _H)
        )
        attributes = _attributes(
            e.findtext(_DC + "creator") or "", e.findtext(_DC + "date") or ""
        )
        self._write(
            flow,
            f'<span class="comment-start" data-id="{number}" {attributes}>'
            f"{html.escape(text)}</span>",
            own_format=True,
        )

    def _comment_end(self, e: ET.Element, flow: _Flow) -> None:
        number = self.comments.pop(e.get(_OFFICE + "name") or "", None)
        if number is not None:
            self._write(
                flow,
                f'<span class="comment-end" data-id="{number}"></span>',
                own_format=True,
            )

    # blocks
    @staticmethod
    def _paragraph_tag(e: ET.Element) -> str:
        if e.tag != _H:
            return "p"
        return f"h{min(max(_int(e.get(_TEXT + 'outline-level'), 1), 1), 6)}"

    def _container(self, e: ET.Element) -> _Flow:
        """The content of a cell or a note, on its own."""
        flow = _Flow()
        self._children(e, flow)
        flow.end()
        return flow

    def _children(self, e: ET.Element, flow: _Flow) -> None:
        self._stray(e.text, flow)
        for child in e:
            self._block(child, flow)
            self._stray(child.tail, flow)

    def _stray(self, text: Optional[str], flow: _Flow) -> None:
        """Text directly in an element that should only hold blocks."""
        if text and text.strip():
            flow.begin()
            self._characters(text, flow)
            flow.end()

    def _block(self, e: ET.Element, flow: _Flow) -> None:
        tag = e.tag
        if tag in _SKIPPED or (self.drop_toc and tag == _TEXT + "table-of-content"):
            return
        if tag == _TEXT + "change-start":
            self._start_change(e)
        elif tag == _TEXT + "change-end":
            self._end_change(e)
        elif tag == _TEXT + "change":
            self._deletion(e, flow, inside_paragraph=False)
        elif tag in (_P, _H):
            self._paragraph(e, flow)
        elif tag in (_LIST, _TABLE_TABLE):
            hidden = self._hidden()
            if flow.pending and not hidden:
                flow.end()
            if tag == _LIST:
                self._list(e, flow)
                return
            blocks = self._table(e)
            # One that was inserted as a whole is left out when rejected.
            if not (hidden and self._hidden()):
                flow.end()
                for block in blocks:
                    flow.add(block, flow.place)
        elif tag == _TEXT + "number":
            self.label = "".join(e.itertext()).strip()
        elif tag in (
            _OFFICE + "annotation",
            _OFFICE + "annotation-end",
            _TEXT + "note",
        ):
            flow.begin()
            self._inline_child(e, flow)
            flow.end()
        else:
            # A section, an index, a frame, a numbered paragraph, or something
            # this module does not know.
            self._children(e, flow)

    def _paragraph(self, e: ET.Element, flow: _Flow) -> None:
        flow.begin()
        hidden = self._hidden()
        if flow.has_text():  # the paragraph before goes on, in its own item
            if flow.place is not None:
                flow.place.new = False
        else:
            flow.tag, flow.at = self._paragraph_tag(e), flow.place
        if self.label:
            self._characters(self.label + " ", flow)
            self.label = None
        self._inline(e, flow)
        if self._hidden():
            flow.pending = True
        else:
            flow.end(keep_empty=not hidden)

    def _list(self, e: ET.Element, flow: _Flow) -> None:
        outer = flow.place
        for flow.place, block in self._list_blocks(e):
            self._block(block, flow)
        flow.place = outer

    def _list_blocks(
        self,
        e: ET.Element,
        level: int = 1,
        style: Optional[str] = None,
        chain: Optional[_Chain] = None,
        continued: bool = False,
        above: Tuple[int, ...] = (),
    ) -> Iterator[Tuple[Optional[_Place], ET.Element]]:
        """The blocks of a list and of the lists in it, with their places."""
        style = e.get(_TEXT + "style-name") or style
        look = self.styles.level(style, level)
        if chain is None:  # the outermost level
            chain = self._chain(e, style or "")
        elif (
            not continued
            and self.deleting is None
            and e.get(_TEXT + "continue-numbering") != "true"
        ):
            chain.counts.pop(level, None)
        for item in e:
            if item.tag not in (_TEXT + "list-item", _TEXT + "list-header"):
                yield None, item
                continue
            restart = item.get(_TEXT + "start-value")
            place = _Place(
                chain,
                level,
                look,
                item.tag == _TEXT + "list-item",
                None if restart is None else _int(restart, look.start),
                self.deleting is None or self.changes == "reject",
                above,
            )
            has_text = False
            for child in item:
                if child.tag == _LIST:
                    yield from self._list_blocks(
                        child,
                        level + 1,
                        style,
                        chain,
                        not has_text,
                        (*above, look.start),
                    )
                elif child.tag != _TEXT + "number":
                    has_text = True
                    yield place, child

    def _chain(self, e: ET.Element, style: str) -> _Chain:
        """The counters an outermost list uses."""
        identifier = e.get(_XML_ID)
        previous = e.get(_TEXT + "continue-list")
        chain = self.chains_by_id.get(previous or identifier or "")
        if previous:
            if chain is None:
                chain = _Chain(known=previous in self.deleted_lists)
                self.chains_by_id[previous] = chain
        elif self.deleting is not None:
            # LibreOffice does not save that it goes on from the list around it.
            if chain is None:
                chain = self.chains_by_style.get(style)
        elif e.get(_TEXT + "continue-numbering") == "true":
            chain = self.chains_by_style.get(style)
        else:
            chain = None
        chain = chain or _Chain()
        if identifier:
            self.chains_by_id[identifier] = chain
        if self.deleting is None or self.changes == "reject":
            self.chains_by_style[style] = chain
        return chain

    def _table(self, e: ET.Element) -> List[object]:
        table = _Table([], [])
        self._rows(e, table, False)
        rows = table.head + table.body
        if not self.flat_tables:
            return [table] if rows else []
        lines = ([" ".join(self._flat(cell.blocks)) for cell in row] for row in rows)
        return [_Paragraph("p", " | ".join(cells)) for cells in lines if any(cells)]

    def _rows(self, e: ET.Element, table: _Table, in_head: bool) -> None:
        for child in e:
            if child.tag != _TABLE + "table-row":
                # table-header-rows, table-rows, table-row-group, change marks
                if child.tag in (_TEXT + "change-start", _TEXT + "change-end"):
                    self._block(child, _Flow())
                elif child.tag != _TABLE_TABLE:
                    self._rows(
                        child,
                        table,
                        in_head or child.tag == _TABLE + "table-header-rows",
                    )
                continue
            row: List[_Flow] = []
            before = self.written
            for cell in child:
                if cell.tag not in (
                    _TABLE + "table-cell",
                    _TABLE + "covered-table-cell",
                ):
                    continue
                start = self.written
                content = self._container(cell)
                copies = self._copies(cell.get(_TABLE + "number-columns-repeated"))
                self._spend((copies - 1) * (self.written - start) + 9 * copies)
                row.extend([content] * copies)
            copies = 1
            if any(cell.blocks for cell in row):
                copies = self._copies(child.get(_TABLE + "number-rows-repeated"))
                self._spend((copies - 1) * (self.written - before))
            (table.head if in_head else table.body).extend([row] * copies)

    @staticmethod
    def _copies(repeated: Optional[str]) -> int:
        return min(max(_int(repeated, 1), 1), _MAX_REPEAT)

    # output
    def _flat(self, blocks: List[object]) -> List[str]:
        """The blocks' text (still markup), one entry per paragraph."""
        texts: List[str] = []
        for block in blocks:
            if isinstance(block, _Paragraph):
                texts.append(block.html)
            elif isinstance(block, _ListBlock):
                for number, item in enumerate(block.items, block.start):
                    item_texts = self._flat(item)
                    if block.kind and item_texts:
                        item_texts[0] = f"{_label(block.kind, number)} {item_texts[0]}"
                    texts.extend(item_texts)
            elif isinstance(block, _Table):
                for row in block.head + block.body:
                    for cell in row:
                        texts.extend(self._flat(cell.blocks))
        return texts

    def _render(self, texts: List[object], tight: bool = False) -> str:
        """``tight``: a lone paragraph is written without its <p>, which
        lets pandoc keep a list compact and a table a pipe table."""
        if tight and texts and isinstance(texts[0], _Paragraph) and texts[0].tag == "p":
            if all(isinstance(block, _ListBlock) for block in texts[1:]):
                return texts[0].html + "".join(map(self._render_block, texts[1:]))
        return "".join(map(self._render_block, texts))

    def _render_block(self, block: object) -> str:
        if isinstance(block, _Paragraph):
            return f"<{block.tag}>{block.html}</{block.tag}>"
        if isinstance(block, _ListBlock):
            items = "".join(
                f"<li>{self._render(i, tight=True)}</li>" for i in block.items
            )
            if block.kind is None:
                return f"<ul>{items}</ul>"
            return f'<ol start="{block.start}" type="{block.kind}">{items}</ol>'
        assert isinstance(block, _Table)
        head = "".join(self._render_row(row, "th") for row in block.head)
        body = "".join(self._render_row(row, "td") for row in block.body)
        head = f"<thead>{head}</thead>" if head else ""
        return f"<table>{head}<tbody>{body}</tbody></table>"

    def _render_row(self, row: List[_Flow], tag: str) -> str:
        cells = "".join(
            f"<{tag}>{self._render(c.blocks, tight=True)}</{tag}>" for c in row
        )
        return f"<tr>{cells}</tr>"

    def document(self, body: ET.Element) -> str:
        content = self._render(self._container(body).blocks)
        notes = "".join(
            f'<aside epub:type="footnote" id="n{number}">{note}</aside>'
            for number, note in enumerate(self.notes)
        )
        return f"<html><body>{content}{notes}</body></html>"

    def plain_text(self, e: ET.Element) -> str:
        """The element's paragraphs as text, one per line."""
        return "\n".join(
            html.unescape(_TAG.sub("", text)).strip()
            for text in self._flat(self._container(e).blocks)
        )


# --- headers and footers ----------------------------------------------------------
def _used_master_pages(content: ET.Element, styles: ET.Element) -> List[ET.Element]:
    """The page styles the document uses; LibreOffice saves unused ones too."""
    pages = {p.get(_STYLE + "name"): p for p in styles.iter(_STYLE + "master-page")}
    used_styles = {
        value
        for e in content.iter()
        for name, value in e.attrib.items()
        if name in (_TEXT + "style-name", _TABLE + "style-name")
    }
    definitions = {
        style.get(_STYLE + "name"): style
        for root in (styles, content)
        for style in root.iter(_STYLE + "style")
    }
    names = [_first_master_page(content, definitions)]
    if names[0] not in pages:
        names = ["Standard"] if "Standard" in pages else list(pages)[:1]
    seen = set()
    while used_styles:
        name = used_styles.pop()
        if name in seen or name not in definitions:
            continue
        seen.add(name)
        names.append(definitions[name].get(_STYLE + "master-page-name"))
        used_styles.add(definitions[name].get(_STYLE + "parent-style-name"))
    used = []
    while names:
        page = pages.pop(names.pop(0), None)
        if page is not None:
            used.append(page)
            names.append(page.get(_STYLE + "next-style-name"))
    return used


def _first_master_page(
    content: ET.Element, definitions: Dict[Optional[str], ET.Element]
) -> Optional[str]:
    """The page style the first paragraph or table asks for, if it does."""
    stack = list(content.iterfind(f"{_OFFICE}body/{_OFFICE}text"))
    while stack:
        e = stack.pop()
        if e.tag in _SKIPPED:
            continue
        if e.tag not in (_P, _H, _TABLE_TABLE):
            stack.extend(reversed(e))
            continue
        name = e.get(_TEXT + "style-name") or e.get(_TABLE + "style-name")
        for _ in range(20):  # styles can name each other in a circle
            style = definitions.get(name)
            if style is None:
                return None
            if style.get(_STYLE + "master-page-name"):
                return style.get(_STYLE + "master-page-name")
            name = style.get(_STYLE + "parent-style-name")
        return None
    return None


def _headers_and_footers(content: ET.Element, styles: ET.Element) -> str:
    """``[Header] ...`` / ``[Footer] ...`` lines, as for ``.docx``."""
    from app.utils.document_loader import _is_page_number_only

    converter = _Converter(styles, _Styles(styles))
    lines: Dict[str, None] = {}  # in order, each once
    for page in _used_master_pages(content, styles):
        for part in page:
            # header, header-left, header-first (in LibreOffice's namespace)
            kind = part.tag.rsplit("}", 1)[-1].split("-")[0]
            if kind not in ("header", "footer"):
                continue
            if part.get(_STYLE + "display") == "false":
                continue
            text = converter.plain_text(part).strip()
            line = f"[{kind.capitalize()}] {text}"
            if text and not _is_page_number_only(text):
                lines[line] = None
    return "\n".join(sorted(lines, key=lambda line: line.startswith("[Footer]")))


# --- pandoc -----------------------------------------------------------------------
def _pandoc(markup: str, output_format: str) -> str:
    try:
        import pypandoc
    except Exception as e:
        raise ReaderMisconfigured(
            "pypandoc is required to read .odt files. "
            "Please install 'pypandoc' and ensure the pandoc binary is available."
        ) from e

    command = [
        # Raises OSError("No pandoc was found ..."), which the routes know.
        pypandoc.get_pandoc_path(),
        "--sandbox",
        "--from=html+epub_html_exts",
        f"--to={output_format}",
        "--wrap=none",
        "+RTS",
        f"-M{_PANDOC_HEAP}",
        "-RTS",
    ]
    try:
        result = subprocess.run(
            command,
            input=markup.encode("utf-8"),
            capture_output=True,
            timeout=_PANDOC_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired:
        raise OdtError(_TOO_COMPLEX) from None
    except FileNotFoundError as e:
        # pypandoc remembers the path it found first, even once it is gone.
        raise OSError("No pandoc was found") from e
    if result.returncode:
        message = result.stderr.decode("utf-8", "replace")
        logger.warning(
            "pandoc failed on an .odt | exit=%d | %s", result.returncode, message[:300]
        )
        if result.returncode < 0 or "exhausted" in message or "overflow" in message:
            raise OdtError(_TOO_COMPLEX)
        raise OdtError("This .odt file could not be converted to text.")
    return result.stdout.decode("utf-8")


class OdtLoader:
    """Load an ``.odt`` as one Document.

    For ``/text`` (``raw_text=True``) it gives the Markdown a ``.docx`` gives,
    following the same ``DOCX_TEXT_*`` settings. For embedding it gives the
    final text without comments, tables as one line per row.
    """

    def __init__(
        self,
        filepath: str,
        raw_text: bool = False,
        track_changes: str = DOCX_TEXT_TRACK_CHANGES,
        include_headers_footers: bool = DOCX_TEXT_INCLUDE_HEADERS_FOOTERS,
        table_style: str = DOCX_TEXT_TABLE_STYLE,
        cleanup: bool = DOCX_TEXT_CLEANUP,
        drop_toc: bool = DOCX_TEXT_DROP_TOC,
    ):
        self.filepath = filepath
        self.raw_text = raw_text
        self.track_changes = track_changes if raw_text else "accept"
        # Embedding a .docx always includes them (Docx2txtLoader does).
        self.include_headers_footers = include_headers_footers or not raw_text
        self.table_style = table_style
        self.cleanup = cleanup
        self.drop_toc = drop_toc and raw_text
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        try:
            with _CONVERSIONS:
                text = self._text()
        except RecursionError:
            raise OdtError(_TOO_COMPLEX) from None
        return [Document(page_content=text, metadata={"source": self.filepath})]

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()

    def _text(self) -> str:
        from app.utils.document_loader import (
            _clean_pandoc_markdown,
            _combine_headers_and_body,
            _pandoc_markdown_format,
        )

        content, styles = _read_archive(self.filepath)
        body = content.find(f"{_OFFICE}body/{_OFFICE}text")
        if body is None:
            raise OdtError(_NOT_TEXT)
        converter = _Converter(
            content,
            _Styles(styles, content),
            changes=self.track_changes,
            flat_tables=not self.raw_text,
            drop_toc=self.drop_toc,
        )
        markup = converter.document(body)
        if self.raw_text:
            text = _pandoc(
                markup,
                _pandoc_markdown_format(
                    self.table_style, DOCX_TEXT_STRIP_HEADING_ANCHORS
                ),
            )
            text = _LIST_SEPARATOR.sub("\n\n", text)
            text = _COMMENT_ID.sub(r"\1\2", text)
            if self.cleanup:
                text = _clean_pandoc_markdown(text, drop_toc=False)
        else:
            text = _pandoc(markup, "plain")
        text = text.strip("\n")

        if self.include_headers_footers and styles is not None:
            try:
                text = _combine_headers_and_body(
                    _headers_and_footers(content, styles), text
                )
            except Exception as e:
                logger.warning(
                    "odt headers/footers cannot be read: %s", type(e).__name__
                )
        # No filename: it names matters and parties (see PandocDocxLoader).
        logger.info("odt text extraction | Chars: %d", len(text))
        return text
