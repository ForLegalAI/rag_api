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

# Uncompressed size of one XML part; parsed, it takes about ten times that.
_MAX_PART_BYTES = 16 * 1024 * 1024
_MAX_DEPTH = 200  # XML nesting; a real document stays well below 50
_MAX_HTML_CHARS = 32 * 1024 * 1024
_MAX_REPEAT = 64  # copies written of one repeated cell or row
_PANDOC_TIMEOUT_SECONDS = 60
_PANDOC_HEAP = "1g"
# A dense file can take pandoc close to its whole heap.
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
_LIST_SEPARATOR = re.compile(r"\n*```\{=html\}\n<!-- -->\n```\n*|\n+<!-- -->\n+")

# Pandoc keeps "data-" on an id only; .docx comments have a plain one.
_COMMENT_ID = re.compile(r'(\{\.comment-(?:start|end) )data-(id="\d+")')


# --- the ZIP and its XML ----------------------------------------------------------
class _DepthLimitedBuilder(ET.TreeBuilder):
    """Refuses deep nesting while parsing, before anything recurses into it."""

    _depth = 0

    def start(self, tag, attrs):
        self._depth += 1
        if self._depth > _MAX_DEPTH:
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
    parser = ET.XMLParser(target=_DepthLimitedBuilder())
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
        NotImplementedError,  # a compression method zipfile does not have
        RuntimeError,  # an entry flagged as encrypted
    ):
        raise OdtError(_DAMAGED) from None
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


class _Styles:
    """Bold and italic of the text styles, and the list styles' levels."""

    def __init__(self, *roots: Optional[ET.Element]):
        self._text: Dict[str, Tuple[Optional[bool], Optional[bool], Optional[str]]] = {}
        self._lists: Dict[str, Dict[int, _Level]] = {}
        for root in roots:
            if root is None:
                continue
            for style in root.iter(_STYLE + "style"):
                if style.get(_STYLE + "family") == "text":
                    self._add_text_style(style)
            for style in root.iter(_TEXT + "list-style"):
                self._lists[style.get(_STYLE + "name", "")] = {
                    _int(level.get(_TEXT + "level"), 0): self._level(level)
                    for level in style
                }

    def _add_text_style(self, style: ET.Element) -> None:
        bold = italic = None
        properties = style.find(_STYLE + "text-properties")
        if properties is not None:
            weight = properties.get(_FO + "font-weight")
            slant = properties.get(_FO + "font-style")
            if weight is not None:
                bold = weight == "bold" or _int(weight, 0) >= 600
            if slant is not None:
                italic = slant in ("italic", "oblique")
        self._text[style.get(_STYLE + "name", "")] = (
            bold,
            italic,
            style.get(_STYLE + "parent-style-name"),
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

    def text(self, name: Optional[str], outer: Tuple[bool, bool]) -> Tuple[bool, bool]:
        """(bold, italic) of a span with this style inside ``outer``."""
        bold = italic = None
        for _ in range(20):  # styles can name each other in a circle
            if name not in self._text or (bold is not None and italic is not None):
                break
            own_bold, own_italic, name = self._text[name]
            bold = own_bold if bold is None else bold
            italic = own_italic if italic is None else italic
        return (
            outer[0] if bold is None else bold,
            outer[1] if italic is None else italic,
        )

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


@dataclass
class _ListBlock:
    kind: Optional[str]  # <ol type>, None for bullets
    start: int
    numbering: Dict[int, int]  # the counters it belongs to, by level
    level: int
    items: List["_Flow"] = field(default_factory=list)


@dataclass
class _Table:
    head: List[List["_Flow"]]
    body: List[List["_Flow"]]


# (bold, italic, tracked change) of a run of text
_Format = Tuple[bool, bool, Optional[_Region]]


class _Flow:
    """The blocks of one container (the body, a cell, a list item, a note),
    and the paragraph being written into it."""

    def __init__(self) -> None:
        self.blocks: List[object] = []
        self.tag = "p"
        self.runs: List[Tuple[_Format, str]] = []
        self.floats: List[object] = []  # text boxes, put after their paragraph
        # The paragraph ended inside a rejected insertion: the next one goes on.
        self.pending = False

    def close_paragraph(self) -> None:
        """Write the current paragraph, but keep its text boxes for later."""
        text = _render_runs(self.runs)
        self.runs = []
        if text.strip():
            self.blocks.append(_Paragraph(self.tag, text.strip()))
        self.tag = "p"

    def end(self) -> None:
        self.close_paragraph()
        self.pending = False
        self.blocks.extend(self.floats)
        self.floats = []


def _attributes(author: str, date: str) -> str:
    return f'data-author="{html.escape(author)}" data-date="{html.escape(date)}"'


def _render_runs(runs: List[Tuple[_Format, str]]) -> str:
    parts = []
    # By identity: two changes by one author on one day stay two changes.
    for (bold, italic, _), group in groupby(
        runs, key=lambda run: (run[0][0], run[0][1], id(run[0][2]))
    ):
        group = list(group)
        region = group[0][0][2]
        text = "".join(part for _, part in group)
        if text.strip():
            text = f"<strong>{text}</strong>" if bold else text
            text = f"<em>{text}</em>" if italic else text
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
        self.open: List[str] = []  # insertions being read
        self.deleting: Optional[_Region] = None
        self.format = (False, False)
        self.notes: List[str] = []
        self.in_note = False
        self.comments: Dict[str, int] = {}
        self.comment_count = 0
        self.lists_by_id: Dict[str, Dict[int, int]] = {}
        self.lists_by_style: Dict[str, Dict[int, int]] = {}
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
                    info.findtext(_DC + "creator") or "",
                    info.findtext(_DC + "date") or "",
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
        return self.regions[self.open[-1]] if self.open else None

    def _start_change(self, e: ET.Element) -> None:
        identifier = e.get(_TEXT + "change-id")
        region = self.regions.get(identifier)
        if region and region.kind == "insertion" and identifier in self.closed:
            self.open.append(identifier)

    def _end_change(self, e: ET.Element) -> None:
        identifier = e.get(_TEXT + "change-id")
        if identifier in self.open:
            self.open.remove(identifier)

    def _deletion(self, e: ET.Element, flow: _Flow, inside_paragraph: bool) -> None:
        """Put deleted text back where it was.

        Several deleted blocks split the paragraph the mark is in: the text
        before the mark belongs to the first of them, the text after it to
        the last. Each region is written once, however many marks name it.
        """
        region = self.regions.get(e.get(_TEXT + "change-id"))
        if region is None or region.kind != "deletion" or self._hidden():
            return
        blocks, region.blocks = region.blocks, []
        outer, self.deleting = self.deleting, self.deleting or region
        if not inside_paragraph:
            for block in blocks:
                self._block(block, flow)
        else:
            for position, block in enumerate(blocks):
                if position:
                    flow.close_paragraph()
                is_text = block.tag in (_P, _H)
                if is_text and position in (0, len(blocks) - 1):
                    if len(blocks) > 1 and not flow.runs:
                        flow.tag = self._paragraph_tag(block)
                    self._inline(block, flow)
                else:
                    if not position:
                        flow.close_paragraph()
                    self._block_inside_paragraph(block, flow)
        self.deleting = outer

    def _block_inside_paragraph(self, e: ET.Element, flow: _Flow) -> None:
        floats, flow.floats = flow.floats, []
        self._block(e, flow)
        flow.floats = floats + flow.floats

    # text
    def _spend(self, characters: int) -> None:
        self.written += characters
        if self.written > _MAX_HTML_CHARS:
            raise OdtError(_TOO_COMPLEX)

    def _write(self, flow: _Flow, markup: str, own_format: bool = False) -> None:
        """Add markup (already escaped) to the current paragraph."""
        self._spend(len(markup))
        run_format = (
            (False, False, None) if own_format else (*self.format, self._region())
        )
        flow.runs.append((run_format, markup))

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
            self._block(e, inner)
            inner.end()
            flow.floats.extend(inner.blocks)
        else:
            foreign = not tag.startswith(_TEXT)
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
        outer, self.format = self.format, (False, False)
        self.notes[number] = self._render(self._container(body))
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
        """The content of a cell, a list item or a note, on its own."""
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
            count = len(flow.blocks)
            if tag == _LIST:
                self._list(e, flow)
            else:
                self._table(e, flow)
            if hidden and self._hidden():
                del flow.blocks[count:]  # all of it was inserted, and is rejected
        elif tag in (
            _OFFICE + "annotation",
            _OFFICE + "annotation-end",
            _TEXT + "note",
        ):
            self._inline_child(e, flow)
            flow.end()
        else:
            # A section, an index, a frame, a numbered paragraph, or something
            # this module does not know.
            self._children(e, flow)

    def _paragraph(self, e: ET.Element, flow: _Flow) -> None:
        if not flow.pending:
            flow.end()
        if not flow.runs:
            flow.tag = self._paragraph_tag(e)
        self._inline(e, flow)
        if self._hidden():
            flow.pending = True
        else:
            flow.end()

    def _list(
        self,
        e: ET.Element,
        flow: _Flow,
        level: int = 1,
        style: Optional[str] = None,
        numbering: Optional[Dict[int, int]] = None,
        continued: bool = False,
    ) -> None:
        """A list, numbered as the document numbers it: a wrong clause number
        is worse than none, so one that is not known becomes a bullet."""
        style = e.get(_TEXT + "style-name") or style
        look = self.styles.level(style, level)
        known = True
        if numbering is None:  # the outermost level
            previous = e.get(_TEXT + "continue-list")
            if previous:
                numbering = self.lists_by_id.get(previous)
                known = numbering is not None
            elif e.get(_TEXT + "continue-numbering") == "true":
                numbering = self.lists_by_style.get(style or "")
            continued = numbering is not None
            numbering = {} if numbering is None else numbering
            self.lists_by_style[style or ""] = numbering
            if e.get(_XML_ID):
                self.lists_by_id[e.get(_XML_ID)] = numbering
        elif not continued and e.get(_TEXT + "continue-numbering") != "true":
            numbering.pop(level, None)

        # A list that goes on where the one before it stopped is one list.
        last = flow.blocks[-1] if flow.blocks else None
        block = (
            last
            if continued
            and isinstance(last, _ListBlock)
            and last.numbering is numbering
            and last.level == level
            else None
        )
        for item in e:
            if item.tag not in (_TEXT + "list-item", _TEXT + "list-header"):
                self._block(item, flow)
                continue
            children = [c for c in item if c.tag != _TEXT + "number"]
            has_text = any(c.tag != _LIST for c in children)
            content = _Flow()
            if has_text:
                number = numbering.get(level, look.start - 1) + 1
                restarted = item.get(_TEXT + "start-value")
                if restarted is not None:
                    number = _int(restarted, number)
                deeper = {k: v for k, v in numbering.items() if k <= level}
                numbering.clear()
                numbering.update(deeper)
            for child in children:
                if child.tag == _LIST:
                    target = content
                    if not has_text and block is not None and block.items:
                        target = block.items[-1]  # belongs under the item before
                    self._list(child, target, level + 1, style, numbering, not has_text)
                else:
                    self._block(child, content)
            content.end()
            if not has_text:
                flow.blocks.extend(content.blocks)
                continue
            if self._hidden() and not content.blocks:
                continue  # a rejected item takes no number
            kind = look.kind if known and item.tag == _TEXT + "list-item" else None
            if kind is not None:
                numbering[level] = number
            if (
                block is None
                or block.kind != kind
                or (kind is not None and number != block.start + len(block.items))
            ):
                block = _ListBlock(kind, number, numbering, level)
                flow.blocks.append(block)
            block.items.append(content)

    def _table(self, e: ET.Element, flow: _Flow) -> None:
        table = _Table([], [])
        self._rows(e, table, False)
        if self.flat_tables:
            for row in table.head + table.body:
                cells = [" ".join(self._flat(cell.blocks)) for cell in row]
                if any(cells):
                    flow.blocks.append(_Paragraph("p", " | ".join(cells)))
        elif table.head or table.body:
            flow.blocks.append(table)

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
                for item in block.items:
                    texts.extend(self._flat(item.blocks))
            elif isinstance(block, _Table):
                for row in block.head + block.body:
                    for cell in row:
                        texts.extend(self._flat(cell.blocks))
        return texts

    def _render(self, flow: _Flow, tight: bool = False) -> str:
        """``tight``: a lone paragraph is written without its <p>, which
        lets pandoc keep a list compact and a table a pipe table."""
        texts = flow.blocks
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
        cells = "".join(f"<{tag}>{self._render(c, tight=True)}</{tag}>" for c in row)
        return f"<tr>{cells}</tr>"

    def document(self, body: ET.Element) -> str:
        content = self._render(self._container(body))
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


def _headers_and_footers(content: ET.Element, styles: ET.Element) -> str:
    """``[Header] ...`` / ``[Footer] ...`` lines, as for ``.docx``."""
    from app.utils.document_loader import _is_page_number_only

    converter = _Converter(styles, _Styles(styles))
    lines: List[str] = []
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
            if text and not _is_page_number_only(text) and line not in lines:
                lines.append(line)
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
        with _CONVERSIONS:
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
