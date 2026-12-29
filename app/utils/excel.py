"""Reading Excel workbooks (.xlsx, .xlsm, .xltx, .xltm, .xls).

Each sheet becomes one Markdown table, so that every value stays under its own
column. The rule for every decision here: a number may look less tidy than in
Excel, but never stand under the wrong column, change its size or currency, or
go missing without a word.

An .xlsx is read straight from its XML in one streaming pass. openpyxl is not
used: with its cells it creates every cell of a merged range (a file of a few
KB can take gigabytes), and it turns dates into objects, losing the stored
number. .xls is read with xlrd. What a file can take in time and memory is
bounded, and XML with a DOCTYPE is refused.
"""

import io
import posixpath
import re
import threading
import xml.etree.ElementTree as ET
import zipfile
import zlib
from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Dict, Iterable, Iterator, List, NamedTuple, Optional, Tuple

from langchain_core.documents import Document

from app.config import CHUNK_SIZE, logger
from app.utils.excel_format import (
    BUILTIN_FORMATS,
    GENERAL,
    format_number,
    format_text,
    is_date_format,
)

EXCEL_EXTENSIONS = frozenset({"xls", "xlsx", "xlsm", "xltx", "xltm"})
# Not read, but recognised, so that the error says what to do.
OTHER_SPREADSHEET_EXTENSIONS = frozenset({"xlsb", "ods"})
EXCEL_CONTENT_TYPES = frozenset(
    {
        "application/vnd.ms-excel",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
        # Content types are compared in lower case.
        "application/vnd.ms-excel.sheet.macroenabled.12",
        "application/vnd.ms-excel.template.macroenabled.12",
    }
)

_MAX_CELLS = 2_000_000  # filled cells of one workbook
_MAX_CHARS = 60_000_000  # text of one workbook
_MAX_SHEET_BYTES = 512 * 1024 * 1024  # uncompressed XML of all sheets, streamed
_MAX_PART_BYTES = 128 * 1024 * 1024  # all other parts: texts, styles, comments
_MAX_ELEMENTS = 10_000_000  # XML elements in all; a cell has two or three
_MAX_HELD_ELEMENTS = 1_000_000  # at once, some 100 bytes each
_MAX_HELD_BYTES = 32 * 1024 * 1024  # of XML held at once: a row, a text
_MAX_SILENT_BYTES = 1024 * 1024  # without a tag; a cell has up to 32,767 characters
_MAX_XLS_BYTES = 64 * 1024 * 1024
_MAX_MERGES = 100_000
_MAX_COMMENTS = 100_000
_MAX_ROW, _MAX_COLUMN = 1_048_576, 16_384

_MAX_REPEAT_CHARS = 200  # a longer merged text is a note, not a label
_MAX_FORMULA_CHARS = 200
_MAX_RANGES = 30  # listed in a note on hidden rows or columns

# Left free in a sheet's first chunk: in a data-box message the loader puts the
# attachment's heading there.
_HEADING_ROOM = 250

_READERS = threading.BoundedSemaphore(2)

_ZIP = b"PK\x03\x04"
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_DEFAULT_PASSWORD = "VelvetSweatshop"  # Excel opens such files without asking

_DAMAGED = "This Excel file is damaged and cannot be read."
_ENCRYPTED = "This Excel file is password-protected. Please remove the password."
_TOO_LARGE = "This Excel file is too large or too complex to read."
_NOT_EXCEL = "This file is not an Excel workbook."
_SAVE_AS = "Please open it in Excel and save it as .xlsx."


class ExcelError(ValueError):
    """The file cannot be read; the message is meant for the user."""


# --- what both readers give ---------------------------------------------------------
# What a cell holds: text, number, year (2025 can head a column), date, boolean
# or error, or only a comment.
_TEXT, _NUMBER, _YEAR, _DATE, _OTHER, _COMMENT = "tnydoc"


class _Row(NamedTuple):
    number: int  # as Excel numbers it, from 1
    columns: Tuple[int, ...]  # of the filled cells, from 1, ascending
    kinds: str  # one letter per filled cell
    texts: List[str]
    bold: bool  # all of it


class _Merge(NamedTuple):
    top: int
    bottom: int
    left: int
    right: int


@dataclass
class _Sheet:
    name: str
    hidden: bool = False
    rows: List[_Row] = field(default_factory=list)
    merges: List[_Merge] = field(default_factory=list)
    comments: Dict[Tuple[int, int], str] = field(default_factory=dict)
    hidden_rows: List[int] = field(default_factory=list)  # those with cells
    hidden_columns: List[Tuple[int, int]] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)


class _Budget:
    """What is left of the limits for the whole workbook."""

    def __init__(self) -> None:
        self.cells = _MAX_CELLS
        self.chars = _MAX_CHARS
        self.shared_chars = _MAX_CHARS
        self.elements = _MAX_ELEMENTS
        self.sheet_bytes = _MAX_SHEET_BYTES
        self.part_bytes = _MAX_PART_BYTES
        self.merges = _MAX_MERGES
        self.comments = _MAX_COMMENTS

    def take(self, what: str, amount: int = 1) -> None:
        left = getattr(self, what) - amount
        if left < 0:
            raise ExcelError(_TOO_LARGE)
        setattr(self, what, left)


class _RowBuilder:
    """Collects the cells of a sheet; equal shapes of rows are stored once."""

    def __init__(self, sheet: _Sheet, budget: _Budget):
        self.sheet = sheet
        self.budget = budget
        self._shapes: Dict[Tuple[int, ...], Tuple[int, ...]] = {}
        self._kinds: Dict[str, str] = {}

    def add(self, number: int, cells: Dict[int, Tuple[str, str, bool]]) -> None:
        if not cells:
            return
        self.budget.take("cells", len(cells))
        columns = tuple(sorted(cells))
        kinds = "".join(cells[c][0] for c in columns)
        texts = [cells[c][1] for c in columns]
        self.budget.take("chars", sum(map(len, texts)))
        self.sheet.rows.append(
            _Row(
                number,
                self._shapes.setdefault(columns, columns),
                self._kinds.setdefault(kinds, kinds),
                texts,
                all(cells[c][2] for c in columns),
            )
        )


_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_LINE_END = re.compile(r"[ \t]*(?:\r\n?|\n)[ \t]*")


def _clean(text: str) -> str:
    return _LINE_END.sub("\n", _CONTROL.sub("", text)).strip()


def _number_cell(value: Decimal, code: str, date1904: bool) -> Tuple[str, str]:
    text = format_number(value, code, date1904)
    if is_date_format(code):
        return _DATE, text
    year = 1990 <= value <= 2100 and re.fullmatch(r"\d{4}", text)
    return (_YEAR if year else _NUMBER), text


# --- .xlsx ----------------------------------------------------------------------------
class _Part(io.RawIOBase):
    """One part of the ZIP, counted as it is read (declared sizes can lie)."""

    def __init__(self, stream, budget: _Budget, limit: str):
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
            raise ExcelError(_DAMAGED)
        self._tail = data[-8:]
        return data


class _Events:
    """The parser's events for one part, with what it holds bounded.

    Counted per piece of the file, before the events are looked at: a text
    without an end, or elements that hold nothing, must not get far either.
    """

    def __init__(self, part: _Part, budget: _Budget):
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
                silent > _MAX_SILENT_BYTES
                or self._elements > _MAX_HELD_ELEMENTS
                or self._bytes > _MAX_HELD_BYTES
            ):
                raise ExcelError(_TOO_LARGE)
            if self.root is None and events:
                self.root = events[0][1]
            yield from events
        parser.close()
        yield from parser.read_events()


def _local(tag: str) -> str:
    """A tag without its namespace: Strict Open XML files have their own."""
    return tag.rpartition("}")[2]


def _child(e: ET.Element, name: str) -> Optional[ET.Element]:
    for child in e:
        if _local(child.tag) == name:
            return child
    return None


def _children(e: ET.Element, name: str) -> List[ET.Element]:
    child = _child(e, name)
    return list(child) if child is not None else []


def _attribute(e: ET.Element, name: str) -> str:
    """An attribute by its local name, such as ``r:id``."""
    for key, value in e.attrib.items():
        if _local(key) == name:
            return value
    return ""


def _true(value: Optional[str]) -> bool:
    return value in ("1", "true", "on")


_ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _rich_text(e: ET.Element) -> str:
    """The text of ``<si>``, ``<is>`` or a comment, without phonetic hints."""
    parts = []
    for child in e:
        name = _local(child.tag)
        if name == "t":
            parts.append(child.text or "")
        elif name == "r":
            t = _child(child, "t")
            parts.append((t.text or "") if t is not None else "")
    return _unescape("".join(parts))


def _unescape(text: str) -> str:
    if "_x" in text:
        text = _ESCAPED.sub(lambda m: chr(int(m[1], 16)), text)
    return text


_CELL = re.compile(r"\$?([A-Z]{1,3})\$?([0-9]{1,7})$")


def _column_letters(column: int) -> str:
    letters = ""
    while column:
        column, rest = divmod(column - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def _position(reference: str, _known: Dict[str, int] = {}) -> Tuple[int, int]:
    match = _CELL.match(reference)
    if not match:
        raise ExcelError(_DAMAGED)
    letters = match[1]
    column = _known.get(letters)
    if column is None:
        column = 0
        for letter in letters:
            column = column * 26 + ord(letter) - 64
        _known[letters] = column
    row = int(match[2])
    if not (1 <= row <= _MAX_ROW and column <= _MAX_COLUMN):
        raise ExcelError(_DAMAGED)
    return row, column


def _range(reference: str) -> _Merge:
    first, _, last = reference.partition(":")
    top, left = _position(first)
    bottom, right = _position(last or first)
    return _Merge(
        min(top, bottom), max(top, bottom), min(left, right), max(left, right)
    )


def _int(value: Optional[str], default: int = 0) -> int:
    try:
        return int(value) if value else default
    except ValueError:
        return default


class _Relation(NamedTuple):
    kind: str  # the last word of its type: worksheet, comments, drawing
    target: str


class _Xlsx:
    def __init__(self, archive: zipfile.ZipFile, budget: _Budget):
        self.archive = archive
        self.budget = budget
        self.names = {name.lower(): name for name in archive.namelist()}
        self.date1904 = False
        self.manual = False
        self.texts: List[str] = []
        self.styles: List[Tuple[str, bool]] = []  # format code, bold

    # -- parts
    def _open(self, name: str, limit: str = "part_bytes") -> _Part:
        found = self.names.get(name.lower())
        if found is None:
            raise ExcelError(_DAMAGED)
        return _Part(self.archive.open(found), self.budget, limit)

    def _tree(self, name: str) -> ET.Element:
        with self._open(name) as part:
            events = _Events(part, self.budget)
            for _ in events:
                pass
            return events.root

    def _relations(self, name: str) -> Dict[str, _Relation]:
        folder, base = posixpath.split(name)
        path = posixpath.join(folder, "_rels", f"{base}.rels")
        relations = {}
        if path.lower() in self.names:
            for e in self._tree(path):
                target = (e.get("Target") or "").replace("\\", "/")
                if e.get("TargetMode") != "External":
                    target = posixpath.normpath(posixpath.join("/", folder, target))
                    relations[e.get("Id", "")] = _Relation(
                        (e.get("Type") or "").rpartition("/")[2], target.lstrip("/")
                    )
        return relations

    # -- the workbook
    def sheets(self) -> Iterator[_Sheet]:
        main = [r for r in self._relations("").values() if r.kind == "officeDocument"]
        name = main[0].target if main else "xl/workbook.xml"
        if name.lower() not in self.names or name.lower().endswith(".bin"):
            raise ExcelError(self._other_kind())
        workbook = self._tree(name)
        if _local(workbook.tag) != "workbook":
            raise ExcelError(self._other_kind())
        relations = self._relations(name)
        listed: List[ET.Element] = []
        for e in workbook:
            tag = _local(e.tag)
            if tag == "workbookPr":
                self.date1904 = _true(e.get("date1904"))
            elif tag == "calcPr":
                self.manual = e.get("calcMode") == "manual"
            elif tag == "sheets":
                listed = list(e)
        if not listed:
            raise ExcelError(_DAMAGED)
        for relation in relations.values():
            if relation.kind == "sharedStrings":
                self._read_texts(relation.target)
            elif relation.kind == "styles":
                self._read_styles(relation.target)
        persons = self._persons(relations)

        for e in listed:
            sheet = _Sheet(
                _clean(e.get("name") or ""), e.get("state", "visible") != "visible"
            )
            relation = relations.get(_attribute(e, "id"))
            if relation is None:
                raise ExcelError(_DAMAGED)
            if relation.kind == "worksheet":
                self._read_sheet(relation.target, sheet)
                self._read_extras(relation.target, sheet, persons)
            else:
                sheet.notes.append("a chart or macro sheet, not read")
            if self.manual and sheet.rows:
                sheet.notes.append(
                    "calculated only on request in Excel: results may be out of date"
                )
                self.manual = False
            yield sheet

    def _other_kind(self) -> str:
        if "xl/workbook.bin" in self.names:
            return f"Binary Excel workbooks (.xlsb) are not supported. {_SAVE_AS}"
        if "content.xml" in self.names:
            return f"OpenDocument spreadsheets (.ods) are not supported. {_SAVE_AS}"
        return _NOT_EXCEL

    def _read_texts(self, name: str) -> None:
        with self._open(name) as part:
            events = _Events(part, self.budget)
            for event, e in events:
                if event == "end" and _local(e.tag) == "si":
                    text = _clean(_rich_text(e))
                    self.budget.take("shared_chars", len(text))
                    self.texts.append(text)
                    events.root.clear()
                    events.release()

    def _read_styles(self, name: str) -> None:
        codes = dict(BUILTIN_FORMATS)
        fonts: List[bool] = []
        cells: List[Tuple[int, int]] = []
        for e in self._tree(name):
            tag = _local(e.tag)
            if tag == "numFmts":
                for fmt in e:
                    codes[_int(fmt.get("numFmtId"))] = _unescape(
                        fmt.get("formatCode") or GENERAL
                    )
            elif tag == "fonts":
                for font in e:
                    bold = _child(font, "b")
                    fonts.append(bold is not None and _true(bold.get("val", "1")))
            elif tag == "cellXfs":
                cells = [(_int(x.get("numFmtId")), _int(x.get("fontId"))) for x in e]
        self.styles = [
            (codes.get(code) or GENERAL, 0 <= font < len(fonts) and fonts[font])
            for code, font in cells
        ]

    # -- a sheet
    def _read_sheet(self, name: str, sheet: _Sheet) -> None:
        rows = _RowBuilder(sheet, self.budget)
        number = 0
        data: Optional[ET.Element] = None
        with self._open(name, "sheet_bytes") as part:
            events = _Events(part, self.budget)
            for event, e in events:
                tag = _local(e.tag)
                if event == "start":
                    if e is events.root and tag != "worksheet":
                        raise ExcelError(_DAMAGED)
                    if tag == "sheetData":
                        data = e
                    continue
                if tag == "row" and data is not None:
                    number = _int(e.get("r"), number + 1)
                    if not 1 <= number <= _MAX_ROW:
                        raise ExcelError(_DAMAGED)
                    cells = self._cells(e, number)
                    if cells and _true(e.get("hidden")):
                        sheet.hidden_rows.append(number)
                    rows.add(number, cells)
                    data.clear()
                    events.release()
                elif tag == "sheetData":
                    data = None
                elif tag == "col" and _true(e.get("hidden")):
                    sheet.hidden_columns.append(
                        (_int(e.get("min")), _int(e.get("max")))
                    )
                    self.budget.take("merges")
                elif tag == "mergeCell":
                    self.budget.take("merges")
                    sheet.merges.append(_range(e.get("ref") or ""))
                    e.clear()
                elif data is None and len(events.root) > 1:
                    events.root.remove(events.root[0])  # settings, rules: dropped
                    events.release()

    def _cells(self, row: ET.Element, number: int) -> Dict[int, Tuple[str, str, bool]]:
        cells: Dict[int, Tuple[str, str, bool]] = {}
        column = 0
        for e in row:
            reference = e.get("r")
            column = _position(reference)[1] if reference else column + 1
            if len(e):
                cell = self._cell(e, number, column)
                if cell:
                    cells[column] = cell
        return cells

    def _cell(
        self, e: ET.Element, number: int, column: int
    ) -> Optional[Tuple[str, str, bool]]:
        kind = e.get("t", "n")
        value = formula = inline = None
        for child in e:
            tag = _local(child.tag)
            if tag == "v":
                value = child.text
            elif tag == "f":
                formula = child
            elif tag == "is":
                inline = child
        style = _int(e.get("s"))
        code, bold = (
            self.styles[style] if 0 <= style < len(self.styles) else (GENERAL, False)
        )
        if value is None or not value.strip():
            if kind == "inlineStr" and inline is not None:
                text = _clean(_rich_text(inline))
                return (_TEXT, format_text(text, code), bold) if text else None
            if formula is None or kind == "str":  # a formula may give no text
                return None
            text = " ".join((formula.text or "").split())
            if len(text) > _MAX_FORMULA_CHARS:
                text = f"{text[:_MAX_FORMULA_CHARS]}…"
            address = f"{_column_letters(column)}{number}"
            text = f" ={_CONTROL.sub('', text)}" if text else ""
            return _OTHER, f"[no saved result: {address}{text}]", bold
        if kind == "s":
            index = _int(value, -1)
            if not 0 <= index < len(self.texts):
                raise ExcelError(_DAMAGED)
            text = self.texts[index]
        elif kind in ("str", "inlineStr"):
            text = _clean(_unescape(value))
        elif kind == "b":
            return _OTHER, "TRUE" if _true(value.strip()) else "FALSE", bold
        elif kind == "e":
            return _OTHER, _clean(value), bold
        elif kind == "d":  # an ISO date, in Strict files
            text = _clean(value).replace("T", " ").removesuffix(" 00:00:00")
            return _DATE, text, bold
        else:
            try:
                exact = _exact(value.strip())
            except (InvalidOperation, ValueError, OverflowError):
                raise ExcelError(_DAMAGED) from None
            return (*_number_cell(exact, code, self.date1904), bold)
        return (_TEXT, format_text(text, code), bold) if text else None

    # -- comments and drawings
    def _persons(self, relations: Dict[str, _Relation]) -> Dict[str, str]:
        names = {}
        for relation in relations.values():
            if relation.kind == "person":
                for e in self._tree(relation.target):
                    names[e.get("id", "")] = _clean(e.get("displayName") or "")
        return names

    def _read_extras(self, name: str, sheet: _Sheet, persons: Dict[str, str]) -> None:
        notes: Dict[Tuple[int, int], str] = {}
        threads: Dict[Tuple[int, int], List[str]] = {}
        for relation in self._relations(name).values():
            try:
                if relation.kind == "comments":
                    self._read_notes(relation.target, notes)
                elif relation.kind == "threadedComment":
                    self._read_threads(relation.target, threads, persons)
                elif relation.kind == "drawing" and any(
                    _local(e.tag) in ("graphicFrame", "txBody")
                    for e in self._tree(relation.target).iter()
                ):
                    sheet.notes.append("a chart or text box on this sheet is not read")
            except (ExcelError, ET.ParseError):
                # The cells are worth having without it.
                what = "drawings" if relation.kind == "drawing" else "comments"
                sheet.notes.append(f"the {what} on this sheet cannot be read")
        # A thread also has a note for old versions of Excel, with an explanation.
        notes.update({at: " ".join(texts) for at, texts in threads.items()})
        self.budget.take("chars", sum(map(len, notes.values())))
        sheet.comments = {at: text for at, text in notes.items() if text}

    def _read_notes(self, name: str, notes: Dict[Tuple[int, int], str]) -> None:
        root = self._tree(name)
        names = [_clean(e.text or "") for e in _children(root, "authors")]
        for e in _children(root, "commentList"):
            self.budget.take("comments")
            text = _child(e, "text")
            author = _int(e.get("authorId"), -1)
            notes[_position(e.get("ref") or "")] = _comment(
                names[author] if 0 <= author < len(names) else "",
                _rich_text(text) if text is not None else "",
            )

    def _read_threads(
        self,
        name: str,
        threads: Dict[Tuple[int, int], List[str]],
        persons: Dict[str, str],
    ) -> None:
        for e in self._tree(name):
            self.budget.take("comments")
            text = _child(e, "text")
            threads.setdefault(_position(e.get("ref") or ""), []).append(
                _comment(
                    persons.get(e.get("personId", ""), ""),
                    (text.text or "") if text is not None else "",
                )
            )


_NUMERAL = re.compile(r"[+-]?([0-9]+\.?[0-9]*|\.[0-9]+)([eE][+-]?[0-9]+)?$")


def _exact(value: str) -> Decimal:
    """A stored number, without the noise of its last binary digit."""
    if not _NUMERAL.match(value):  # float() takes more: 1_000, nan
        raise ValueError(value)
    if value.lstrip("-").isdigit():
        return Decimal(value)
    number = float(value)
    if number in (float("inf"), float("-inf")):
        raise ValueError(value)
    return Decimal(repr(number))


def _comment(author: str, text: str) -> str:
    text = _clean(text)
    # Excel starts a note with its author's name.
    if author and text.startswith(f"{author}:"):
        text = text[len(author) + 1 :].lstrip()
    if not text:
        return ""
    return f"[comment {author}: {text}]" if author else f"[comment: {text}]"


def _read_xlsx(source) -> List[_Sheet]:
    budget = _Budget()
    try:
        with zipfile.ZipFile(source) as archive:
            return [_laid_out(s, budget) for s in _Xlsx(archive, budget).sheets()]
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
        raise ExcelError(_DAMAGED) from None
    except RuntimeError:  # an entry flagged as encrypted
        raise ExcelError(_ENCRYPTED) from None


# --- .xls -----------------------------------------------------------------------------
def _read_xls(data: bytes) -> List[_Sheet]:
    import xlrd

    budget = _Budget()
    if len(data) > _MAX_XLS_BYTES:
        raise ExcelError(_TOO_LARGE)
    try:
        with xlrd.open_workbook(
            file_contents=data,
            formatting_info=True,
            on_demand=True,
            ragged_rows=True,
            logfile=io.StringIO(),
        ) as book:
            sheets = []
            for index in range(book.nsheets):
                sheets.append(_laid_out(_xls_sheet(book, index, budget), budget))
                book.unload_sheet(index)
            return sheets
    except (ExcelError, MemoryError):
        raise
    except Exception as e:  # xlrd lets errors of any kind out of a damaged file
        if "encrypted" in str(e).lower():
            raise ExcelError(_ENCRYPTED) from None
        if "Can't find workbook" in str(e):
            raise ExcelError(_NOT_EXCEL) from None
        logger.warning("xls cannot be read: %s", type(e).__name__)
        raise ExcelError(_DAMAGED) from None


def _xls_sheet(book, index: int, budget: _Budget) -> _Sheet:
    import xlrd

    source = book.sheet_by_index(index)
    sheet = _Sheet(_clean(source.name), source.visibility != 0)
    # A format the file does not define comes from xlrd, with dollars for money.
    codes = {**BUILTIN_FORMATS, **_xls_formats(book)}
    styles = []
    for xf in book.xf_list:
        font = (
            book.font_list[xf.font_index]
            if xf.font_index < len(book.font_list)
            else None
        )
        styles.append(
            (
                codes.get(xf.format_key) or GENERAL,
                font is not None and (font.bold == 1 or font.weight >= 600),
            )
        )
    rows = _RowBuilder(sheet, budget)
    for r in range(source.nrows):
        cells: Dict[int, Tuple[str, str, bool]] = {}
        for c in range(source.row_len(r)):
            kind = source.cell_type(r, c)
            if kind in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                continue
            value = source.cell_value(r, c)
            style = source.cell_xf_index(r, c)
            code, bold = styles[style] if 0 <= style < len(styles) else (GENERAL, False)
            if kind == xlrd.XL_CELL_TEXT:
                text = _clean(value)
                if text:
                    cells[c + 1] = _TEXT, format_text(text, code), bold
            elif kind == xlrd.XL_CELL_BOOLEAN:
                cells[c + 1] = _OTHER, "TRUE" if value else "FALSE", bold
            elif kind == xlrd.XL_CELL_ERROR:
                text = xlrd.error_text_from_code.get(value, "#ERROR")
                cells[c + 1] = _OTHER, text, bold
            else:
                number = _exact(repr(value))
                cells[c + 1] = (*_number_cell(number, code, bool(book.datemode)), bold)
        info = source.rowinfo_map.get(r)
        if cells and info is not None and info.hidden:
            sheet.hidden_rows.append(r + 1)
        rows.add(r + 1, cells)
    for top, bottom, left, right in source.merged_cells:
        budget.take("merges")
        sheet.merges.append(_Merge(top + 1, bottom, left + 1, right))
    for column, info in source.colinfo_map.items():
        if info.hidden:
            sheet.hidden_columns.append((column + 1, column + 1))
    for (r, c), note in source.cell_note_map.items():
        budget.take("comments")
        text = _comment(_clean(note.author or ""), note.text or "")
        if text:
            budget.take("chars", len(text))
            sheet.comments[r + 1, c + 1] = text
    return sheet


def _xls_formats(book) -> Dict[int, str]:
    """The formats the file defines itself."""
    from xlrd.formatting import std_format_strings

    return {
        key: fmt.format_str
        for key, fmt in book.format_map.items()
        if fmt.format_str and fmt.format_str != std_format_strings.get(key)
    }


# --- which reader -------------------------------------------------------------------
def _decrypted(source) -> Optional[io.BytesIO]:
    """The workbook when Excel's default password opens it, else None."""
    import msoffcrypto

    try:
        office = msoffcrypto.OfficeFile(source)
        if not office.is_encrypted():
            return None
        out = io.BytesIO()
        try:
            office.load_key(password=_DEFAULT_PASSWORD, verify_password=True)
        except TypeError:  # .xls has no such option; its key is always verified
            office.load_key(password=_DEFAULT_PASSWORD)
        office.decrypt(out)
        out.seek(0)
        return out
    except Exception:  # another password, or a method it does not have
        return None


def _read_ole(filepath: str) -> List[_Sheet]:
    import olefile

    with open(filepath, "rb") as source:
        try:
            with olefile.OleFileIO(source) as ole:
                encrypted = ole.exists("EncryptedPackage")
        except Exception:  # olefile, too, lets errors of any kind out
            raise ExcelError(_DAMAGED) from None
        if encrypted:
            source.seek(0)
            package = _decrypted(source)
            if package is None:
                raise ExcelError(_ENCRYPTED)
            return _read_xlsx(package)
        source.seek(0)
        data = source.read(_MAX_XLS_BYTES + 1)
        try:
            return _read_xls(data)
        except ExcelError as e:
            source.seek(0)
            workbook = _decrypted(source) if str(e) == _ENCRYPTED else None
            if workbook is None:
                raise
            return _read_xls(workbook.read())


def _read(filepath: str) -> List[_Sheet]:
    """The sheets, read by what the file is, not by what it is called."""
    with open(filepath, "rb") as source:
        start = source.read(4096)
    if start.startswith(_ZIP):
        return _read_xlsx(filepath)
    if start.startswith(_OLE):
        return _read_ole(filepath)
    if start[:2] in (b"\x09\x00", b"\x09\x02", b"\x09\x04", b"\x09\x08"):
        with open(filepath, "rb") as source:  # .xls of before 1995
            return _read_xls(source.read(_MAX_XLS_BYTES + 1))
    if not start:
        raise ExcelError("This Excel file is empty.")
    text = start.replace(b"\x00", b"").lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n").lower()
    if b"office:spreadsheet" in text:
        what = "an XML spreadsheet of Excel 2003"
    elif text.startswith(b"<"):
        what = "a web page (HTML)"
    elif b"\x00" not in start or start[:2] in (b"\xff\xfe", b"\xfe\xff"):
        what = "a plain text file"
    else:
        raise ExcelError(_DAMAGED)
    raise ExcelError(
        f"This file is named as an Excel workbook but is {what}. {_SAVE_AS}"
    )


# --- layout ---------------------------------------------------------------------------
class _Line(NamedTuple):
    """One line of a sheet's text."""

    text: str
    # The header the row stands under, repeated in every chunk; "" for none.
    header: str = ""
    table: bool = False
    heading: bool = False  # is itself a header
    gap: bool = False  # an empty row before it


def _laid_out(sheet: _Sheet, budget: _Budget) -> _Sheet:
    """The sheet with its merged texts and comments put into the rows."""
    sheet.rows.sort(key=lambda row: row.number)
    _fill_down(sheet, budget)
    _place_comments(sheet)
    return sheet


def _cell_text(row: _Row, column: int) -> Optional[Tuple[str, str]]:
    at = bisect_left(row.columns, column)
    if at < len(row.columns) and row.columns[at] == column:
        return row.kinds[at], row.texts[at]
    return None


def _with_cells(row: _Row, new: Dict[int, Tuple[str, str]]) -> _Row:
    cells = {c: (k, t) for c, k, t in zip(row.columns, row.kinds, row.texts)}
    cells = dict(sorted({**new, **cells}.items()))
    return _Row(
        row.number,
        tuple(cells),
        "".join(kind for kind, _ in cells.values()),
        [text for _, text in cells.values()],
        row.bold,
    )


def _fill_down(sheet: _Sheet, budget: _Budget) -> None:
    """Repeats a label merged over several rows on each of them.

    Only text, and only on rows that have something: a merged amount is one
    amount, and must not be counted twice.
    """
    merges = sorted(m for m in sheet.merges if m.bottom > m.top)
    active: Dict[int, Tuple[int, str]] = {}  # column -> last row, text
    at = 0
    for index, row in enumerate(sheet.rows):
        for column in [c for c, (last, _) in active.items() if last < row.number]:
            del active[column]
        if active:
            filled = {
                column: (_TEXT, text)
                for column, (_, text) in active.items()
                if _cell_text(row, column) is None
            }
            if filled:
                budget.take("cells", len(filled))
                budget.take("chars", sum(len(text) for _, text in filled.values()))
                sheet.rows[index] = _with_cells(row, filled)
        while at < len(merges) and merges[at].top <= row.number:
            merge = merges[at]
            at += 1
            if merge.top == row.number:
                cell = _cell_text(row, merge.left)
                if cell and cell[0] == _TEXT and len(cell[1]) <= _MAX_REPEAT_CHARS:
                    active[merge.left] = merge.bottom, cell[1]


def _place_comments(sheet: _Sheet) -> None:
    """Gives a cell that has only a comment a place in its row."""
    missing: Dict[int, Dict[int, Tuple[str, str]]] = {}
    for row, column in sheet.comments:
        missing.setdefault(row, {})[column] = (_COMMENT, "")
    if not missing:
        return
    rows = []
    for row in sheet.rows:
        new = missing.pop(row.number, None)
        rows.append(_with_cells(row, new) if new else row)
    for number, new in missing.items():
        rows.append(_with_cells(_Row(number, (), "", [], False), new))
    sheet.rows = sorted(rows, key=lambda row: row.number)


def _in_cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", "<br>")


def _in_paragraph(text: str) -> str:
    text = text.replace("|", "\\|")
    return re.sub(r"^(#{1,6}\s)", r"\\\1", text, flags=re.MULTILINE)


class _Header(NamedTuple):
    first: int  # index of its first row
    last: int
    cells: Dict[int, str]
    typed: Dict[int, str]  # kinds of the row below, by column
    bold: bool


class _Table:
    """The lines of one sheet: text above the table, then one table."""

    def __init__(self, sheet: _Sheet):
        self.sheet = sheet
        self.rows = sheet.rows
        self.wide: Dict[int, List[_Merge]] = {}  # by top row, over several columns
        for merge in sheet.merges:
            if merge.right > merge.left:
                self.wide.setdefault(merge.top, []).append(merge)

    # -- headers
    def _heading_cells(self, index: int) -> Optional[Dict[int, Tuple[str, str]]]:
        """The row's cells if it could head a table, a merged text repeated."""
        row = self.rows[index]
        kinds = set(row.kinds)
        if not kinds <= {_TEXT, _YEAR, _DATE, _COMMENT}:
            return None
        years = [int(t) for k, t in zip(row.kinds, row.texts) if k == _YEAR]
        if any(abs(a - b) > 1 for a, b in zip(years, years[1:])):
            return None  # amounts that look like years
        cells = {}
        for column, kind, text in zip(row.columns, row.kinds, row.texts):
            if kind == _COMMENT:
                continue
            if text.endswith(":") or len(text) > _MAX_REPEAT_CHARS:
                return None
            cells[column] = kind, text
        end = 0
        for merge in sorted(self.wide.get(row.number, ())):
            if merge.left in cells and merge.left > end:  # ranges cannot overlap
                end = merge.right
                span = range(
                    bisect_left(self.columns, merge.left + 1),
                    bisect_right(self.columns, merge.right),
                )
                for at in span:
                    cells.setdefault(self.columns[at], cells[merge.left])
        return cells

    def _header_at(self, first: int, new_block: bool) -> Optional[_Header]:
        """The header starting at this row, of up to three rows.

        Inside a block only a row in bold above one that is not, or one under a
        row of groups (2025 over two columns).
        """
        levels: List[Dict[int, Tuple[str, str]]] = []
        for index in range(first, min(first + 3, len(self.rows) - 1)):
            row = self.rows[index]
            cells = self._heading_cells(index)
            if cells is None or (
                levels and row.number != self.rows[index - 1].number + 1
            ):
                return None
            levels.append(cells)
            marked = row.bold and not self.rows[index + 1].bold
            if (marked or new_block or len(levels) > 1) and self._is_header(
                index, cells, marked, grouped=len(levels) > 1
            ):
                joined: Dict[int, List[str]] = {}
                for level in levels:
                    for column, (_, text) in level.items():
                        texts = joined.setdefault(column, [])
                        if text not in texts:
                            texts.append(text)
                below = self.rows[index + 1]
                return _Header(
                    first,
                    index,
                    {c: " / ".join(texts) for c, texts in sorted(joined.items())},
                    dict(zip(below.columns, below.kinds)),
                    row.bold,
                )
            if row.number not in self.wide or row.columns == (self.columns[0],):
                return None  # only a row of groups, not a title, stands above it
        return None

    def _is_header(
        self,
        index: int,
        cells: Dict[int, Tuple[str, str]],
        marked: bool,
        grouped: bool,
    ) -> bool:
        row, below = self.rows[index], self.rows[index + 1]
        if (
            _TEXT not in row.kinds
            or len({text for _, text in cells.values()}) < 2  # a merged title
            or len(cells) < 0.6 * len(self.columns)
            or len(below.columns) < 2
            or below.number > row.number + 2  # one empty row, as a spacer
        ):
            return False
        kinds = dict(zip(below.columns, below.kinds))
        for column, (kind, text) in cells.items():
            if kind != _TEXT and kinds.get(column, _NUMBER) != _NUMBER:
                return False  # a year or a date heads numbers, not more dates
        number = below.number
        for later in self.rows[index + 1 : index + 11]:
            if later.number > number + 1 or len(later.columns) < 2:
                break  # another table may have the same header
            number = later.number
            for column, text in zip(later.columns, later.texts):
                if column in cells and cells[column][1] == text:
                    return False  # a value of the column, not its name
        if marked:
            return True
        typed = {c for c, kind in kinds.items() if kind in "nydo" and c in cells}
        return bool(typed) and (grouped or len(cells) > 2)

    def _still_holds(
        self, old: _Header, new: _Header, titled: bool, after_gap: bool
    ) -> Optional[bool]:
        """Whether the header in force also heads what follows ``new``, a row
        that could be a header too: a subtotal, a remark. None if unclear."""
        if new.cells == old.cells or new.last > new.first:
            return False
        if not self._continues(old, self.rows[new.last + 1]):
            return False
        if titled:
            at = new.first - 1
            title = self.rows[at]
            heads_block = (
                title.bold
                or title.number in self.wide
                or (at and title.number > self.rows[at - 1].number + 1)
            )
            return False if new.bold or heads_block else None
        if not after_gap or (old.bold and not new.bold):
            return True
        return False if new.bold else None

    @staticmethod
    def _continues(header: _Header, row: _Row) -> bool:
        """Whether a row after an empty one, or after a title, still looks like
        the table's."""
        return len(row.columns) > 1 and all(
            header.typed.get(column, kind).replace("y", "n") == kind.replace("y", "n")
            for column, kind in zip(row.columns, row.kinds)
        )

    # -- lines
    def _texts(self, row: _Row, escape) -> List[str]:
        comments = self.sheet.comments
        texts = [escape(text) for text in row.texts]
        if comments:
            for at, column in enumerate(row.columns):
                comment = comments.get((row.number, column))
                if comment:
                    texts[at] = f"{texts[at]} {escape(comment)}".strip()
        return texts

    def _row_line(self, columns: Iterable[int], texts: Iterable[str]) -> str:
        cells = [""] * len(self.columns)
        for column, text in zip(columns, texts):
            cells[self.places[column]] = text
        return f"| {' | '.join(cells)} |"

    def lines(self, budget: _Budget) -> Iterator[_Line]:
        rows = self.rows
        start = 0
        previous = 0

        def gap(row: _Row) -> bool:
            return bool(previous) and row.number > previous + 1

        alone = len({c for row in rows for c in row.columns}) == 1
        first = min((row.columns[0] for row in rows), default=0)
        # A title, a list of notes: one text in the first column.
        while start < len(rows):
            row = rows[start]
            if not alone and (
                len(row.columns) > 1
                or row.columns[0] != first
                or row.kinds not in (_TEXT, _COMMENT)
            ):
                break
            text = self._texts(row, _in_paragraph)[0]
            budget.take("chars", len(text))
            yield _Line(text, gap=gap(row))
            previous = row.number
            start += 1
        if start == len(rows):
            return

        self.columns = sorted({c for row in rows[start:] for c in row.columns})
        self.places = {column: at for at, column in enumerate(self.columns)}
        budget.take("chars", 3 * len(self.columns) * (len(rows) - start))
        header: Optional[_Header] = None
        header_line = ""
        index = start
        new_block = True
        while index < len(rows):
            row = rows[index]
            after_gap = gap(row)
            titled, new_block = new_block, new_block or after_gap
            in_force = header
            if header and (after_gap or titled) and not self._continues(header, row):
                header = None
            found = (
                self._header_at(index, new_block)
                if new_block or row.bold or row.number in self.wide
                else None
            )
            if found and in_force:
                holds = self._still_holds(in_force, found, titled, after_gap)
                if holds is not False:
                    # Rather no header for the chunks that follow than a wrong one.
                    found, header = None, in_force if holds else None
            # One text alone can be the title of another block.
            new_block = len(row.columns) == 1 and row.kinds == _TEXT
            if found:
                header = found
                header_line = self._row_line(
                    header.cells, map(_in_cell, header.cells.values())
                )
                cells = dict(header.cells)
                for at in range(found.first, found.last + 1):
                    for column in rows[at].columns:
                        comment = self.sheet.comments.get((rows[at].number, column))
                        if comment:
                            cells[column] = f"{cells.get(column, '')} {comment}".strip()
                yield _Line(
                    self._row_line(cells, map(_in_cell, cells.values())),
                    table=True,
                    heading=True,
                    gap=after_gap,
                )
                index = found.last
                new_block = False
            else:
                yield _Line(
                    self._row_line(row.columns, self._texts(row, _in_cell)),
                    header_line if header else "",
                    table=True,
                    gap=after_gap,
                )
            previous = rows[index].number
            index += 1

    def letters(self) -> str:
        return self._row_line(self.columns, map(_column_letters, self.columns))


def _joined_ranges(numbers: Iterable[Tuple[int, int]]) -> List[List[int]]:
    joined: List[List[int]] = []
    for low, high in sorted(numbers):
        if joined and low <= joined[-1][1] + 1:
            joined[-1][1] = max(joined[-1][1], high)
        else:
            joined.append([low, high])
    return joined


def _ranges(numbers: Iterable[Tuple[int, int]], show=str) -> str:
    joined = _joined_ranges(numbers)
    texts = [
        show(low) if low == high else f"{show(low)}-{show(high)}"
        for low, high in joined[:_MAX_RANGES]
    ]
    if len(joined) > _MAX_RANGES:
        texts.append("and others")
    return ", ".join(texts)


def _notes(sheet: _Sheet) -> List[str]:
    notes = list(sheet.notes)
    if sheet.hidden_rows:
        rows = _ranges((n, n) for n in sheet.hidden_rows)
        notes.append(f"hidden in Excel, shown here: rows {rows}")
    if sheet.hidden_columns:
        used = sorted({c for row in sheet.rows for c in row.columns})
        hidden = [
            (used[at], used[at])
            for low, high in _joined_ranges(sheet.hidden_columns)
            for at in range(bisect_left(used, low), bisect_right(used, high))
        ]
        if hidden:
            columns = _ranges(hidden, _column_letters)
            notes.append(f"hidden in Excel, shown here: columns {columns}")
    return [f"[{note}]" for note in notes]


def _title(sheet: _Sheet) -> str:
    name = " ".join(sheet.name.split()) or "?"
    return f"## {name} (hidden sheet)" if sheet.hidden else f"## {name}"


def _sheet_text(sheet: _Sheet, budget: _Budget) -> str:
    """The sheet as Markdown, for /text."""
    blocks = ["\n".join([_title(sheet), *_notes(sheet)])]
    paragraphs: List[str] = []
    table_lines: List[str] = []
    table = _Table(sheet)
    for line in table.lines(budget):
        if line.table:
            if not table_lines:
                rule = f"|{'---|' * len(table.columns)}"
                if line.heading:
                    table_lines += [line.text, rule]
                    continue
                table_lines += [table.letters(), rule]
            table_lines.append(line.text)
        elif paragraphs and not line.gap:
            paragraphs[-1] += f"\n{line.text}"
        else:
            paragraphs.append(line.text)
    blocks += paragraphs
    if table_lines:
        blocks.append("\n".join(table_lines))
    return "\n\n".join(blocks)


# --- chunks for embedding ------------------------------------------------------------
_BAR = re.compile(r"(?<!\\)\|")  # between cells; one in a text is escaped


def _continued(title: str, header: str, line: _Line, at: int, size: int) -> str:
    """What stands before the rest of a line cut at ``at``.

    A row goes on in its own column: its first cell is repeated and those
    already given are left empty, so that no amount moves under another header.
    """
    if line.table:
        cells = _BAR.split(line.text[:at])[1:]
        first = cells[0].strip()
        if len(first) > 60:
            first = f"{first[:59].rstrip(chr(92))}…"
        row = "| " if len(cells) == 1 else f"| {first} |{'  |' * (len(cells) - 2)} "
        lead = "\n".join(part for part in (title, header, row) if part)
        if len(lead) <= size // 2:
            return lead
    # Too wide for that: no header, so that nothing is read under a wrong one.
    return f"{title}\n… "


def _short_header(header: str, most: int) -> str:
    """The header as repeated in every chunk; without a room for it, none."""
    if len(header) <= most:
        return header
    cells = [cell.strip() for cell in _BAR.split(header)[1:-1]]
    each = most // len(cells) - 3
    if each < 4:
        return ""
    cells = [c if len(c) <= each else f"{c[: each - 1]}…" for c in cells]
    return f"| {' | '.join(cells)} |"


def _sheet_chunks(sheet: _Sheet, budget: _Budget, size: int) -> Iterator[Document]:
    """The sheet in chunks of whole rows, each with the sheet's name and header.

    A row longer than a chunk goes on in the next. ``chunk_prefix`` is how many
    characters at the start are repeated, and ``chunk_join`` what the row had at
    the cut; the full text of the file (``GET /documents/{id}/context``) is put
    together with them.
    """
    title = _title(sheet)
    short_title = title if len(title) <= size // 4 else f"{title[: size // 4 - 1]}…"
    headers: Dict[str, str] = {"": ""}
    text, prefix, join = short_title, 0, None

    def document() -> Document:
        metadata = {"sheet": sheet.name}
        if prefix:
            metadata["chunk_prefix"] = prefix
        if join is not None:
            metadata["chunk_join"] = join
        return Document(page_content=text, metadata=metadata)

    notes = [_Line(note) for note in _notes(sheet)]
    lines = _Table(sheet).lines(budget)
    current = ""  # the header the chunk's rows are read under
    full, size = size, size - min(size // 4, _HEADING_ROOM)
    for line in (*notes, *lines):
        separator = "\n\n" if line.gap else "\n"
        left_header = current and line.table and not line.heading and not line.header
        if len(text) + len(separator) + len(line.text) <= size and not left_header:
            text += separator + line.text
        else:
            yield document()
            size = full
            if line.header not in headers:
                headers[line.header] = _short_header(line.header, size // 3)
            header = headers[line.header]
            lead = f"{short_title}\n{header}\n" if header else f"{short_title}\n"
            prefix, join = len(lead), None
            at = 0  # where in the line the chunk goes on
            while len(lead) + len(line.text) - at > size:
                end = at + size - len(lead)
                cut = max(line.text.rfind(" ", at, end), line.text.rfind("\n", at, end))
                if cut <= at + (end - at) // 2:  # a word without an end
                    cut = end - 1 if line.text[end - 1] == "\\" else end
                    join_next = ""
                else:
                    join_next = line.text[cut]
                text = lead + line.text[at:cut]
                yield document()
                at, join = cut + len(join_next), join_next
                lead = _continued(short_title, header, line, at, size)
                prefix = len(lead)
            rest = line.text[at:]
            text = lead + rest
        current = line.text if line.heading else line.header
    yield document()


def join_sheet_chunk(text: str, chunk: str, metadata: dict) -> str:
    """``text`` with a stored chunk of a sheet added, without what it repeats."""
    prefix = metadata.get("chunk_prefix")
    if not isinstance(prefix, int):
        return f"{text.rstrip()}\n\n{chunk}"
    join = metadata.get("chunk_join")
    return f"{text}{join if isinstance(join, str) else chr(10)}{chunk[prefix:]}"


class ExcelLoader:
    """Load a workbook, one Document per sheet with ``metadata.sheet``.

    For embedding (``raw_text=False``) a sheet is given in chunks that fit
    ``CHUNK_SIZE``, so that no row is cut from its header.
    """

    def __init__(self, filepath: str, raw_text: bool = False):
        self.filepath = filepath
        self.raw_text = raw_text
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        with _READERS:
            sheets = _read(self.filepath)
            # Unused sheets (List2, List3) say nothing.
            sheets = [s for s in sheets if s.rows or s.notes]
            budget = _Budget()
            documents: List[Document] = []
            for sheet in sheets:
                if self.raw_text:
                    text = _sheet_text(sheet, budget)
                    documents.append(
                        Document(page_content=text, metadata={"sheet": sheet.name})
                    )
                else:
                    documents.extend(_sheet_chunks(sheet, budget, CHUNK_SIZE))
        for document in documents[:-1] if self.raw_text else ():
            document.page_content += "\n"  # an empty line before the next sheet
        # No file name: it names matters and parties (see PandocDocxLoader).
        logger.info(
            "excel text extraction | Sheets: %d | Chars: %d",
            len(sheets),
            sum(len(document.page_content) for document in documents),
        )
        documents = documents or [Document(page_content="")]
        for document in documents:
            document.metadata["source"] = self.filepath
        return documents

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()
