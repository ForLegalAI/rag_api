"""Reading PowerPoint presentations (.pptx, .pptm, .ppsx, .ppsm, .potx, .potm).

One Document per slide, with the slide's number as its page, so that a
citation can point at a slide. A slide gives its title, texts, tables, the
values of charts, SmartArt, comments and speaker notes; what is hidden is read
and marked. Slide numbers and automatic dates are left out, and a footer is
given once, not on every slide.
"""

import re
import threading
import xml.etree.ElementTree as ET
import zipfile
from decimal import InvalidOperation
from itertools import groupby
from typing import Dict, Iterator, List, NamedTuple, Optional, Sequence, Set, Tuple

from langchain_core.documents import Document

from app.config import CHUNK_SIZE, logger
from app.utils.excel_format import GENERAL, exact_number, format_number
from app.utils.ooxml import (
    OLE,
    ZIP,
    Budget,
    Package,
    Relation,
    child,
    children,
    clean,
    comment,
    has_encrypted_package,
    in_cell,
    integer,
    is_true,
    local,
    reading,
    relation_id,
)

POWERPOINT_EXTENSIONS = frozenset({"pptx", "pptm", "ppsx", "ppsm", "potx", "potm"})
# Not read, but recognised, so that the error says what to do.
OTHER_PRESENTATION_EXTENSIONS = frozenset({"ppt", "pps", "pot", "odp"})
POWERPOINT_CONTENT_TYPES = frozenset(
    {
        "application/vnd.ms-powerpoint",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
        "application/vnd.openxmlformats-officedocument.presentationml.template",
        # Content types are compared in lower case.
        "application/vnd.ms-powerpoint.presentation.macroenabled.12",
        "application/vnd.ms-powerpoint.slideshow.macroenabled.12",
        "application/vnd.ms-powerpoint.template.macroenabled.12",
    }
)

_MAX_CHARS = 20_000_000  # text of one presentation
_MAX_PART_BYTES = 128 * 1024 * 1024  # uncompressed XML; pictures are not read
_MAX_ELEMENTS = 5_000_000
_MAX_REPEAT_CHARS = 200  # a longer text of a merged cell is not a label
# Left free in a chunk: in a data-box message the loader puts the attachment's
# heading there, and /embed a line that names the message.
_HEADING_ROOM = 250
_MAX_TITLE_CHARS = 200  # of a title repeated in every chunk of its slide
_MIN_PIECE = 100  # of text in a chunk, however small CHUNK_SIZE is
_LARGE_PICTURE = 0.25  # of the slide: not a logo, perhaps a scanned page
_ROW_TOLERANCE = 0.02  # of the slide's height: shapes that stand side by side

_READERS = threading.BoundedSemaphore(2)

_DAMAGED = "This PowerPoint file is damaged and cannot be read."
_ENCRYPTED = "This PowerPoint file is password-protected. Please remove the password."
_TOO_LARGE = "This PowerPoint file is too large or too complex to read."
_NOT_POWERPOINT = "This file is not a PowerPoint presentation."
_SAVE_AS = "Please open it in PowerPoint and save it as .pptx."


class PowerPointError(ValueError):
    """The file cannot be read; the message is meant for the user."""


class _Budget(Budget):
    def __init__(self) -> None:
        self.elements = _MAX_ELEMENTS
        self.part_bytes = _MAX_PART_BYTES
        self.chars = _MAX_CHARS

    def damaged(self) -> ValueError:
        return PowerPointError(_DAMAGED)

    def encrypted(self) -> ValueError:
        return PowerPointError(_ENCRYPTED)

    def too_large(self) -> ValueError:
        return PowerPointError(_TOO_LARGE)


# --- text of a shape ------------------------------------------------------------------
# What can be read of a shape, a text or a table.
_READABLE = frozenset(
    {"sp", "grpSp", "graphicFrame", "pic", "cxnSp", "r", "fld", "m", "oMath"}
    | {"tbl", "chart", "relIds", "oleObj"}
)


def _choice(e: ET.Element) -> List[ET.Element]:
    """The children, with the first readable of alternatives for each version."""
    found: List[ET.Element] = []
    for item in e:
        if local(item.tag) == "AlternateContent":
            options = [o for o in item if local(o.tag) in ("Choice", "Fallback")]
            for option in options:
                if any(local(part.tag) in _READABLE for part in option):
                    options = [option]
                    break
            if options:
                found += _choice(options[0])
        else:
            found.append(item)
    return found


def _paragraph_text(p: ET.Element) -> str:
    parts: List[Tuple[bool, str]] = []  # struck through, text
    for item in _choice(p):
        name = local(item.tag)
        if name == "br":
            parts.append((False, "\n"))
        elif name in ("r", "fld"):
            parts.append(_run(item))
        elif name not in ("pPr", "endParaRPr"):
            try:
                parts.append((False, _formula(item)))
            except _UnknownFormula:
                parts.append((False, "[a formula is not read]"))
    texts = []
    for struck, group in groupby(parts, key=lambda part: part[0]):
        text = "".join(text for _, text in group)
        texts.append(f"~~{text}~~" if struck and text.strip() else text)
    return clean("".join(texts))


def _run(run: ET.Element) -> Tuple[bool, str]:
    t, style = child(run, "t"), child(run, "rPr")
    text = (t.text or "") if t is not None else ""
    if style is None:
        return False, text
    raised = style.get("baseline", "0")  # 30000, in Strict files 30%
    if text[:1].isdigit() and "-" not in raised and raised.strip("0.%"):
        text = f"^{text}"  # 1000 with a footnote 1 is not 10001
    return style.get("strike", "noStrike") != "noStrike", text


class _UnknownFormula(Exception):
    """A formula with a part that would not read as what it means."""


def _setting(e: ET.Element, name: str, default: str) -> str:
    """A property of a part of a formula: ``dPr/begChr/@val``."""
    for item in children(e, f"{local(e.tag)}Pr"):
        if local(item.tag) == name:
            values = [v for key, v in item.attrib.items() if local(key) == "val"]
            return values[0] if values else ""
    return default


def _formula(e: ET.Element) -> str:
    """A formula in one line: ``(1.05)^(2) × (1)/(12)``."""
    name = local(e.tag)

    def part(which: str) -> str:
        found = child(e, which)
        return _formula(found) if found is not None else ""

    if name == "t":
        return e.text or ""
    if name == "f":
        if _setting(e, "type", "bar") == "noBar":  # one above the other
            raise _UnknownFormula(name)
        return f" ({part('num')})/({part('den')})"  # 2 (1)/(2) can be 2½
    if name in ("sSup", "sSub", "sSubSup"):
        below = f"_({part('sub')})" if name != "sSup" else ""
        above = f"^({part('sup')})" if name != "sSub" else ""
        return f"({part('e')}){below}{above}"
    if name == "rad":
        degree = part("deg")
        return f"√{f'[{degree}]' if degree else ''}({part('e')})"
    if name == "d":
        inside = [_formula(i) for i in e if local(i.tag) == "e"]
        text = _setting(e, "sepChr", "|").join(inside)
        return f"{_setting(e, 'begChr', '(')}{text}{_setting(e, 'endChr', ')')}"
    if name in ("m", "oMathPara", "oMath", "r", "e", "num", "den", "sub", "sup", "deg"):
        inside = [i for i in e if not local(i.tag).endswith("Pr")]
        return "".join(_formula(i) for i in inside)
    raise _UnknownFormula(name)


_BULLETS = frozenset({"buNone", "buChar", "buAutoNum", "buBlip"})


def _own_bullet(properties: Optional[ET.Element]) -> Optional[ET.Element]:
    for item in properties if properties is not None else ():
        if local(item.tag) in _BULLETS:
            return item
    return None


def _style(e: Optional[ET.Element]) -> Dict[str, ET.Element]:
    """The bullets of a list style, by ``lvl1pPr`` to ``lvl9pPr``.

    Looked up once: a style is asked for each of the paragraphs under it.
    """
    levels: Dict[str, ET.Element] = {}
    for item in e if e is not None else ():
        bullet = _own_bullet(item)
        if bullet is not None:
            levels.setdefault(local(item.tag), bullet)
    return levels


_NUMBERS = re.compile(
    r"(arabic|alpha[UL]c|roman[UL]c)(Period|ParenR|ParenBoth|Plain)|arabicDb\w+"
)


def _number(kind: str, value: int) -> str:
    """A list number as PowerPoint writes it: arabicPeriod, alphaLcParenR, …

    A bullet for a number in another script, rather than one not on the slide.
    """
    if kind.startswith("circleNum"):
        return f"({value})"
    if value < 1 or not _NUMBERS.fullmatch(kind):
        return "-"
    text = str(value)
    if kind.startswith("alpha"):
        text = chr(97 + (value - 1) % 26) * min((value - 1) // 26 + 1, 5)
    elif kind.startswith("roman") and value < 4000:
        text, rest = "", value
        for size, letters in (
            *((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c")),
            *((90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix")),
            *((5, "v"), (4, "iv"), (1, "i")),
        ):
            text += letters * (rest // size)
            rest %= size
    if "Uc" in kind:
        text = text.upper()
    if kind.endswith("ParenBoth"):
        return f"({text})"
    if kind.endswith("Plain"):
        return text
    return f"{text})" if kind.endswith("ParenR") else f"{text}."


def _lines(
    body: Optional[ET.Element], styles: Sequence[Dict[str, ET.Element]] = ()
) -> List[str]:
    """The paragraphs of a text body; ``styles`` are those it inherits."""
    if body is None:
        return []
    sources = [_style(child(body, "lstStyle")), *styles]
    lines: List[str] = []
    counts: Dict[int, Tuple[str, int]] = {}  # level -> kind of list, last number
    for p in body:
        text = _paragraph_text(p) if local(p.tag) == "p" else ""
        if not text:
            continue
        own = child(p, "pPr")
        level = integer(own.get("lvl")) if own is not None else 0
        level = min(max(level, 0), 8)
        name = f"lvl{level + 1}pPr"
        bullet = _own_bullet(own)
        for source in sources:  # the nearest one that says anything
            bullet = source.get(name) if bullet is None else bullet
        if bullet is not None and local(bullet.tag) == "buNone":
            bullet = None
        counts = {at: count for at, count in counts.items() if at <= level}
        marker = ""
        if bullet is None or local(bullet.tag) != "buAutoNum":
            counts.pop(level, None)
            marker = "- " if bullet is not None else ""
        else:
            start = integer(bullet.get("startAt"), 1)
            kind = f"{bullet.get('type', 'arabicPeriod')} {start}"
            last = counts.get(level)
            value = last[1] + 1 if last and last[0] == kind else start
            counts[level] = kind, value
            marker = f"{_number(kind.split()[0], value)} "
        indent = "  " * level
        if not marker:
            text = re.sub(r"^(#{1,6}\s)", r"\\\1", text, flags=re.MULTILINE)
        after = "\n" + indent + " " * len(marker)
        lines.append(indent + marker + text.replace("\n", after))
    return lines


# --- shapes ---------------------------------------------------------------------------
class _Box(NamedTuple):
    x: int
    y: int
    width: int
    height: int


class _Placeholder(NamedTuple):
    kind: str  # title, body, ftr, …
    index: str


class _Model(NamedTuple):
    """A placeholder of a layout or a master, which those of slides follow."""

    box: Optional[_Box]
    text: str
    style: Dict[str, ET.Element]


class _Template(NamedTuple):
    by_index: Dict[str, _Model]
    by_kind: Dict[str, _Model]
    body_style: Dict[str, ET.Element] = {}


_NOTHING = _Template({}, {})
_TITLES = frozenset({"title", "ctrTitle"})
_BODIES = frozenset({"body", "obj", "", "subTitle"})
_FURNITURE = frozenset({"sldNum", "dt", "ftr", "hdr"})


def _own_properties(shape: ET.Element) -> Tuple[Optional[ET.Element], List[ET.Element]]:
    """``cNvPr`` of a shape, and what its ``nvPr`` holds."""
    for item in shape:
        if local(item.tag).startswith("nv"):  # nvSpPr, nvPicPr, nvGrpSpPr, …
            return child(item, "cNvPr"), children(item, "nvPr")
    return None, []


def _placeholder(shape: ET.Element) -> Optional[_Placeholder]:
    for item in _own_properties(shape)[1]:
        if local(item.tag) == "ph":
            return _Placeholder(item.get("type", ""), item.get("idx", ""))
    return None


def _box(shape: ET.Element) -> Optional[_Box]:
    holder = shape
    for name in ("spPr", "grpSpPr"):
        found = child(shape, name)
        if found is not None:
            holder = found
    frame = child(holder, "xfrm")
    if frame is None:
        return None
    off, ext = child(frame, "off"), child(frame, "ext")
    if off is None or ext is None:
        return None
    return _Box(
        integer(off.get("x")),
        integer(off.get("y")),
        integer(ext.get("cx")),
        integer(ext.get("cy")),
    )


def _shape_tree(root: ET.Element) -> List[ET.Element]:
    tree = child(root, "cSld")
    tree = child(tree, "spTree") if tree is not None else None
    return _choice(tree) if tree is not None else []


# --- tables, charts, diagrams -----------------------------------------------------------
def _markdown(rows: List[List[str]], budget: Budget) -> str:
    """The first row is the header: Markdown has no table without one."""
    width = max(map(len, rows))
    budget.take("chars", 3 * width * len(rows))
    lines = [f"| {' | '.join(row + [''] * (width - len(row)))} |" for row in rows]
    lines.insert(1, f"|{'---|' * width}")
    return "\n".join(lines)


def _table(table: ET.Element, budget: Budget) -> str:
    """A table, with the label of a merged cell repeated, but not its amount."""
    rows: List[List[str]] = []
    for tr in table:
        if local(tr.tag) != "tr":
            continue
        row: List[str] = []
        for tc in tr:
            if local(tc.tag) != "tc":
                continue
            text = ""
            if is_true(tc.get("hMerge")):
                # Over several columns only a header says something of each.
                if row and not rows:
                    text = _label(row[-1], budget, header=True)
            elif is_true(tc.get("vMerge")):
                if rows and len(row) < len(rows[-1]):
                    text = _label(rows[-1][len(row)], budget)
            else:
                text = in_cell("\n".join(_lines(child(tc, "txBody"))))
            row.append(text)
        rows.append(row)
    if not any(any(row) for row in rows):
        return ""
    return _markdown(rows, budget)


_YEARS = re.compile(r"(19|20)\d\d(\s?[/–-]\s?(\d\d|(19|20)\d\d))?")


def _label(text: str, budget: Budget, header: bool = False) -> str:
    """The text of a merged cell, to be repeated, if it is only a label.

    A text with a digit can be an amount, which must not count twice; a year
    over several columns cannot.
    """
    if len(text) > _MAX_REPEAT_CHARS or (
        any(map(str.isdigit, text)) and not (header and _YEARS.fullmatch(text))
    ):
        return ""
    budget.take("chars", len(text))
    return text


def _points(
    data: Optional[ET.Element], budget: Budget, date1904: bool = False
) -> Dict[int, str]:
    """The values a chart keeps for its series or categories, by position."""
    if data is None:
        return {}
    levels: List[Dict[int, str]] = [{}]
    code, numeric = GENERAL, False
    for e in data.iter():
        name = local(e.tag)
        if name in ("numCache", "numLit"):
            numeric = True
        elif name == "lvl":  # categories in groups, the innermost first
            levels.append({})
        elif name == "formatCode":
            code = e.text or GENERAL
        elif name == "pt":
            v = child(e, "v")
            text = clean((v.text or "") if v is not None else "")
            if numeric:
                text = _value(text, e.get("formatCode") or code, date1904)
            budget.take("chars", len(text))
            levels[-1][integer(e.get("idx"))] = text
    levels = [level for level in levels if level]
    if not levels:
        return {}
    points = levels[0]
    order = sorted(points)
    for outer in levels[1:]:
        label = ""
        budget.take("chars", 10 * len(order))
        for at in order:
            label = outer.get(at, label)
            budget.take("chars", len(label))
            points[at] = f"{label} / {points[at]}" if label else points[at]
    return points


def _value(text: str, code: str, date1904: bool) -> str:
    try:
        return format_number(exact_number(text), code, date1904)
    except (InvalidOperation, ValueError, OverflowError):
        return text


def _chart(root: ET.Element, budget: Budget) -> List[str]:
    """The titles of a chart and of its axes, and its values as a table."""
    title, axes, date1904 = "", [], False
    series, found = [], []
    waiting = [(root, False)]
    while waiting:  # in the order of the file
        e, hidden = waiting.pop()
        name = local(e.tag)
        if name == "date1904":
            date1904 = is_true(e.get("val", "1"))
        elif name == "chart":
            title = _title(e)
        elif name.endswith("Ax") and _title(e):
            axes.append(_title(e))
        if name == "ser":
            found.append((e, hidden))
        elif name != "title":  # read above
            hidden = hidden or name == "extLst"  # series the author filtered out
            waiting += [(item, hidden) for item in reversed(e)]
    for ser, hidden in found:
        names = _points(child(ser, "tx"), budget)
        tx = child(ser, "tx")
        literal = child(tx, "v") if tx is not None else None
        name = " ".join(names.values()) or (
            clean(literal.text or "") if literal is not None else ""
        )
        name = name or f"{len(series) + 1}"
        labels, values = child(ser, "cat"), child(ser, "val")
        labels = labels if labels is not None else child(ser, "xVal")
        values = values if values is not None else child(ser, "yVal")
        shown = _points(values, budget, date1904)
        for at, label in _own_labels(ser).items():
            shown[at] = f"{shown[at]} ({label})" if shown.get(at) else label
        series.append(
            (
                f"{name} (hidden in the chart)" if hidden else name,
                _points(labels, budget, date1904),
                shown,
                _points(child(ser, "bubbleSize"), budget),
            )
        )
    heading = f"[chart: {title}]" if title else "[chart]"
    if axes:
        heading = f"{heading[:-1]}; axes: {', '.join(axes)}]"
    if not any(values for _, _, values, _ in series):
        return [f"{heading[:-1]}, its values are not read]"]
    tables = []
    shared = [labels for _, labels, _, _ in series if labels]
    if all(labels == shared[0] for labels in shared) and not any(s[3] for s in series):
        labels = shared[0] if shared else None
        rows = [["", *(in_cell(name) for name, *_ in series)]]
        places = sorted({at for _, _, values, _ in series for at in values})
        budget.take("chars", len(places) * len(series))  # before it is laid out
        for at in places:
            rows.append(
                [
                    in_cell(_name(labels, at)),
                    *(in_cell(values.get(at, "")) for _, _, values, _ in series),
                ]
            )
        tables.append(_markdown(rows, budget))
    else:  # points with coordinates of their own
        for name, labels, values, sizes in series:
            rows = [["x", in_cell(name), *(["size"] if sizes else [])]]
            for at in sorted(values):
                row = [_name(labels, at), values[at]]
                rows.append(
                    [in_cell(t) for t in row + [sizes.get(at, "")] * bool(sizes)]
                )
            tables.append(_markdown(rows, budget))
    return [heading, *tables]


def _name(labels: Optional[Dict[int, str]], at: int) -> str:
    """What a point is called; its position only where none has a name."""
    return labels.get(at, "") if labels else str(at + 1)


def _title(e: ET.Element) -> str:
    """The title of a chart or an axis, in one line."""
    title = child(e, "title")
    return _in_line(title) if title is not None else ""


def _in_line(tx: ET.Element) -> str:
    """A text typed in a chart, or else that of the cell it is linked to."""
    lines = [_paragraph_text(p) for p in tx.iter() if local(p.tag) == "p"]
    if not any(lines):
        points = [child(pt, "v") for pt in tx.iter() if local(pt.tag) == "pt"]
        lines = [clean(v.text or "") for v in points if v is not None]
    return " ".join(" ".join(lines).split())


# Fields of a label that repeat what the table says already.
_REPEATING_FIELDS = frozenset(
    {"VALUE", "SERIESNAME", "CATEGORYNAME", "XVALUE", "YVALUE", "PERCENTAGE"}
    | {"BUBBLESIZE"}
)


def _own_labels(ser: ET.Element) -> Dict[int, str]:
    """What single points of a series are labelled with, by position."""
    cells: Dict[int, str] = {}  # labels taken from a range of cells
    for extension in children(ser, "extLst"):
        for area in extension:
            for pt in children(area, "dlblRangeCache"):
                v = child(pt, "v")
                if local(pt.tag) == "pt" and v is not None and v.text:
                    cells[integer(pt.get("idx"))] = " ".join(v.text.split())
    labels = dict(cells)
    for label in children(ser, "dLbls"):
        idx, tx = child(label, "idx"), child(label, "tx")
        if local(label.tag) != "dLbl" or idx is None or tx is None:
            continue
        at = integer(idx.get("val"))
        for field in tx.iter():
            kind = field.get("type") if local(field.tag) == "fld" else None
            t = child(field, "t") if kind else None
            if t is not None and kind == "CELLRANGE":
                t.text = cells.get(at, "")
            elif t is not None and kind in _REPEATING_FIELDS:
                t.text = ""
        text = _in_line(tx).strip(" ;,")
        if text:
            labels[at] = text
    return labels


def _diagram(root: ET.Element) -> List[str]:
    """The texts of a SmartArt diagram, as the outline its author typed."""
    texts: Dict[str, str] = {}
    top = ""
    for point in children(root, "ptLst"):
        key = point.get("modelId", "")
        if point.get("type") == "doc":
            top = key
        elif point.get("type", "node") in ("node", "asst"):
            texts[key] = " ".join(" ".join(_lines(child(point, "t"))).split())
    below: Dict[str, List[Tuple[int, str]]] = {}
    for link in children(root, "cxnLst"):
        if link.get("type", "parOf") == "parOf":
            below.setdefault(link.get("srcId", ""), []).append(
                (integer(link.get("srcOrd")), link.get("destId", ""))
            )
    lines = []
    waiting = [(0, key) for _, key in sorted(below.get(top, ()), reverse=True)]
    while waiting:
        level, key = waiting.pop()
        text = texts.pop(key, None)
        if text is None:
            continue  # seen already, or not a text
        if text:
            lines.append(f"{'  ' * min(level, 8)}- {text}")
        waiting += [(level + 1, k) for _, k in sorted(below.get(key, ()), reverse=True)]
    return lines + [f"- {text}" for text in texts.values() if text]


# --- the presentation -------------------------------------------------------------------
_NOTES = "[speaker notes]"
_UNSEEN = "[not visible on the slide]"


class _Chunk(NamedTuple):
    text: str
    # Of a chunk that goes on from the one before: how much of its start only
    # repeats, and what stood between the two. See join_sheet_chunk.
    prefix: Optional[int] = None
    join: str = ""


class _Slide(NamedTuple):
    number: int
    title: str
    hidden: bool
    blocks: List[str]

    def heading(self, longest: Optional[int] = None) -> str:
        title = self.title
        if longest is not None and len(title) > longest:
            title = f"{title[:longest].rstrip()}…"
        heading = f"## Slide {self.number}" + (f": {title}" if title else "")
        return f"{heading} (hidden slide)" if self.hidden else heading

    def text(self) -> str:
        return "\n\n".join([self.heading(), *self.blocks])

    def chunks(self, size: int) -> Iterator[_Chunk]:
        """The slide in parts of about ``size`` that can stand alone.

        Each starts with the slide's heading, and what goes on from the part
        before with its label or the header of its table.
        """
        text = self.text()
        if len(text) <= size:
            yield _Chunk(text)
            return
        blocks, longest = self.blocks, min(_MAX_TITLE_CHARS, size // 4)
        if len(self.title) > longest:
            blocks = [self.title, *blocks]
        heading = text = self.heading(longest)
        started, prefix, joined = False, None, ""
        for block in blocks:
            units = _units(block, size - len(heading) - 2)
            whole = len(heading) + 2 + len(block) <= size
            for at, (join, unit, start) in enumerate(units):
                needed = len(join) + len(block if at == 0 and whole else unit)
                if started and len(text) + needed > size:
                    yield _Chunk(text, prefix, joined)
                    text = f"{heading}\n\n{start}"
                    prefix, joined = len(text), join
                    text += unit
                else:
                    text += (join if started else "\n\n") + unit
                started = True
        yield _Chunk(text, prefix, joined)


class _Unit(NamedTuple):
    """A piece of a block that is not cut any more."""

    join: str  # what stands before it
    text: str
    start: str = ""  # what to repeat before it at the start of a chunk


def _units(block: str, size: int) -> List[_Unit]:
    lines = block.split("\n")
    count, is_table = int(lines[0] in (_NOTES, _UNSEEN)), False
    if block.startswith("| ") and len(lines) > 1 and lines[1].startswith("|---"):
        count, is_table = 2, True
    label = "\n".join(lines[:count])
    if len(label) > size // 3:
        label, count = "", 0
    start = f"{label}\n" if label else ""
    size = max(size - len(start), _MIN_PIECE)
    units = []
    for line in lines[count:]:
        if len(line) <= size:
            units.append(_Unit("\n", line, start))
        elif is_table and label:
            units += _cut_row(line, size, start)
        else:
            units += [_Unit(join, text, start) for join, text in _cut(line, size)]
    if label:
        units = [_Unit("", start + units[0].text if units else label), *units[1:]]
    return [_Unit("\n\n", units[0].text), *units[1:]]


def _cut(line: str, size: int) -> Iterator[Tuple[str, str]]:
    """A long line cut between words, each piece with what stood before it."""
    join, at = "\n", 0
    while len(line) - at > size:
        end = line.rfind(" ", at + size // 2, at + size)
        cut = end if end > at else at + size
        if line[cut - 1] == "\\":  # of an escaped bar
            cut -= 1
            end = at
        yield join, line[at:cut]
        join, at = (" ", cut + 1) if end > at else ("", cut)
    yield join, line[at:]


_BAR = re.compile(r"(?<!\\)\|")


def _cut_row(line: str, size: int, start: str) -> Iterator[_Unit]:
    """A long row of a table. What goes on in another chunk stays in its own
    column, after the row's first cell; else nothing of the table is repeated."""
    first = _BAR.split(line, maxsplit=2)[1].strip()
    first = first if len(first) <= size // 6 else ""
    longest = len(first) + 3 * len(_BAR.findall(line)) + 3
    if longest > size // 2:
        yield from (_Unit(join, text) for join, text in _cut(line, size))
        return
    bars = 0
    for join, text in _cut(line, size - longest):
        before = f"| {first} |" + "  |" * (bars - 2) + " " if bars > 1 else "| "
        yield _Unit(join, text, start + (before if bars else ""))
        bars += len(_BAR.findall(text))


class _Pptx(Package):
    def __init__(self, archive: zipfile.ZipFile, budget: _Budget):
        super().__init__(archive, budget)
        self.templates: Dict[str, _Template] = {}
        self.authors: Dict[str, str] = {}
        self.footers: Set[str] = set()
        self.size = (0, 0)

    def slides(self) -> Iterator[_Slide]:
        name = self.main_part("ppt/presentation.xml")
        if name.lower() not in self.names:
            raise PowerPointError(self._other_kind())
        root = self.tree(name)
        if local(root.tag) != "presentation":
            raise PowerPointError(_NOT_POWERPOINT)
        relations = self.relations(name)
        size = child(root, "sldSz")
        if size is not None:
            self.size = integer(size.get("cx")), integer(size.get("cy"))
        for relation in relations.values():
            if relation.kind in ("commentAuthors", "authors"):
                for e in self.tree(relation.target):
                    self.authors[e.get("id", "")] = clean(e.get("name") or "")
        for number, e in enumerate(children(root, "sldIdLst"), 1):
            relation = relations.get(relation_id(e))
            if relation is None:
                raise self.budget.damaged()
            yield self._slide(relation.target, number)

    def _other_kind(self) -> str:
        if "content.xml" in self.names:
            return f"OpenDocument presentations (.odp) are not supported. {_SAVE_AS}"
        return _NOT_POWERPOINT

    # -- layouts and masters
    def _template(self, name: str) -> _Template:
        if name not in self.templates:
            self.templates[name] = _NOTHING  # should it refer to itself
            root = self.tree(name)
            by_index: Dict[str, _Model] = {}
            by_kind: Dict[str, _Model] = {}
            for shape in _shape_tree(root):
                placeholder = _placeholder(shape)
                if placeholder:
                    body = child(shape, "txBody")
                    model = _Model(
                        _box(shape),
                        _plain(body),
                        _style(child(body, "lstStyle") if body is not None else None),
                    )
                    by_index.setdefault(placeholder.index, model)
                    by_kind.setdefault(_kind(placeholder), model)
            styles = child(root, "txStyles")
            self.templates[name] = _Template(
                by_index,
                by_kind,
                _style(child(styles, "bodyStyle") if styles is not None else None),
            )
        return self.templates[name]

    def _templates_of(self, relations: Dict[str, Relation]) -> List[_Template]:
        """The layout of a slide and its master."""
        found = []
        for kind in ("slideLayout", "slideMaster"):
            relation = next((r for r in relations.values() if r.kind == kind), None)
            if relation is None:
                break
            found.append(self._template(relation.target))
            relations = self.relations(relation.target)
        return found + [_NOTHING] * (2 - len(found))

    # -- a slide
    def _slide(self, name: str, number: int) -> _Slide:
        root = self.tree(name)
        if local(root.tag) != "sld":
            raise self.budget.damaged()
        relations = self.relations(name)
        reader = _SlideReader(self, relations, self._templates_of(relations))
        blocks = reader.blocks(_shape_tree(root))
        if reader.large_pictures or (reader.pictures and not blocks):
            blocks.append("[a picture on this slide is not read]")
        blocks += self._comments(relations)
        blocks += self._notes(relations)
        hidden = root.get("show") in ("0", "false")
        slide = _Slide(number, reader.title, hidden, blocks)
        self.budget.take("chars", len(slide.text()))
        return slide

    def _notes(self, relations: Dict[str, Relation]) -> List[str]:
        for relation in relations.values():
            if relation.kind == "notesSlide":
                lines: List[str] = []
                for shape in _shape_tree(self.tree(relation.target)):
                    placeholder = _placeholder(shape)
                    if placeholder is None or placeholder.kind == "body":
                        lines += _lines(child(shape, "txBody"))
                if lines:
                    return [f"{_NOTES}\n" + "\n".join(lines)]
        return []

    def _comments(self, relations: Dict[str, Relation]) -> List[str]:
        texts = []
        for relation in relations.values():
            if relation.kind != "comments":
                continue
            for e in self.tree(relation.target).iter():
                if local(e.tag) in ("cm", "reply"):
                    text = child(e, "text")  # until 2021; now a text body
                    texts.append(
                        comment(
                            self.authors.get(e.get("authorId", ""), ""),
                            (
                                (text.text or "")
                                if text is not None
                                else _plain(child(e, "txBody"))
                            ),
                        )
                    )
        texts = [text for text in texts if text]
        return ["\n".join(texts)] if texts else []


def _plain(body: Optional[ET.Element]) -> str:
    if body is None:
        return ""
    return clean("\n".join(_paragraph_text(p) for p in body if local(p.tag) == "p"))


def _kind(placeholder: _Placeholder) -> str:
    """The kind by which a placeholder follows those of the master."""
    if placeholder.kind in _TITLES:
        return "title"
    return "body" if placeholder.kind in _BODIES else placeholder.kind


# What PowerPoint, Google Slides and LibreOffice write into a placeholder nobody
# has filled in. It is normally only in the layout, but some programs that write
# .pptx copy it onto the slide.
_CLICK = re.compile(r"(double[- ])?(click|tap)|(dvojitým )?(klepnutím|klikn)", re.I)
_PROMPT = re.compile(
    r"(double[- ])?(click|tap) (icon )?to (add|edit|insert) (an? |the )?"
    r"(title|subtitle|text|notes|outline|picture|table|chart|content"
    r"|(the )?master (title|subtitle|text) styles?|(title|outline) text format)"
    r"|(klepnutím|kliknutím) (na ikonu )?"
    r"(lze (upravit|přidat|vložit)|přidáte|vložíte|upravíte|pridáte|upravte) "
    r"(nadpis|podnadpis|text|poznámky|obrázek|tabulku|graf"
    r"|(styly?|štýly?)( předlohy| predlohy)?( nadpisů| podnadpisů| textu"
    r"| nadpisu| nadpisov| podnadpisu| podnadpisov)?)",
    re.IGNORECASE,
)
_LEVEL = re.compile(
    r"(second|third|fourth|fifth) level|(druhá|třetí|čtvrtá|pátá|tretia|štvrtá|piata) úroveň",
    re.IGNORECASE,
)


def _is_prompt(text: str, models: List[_Model]) -> bool:
    """Whether a placeholder says only what to put there.

    That a text is the layout's is not enough: a title "Agenda" may well be
    typed on a layout that says so. Nor is "Click to add": it may be a manual.
    """
    if _CLICK.match(text) and any(text == model.text for model in models):
        return True
    first, *others = text.split("\n")
    return bool(_PROMPT.fullmatch(first.rstrip("."))) and all(
        _LEVEL.fullmatch(line) for line in others
    )


class _SlideReader:
    """The blocks of one slide, in the order they are read."""

    def __init__(
        self, pptx: _Pptx, relations: Dict[str, Relation], templates: List[_Template]
    ):
        self.pptx = pptx
        self.relations = relations
        self.layout, self.master = templates
        self.title = ""
        self.pictures = self.large_pictures = False

    def blocks(self, shapes: List[ET.Element]) -> List[str]:
        blocks: List[str] = []
        footers: List[str] = []
        for shape in self._in_order(shapes):
            placeholder = _placeholder(shape)
            if placeholder and placeholder.kind in _FURNITURE:
                footers += self._footer(shape, placeholder.kind)
                continue
            models = self._models(placeholder)
            if placeholder:
                text = _plain(child(shape, "txBody"))
                if _is_prompt(text, models):
                    continue
                if placeholder.kind in _TITLES and text and not self.title:
                    self.title = " ".join(text.split())
                    continue
            if local(shape.tag) == "pic" and self._is_large(shape):
                self.large_pictures = True
            found = self._shape(shape, placeholder, models)
            if found and self._is_out_of_sight(shape):
                blocks += self._unseen(found)
            else:
                blocks += found
        return blocks + footers

    # -- where a shape stands
    def _models(self, placeholder: Optional[_Placeholder]) -> List[_Model]:
        """What a placeholder follows: that of the layout, then the master's."""
        if placeholder is None:
            return []
        kind = _kind(placeholder)
        found = [
            (
                self.layout.by_index.get(placeholder.index)
                if placeholder.index
                else self.layout.by_kind.get(kind)
            ),
            self.master.by_kind.get(kind),
        ]
        return [model or _Model(None, "", {}) for model in found]

    def _place(self, shape: ET.Element) -> Optional[_Box]:
        boxes = [_box(shape), *(m.box for m in self._models(_placeholder(shape)))]
        return next((box for box in boxes if box), None)

    def _in_order(self, shapes: List[ET.Element]) -> List[ET.Element]:
        """From top to bottom; those side by side from left to right."""
        placed = [(self._place(shape) or _Box(0, 0, 0, 0), shape) for shape in shapes]
        placed.sort(key=lambda item: item[0].y)
        tolerance = self.pptx.size[1] * _ROW_TOLERANCE
        ordered: List[ET.Element] = []
        row: List[Tuple[_Box, ET.Element]] = []
        for item in [*placed, None]:
            if row and (item is None or item[0].y - row[0][0].y > tolerance):
                row.sort(key=lambda entry: entry[0].x)
                ordered += [shape for _, shape in row]
                row = []
            if item is not None:
                row.append(item)
        return ordered

    def _is_out_of_sight(self, shape: ET.Element) -> bool:
        properties = _own_properties(shape)[0]
        if properties is not None and is_true(properties.get("hidden")):
            return True
        box, (width, height) = self._place(shape), self.pptx.size
        return bool(box and width and height) and (
            box.x >= width
            or box.y >= height
            or box.x + box.width < 0
            or box.y + box.height < 0
        )

    def _is_large(self, shape: ET.Element) -> bool:
        box, (width, height) = self._place(shape), self.pptx.size
        return box is not None and (
            box.width * box.height >= _LARGE_PICTURE * width * height
        )

    @staticmethod
    def _unseen(blocks: List[str]) -> List[str]:
        """Marks what a shape says that is hidden or beside the slide."""
        return [
            block if block.startswith(_UNSEEN) else f"{_UNSEEN}\n{block}"
            for block in blocks
        ]

    # -- what it says
    def _footer(self, shape: ET.Element, kind: str) -> List[str]:
        """A footer or a typed date, the first time it appears."""
        body = child(shape, "txBody")
        text = " ".join(_plain(body).split())
        automatic = kind == "sldNum" or (
            kind == "dt"
            and body is not None
            and any(local(e.tag) == "fld" for e in body.iter())
        )
        if not text or automatic or text in self.pptx.footers:
            return []
        self.pptx.footers.add(text)
        return [f"[{'date' if kind == 'dt' else 'footer'}: {text}]"]

    def _shape(
        self,
        shape: ET.Element,
        placeholder: Optional[_Placeholder],
        models: List[_Model],
    ) -> List[str]:
        name = local(shape.tag)
        if name == "grpSp":
            blocks: List[str] = []
            for item in self._in_order(_choice(shape)):
                found = self._shape(item, None, [])
                properties = _own_properties(item)[0]
                if properties is not None and is_true(properties.get("hidden")):
                    found = self._unseen(found)
                blocks += found
            return blocks
        if name == "graphicFrame":
            return self._graphic(shape)
        if name == "pic":
            self.pictures = True
            return []
        if name not in ("sp", "cxnSp"):
            if name in ("nvGrpSpPr", "grpSpPr", "extLst"):  # of the group itself
                return []
            return ["[an object on this slide is not read]"]
        styles = [model.style for model in models]
        if placeholder and _kind(placeholder) == "body":
            if placeholder.kind != "subTitle":
                styles.append(self.master.body_style)
        lines = _lines(child(shape, "txBody"), styles)
        return ["\n".join(lines)] if lines else []

    def _graphic(self, frame: ET.Element) -> List[str]:
        for data in children(frame, "graphic"):
            for e in _choice(data):
                name = local(e.tag)
                if name == "tbl":
                    table = _table(e, self.pptx.budget)
                    return [table] if table else []
                if name == "chart":
                    return self._chart(e)
                if name == "relIds":
                    relation = self.relations.get(relation_id(e, "dm"))
                    if relation is None:
                        return ["[a diagram that cannot be read]"]
                    lines = _diagram(self.pptx.tree(relation.target))
                    return ["\n".join(lines)] if lines else []
                if name == "oleObj":
                    kind = clean(e.get("progId") or "")
                    return [f"[an embedded object ({kind or '?'}) is not read]"]
        return ["[an object on this slide is not read]"]

    def _chart(self, e: ET.Element) -> List[str]:
        relation = self.relations.get(relation_id(e))
        if relation is None or relation.kind != "chart":
            return ["[a chart, its values are not read]"]
        blocks = _chart(self.pptx.tree(relation.target), self.pptx.budget)
        relations = self.pptx.relations(relation.target).values()
        if any(relation.kind == "chartUserShapes" for relation in relations):
            blocks.append("[what is drawn into the chart is not read]")
        return blocks


def _read(filepath: str) -> List[_Slide]:
    """The slides, read by what the file is, not by what it is called."""
    budget = _Budget()
    with open(filepath, "rb") as source:
        start = source.read(8)
        if start.startswith(OLE):
            source.seek(0)
            if has_encrypted_package(source, budget):
                raise budget.encrypted()
            raise PowerPointError(
                f"Legacy PowerPoint files (.ppt) are not supported. {_SAVE_AS}"
            )
    if not start:
        raise PowerPointError("This PowerPoint file is empty.")
    if not start.startswith(ZIP):
        raise PowerPointError(_NOT_POWERPOINT)
    with reading(budget), zipfile.ZipFile(filepath) as archive:
        return list(_Pptx(archive, budget).slides())


class PowerPointLoader:
    """Load a presentation, one Document per slide, its number as ``page``."""

    def __init__(self, filepath: str, raw_text: bool = False):
        self.filepath = filepath
        self.raw_text = raw_text
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        with _READERS:
            slides = _read(self.filepath)
        # No file name: it names matters and parties (see PandocDocxLoader).
        logger.info(
            "powerpoint text extraction | Slides: %d | Chars: %d",
            len(slides),
            sum(len(slide.text()) for slide in slides),
        )
        if self.raw_text:
            ends = ["\n"] * (len(slides) - 1) + [""]  # an empty line
            chunks = [(s, _Chunk(s.text() + end)) for s, end in zip(slides, ends)]
        else:
            size = max(CHUNK_SIZE - _HEADING_ROOM, CHUNK_SIZE // 2)
            chunks = [
                (slide, chunk)
                for slide in slides
                if slide.blocks or slide.title  # nothing to find in "Slide 7"
                for chunk in slide.chunks(size)
            ]
        documents = []
        for slide, chunk in chunks:
            metadata = {"page": slide.number, "slide": slide.number}
            # A longer one is cut again, and each half would lose the prefix.
            if chunk.prefix is not None and len(chunk.text) <= CHUNK_SIZE:
                metadata.update(chunk_prefix=chunk.prefix, chunk_join=chunk.join)
            documents.append(Document(page_content=chunk.text, metadata=metadata))
        documents = documents or [Document(page_content="")]
        for document in documents:
            document.metadata["source"] = self.filepath
        return documents

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()
