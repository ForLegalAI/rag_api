"""Excel number formats: a stored number as the text a person sees.

Not a full renderer. The rule is that a number may look plainer than in Excel,
but never change its sign, size or unit: sign and digits come from the stored
value, and the format adds only decimals, percent, unit text, zero padding and
scaling. Where the display hides something, the exact value follows in
brackets; a format that is not understood is shown next to the exact value.

There are no thousands separators, and dates are ISO: both read the same in
Czech and in English.
"""

import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from decimal import ROUND_HALF_UP, Context, Decimal
from functools import lru_cache
from typing import List, Optional, Tuple

GENERAL = "General"
_MAX_CODE = 1000  # Excel allows about 250 characters

# Formats a file refers to by number only. 5-8 and 41-44 are money in the
# currency of whoever opens the file, so without a definition there is none.
BUILTIN_FORMATS = {
    0: GENERAL,
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    5: "#,##0",
    6: "#,##0",
    7: "#,##0.00",
    8: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "yyyy-mm-dd",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "yyyy-mm-dd h:mm",
    37: "#,##0",
    38: "#,##0",
    39: "#,##0.00",
    40: "#,##0.00",
    41: "#,##0",
    42: "#,##0",
    43: "#,##0.00",
    44: "#,##0.00",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mm:ss.0",
    48: "##0.0E+0",
    49: "@",
    # Dates in East Asian versions of Excel.
    **{number: "yyyy-mm-dd" for number in (*range(27, 37), *range(50, 59))},
}

_DIGITS = Context(prec=15, rounding=ROUND_HALF_UP)  # what Excel keeps of a number
_SPACES = re.compile(r"[ \u00a0\u202f]+")
_CONDITION = re.compile(r"(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$")
_TOKEN = re.compile(
    r'"(?P<quoted>[^"]*)"?'
    r"|\\(?P<escaped>.)"
    r"|[_*](?P<skipped>.)"  # as wide as the character, or filled with it
    r"|\[(?P<bracket>[^\]]*)\]"
    r"|(?P<general>general)"
    r"|(?P<ampm>am/pm|a/p)"
    r"|(?P<exponent>e[+-])"
    r"|(?P<date>[ymdhs]+)"
    r"|(?P<digit>[0#?])"
    r"|(?P<other>.)",
    re.IGNORECASE | re.DOTALL,
)


@dataclass(frozen=True)
class _Section:
    kind: str  # number, general, date, text, literal or unknown
    condition: Optional[Tuple[str, Decimal]] = None
    prefix: str = ""
    suffix: str = ""
    whole: Tuple[Tuple[str, bool], ...] = ()  # (character, is a placeholder)
    least_decimals: int = 0
    most_decimals: int = 0
    percent: int = 0
    thousands: int = 0  # shown divided by 1000 this many times
    has_date: bool = False
    elapsed: bool = False  # [h]:mm, not a time of day
    seconds: bool = False


_NUMERAL = re.compile(r"[+-]?([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?$")


def exact_number(value: str) -> Decimal:
    """A stored number, without the noise of its last binary digit."""
    if not _NUMERAL.match(value):  # float() takes more: 1_000, nan
        raise ValueError(value)
    if value.lstrip("-").isdigit():
        return Decimal(value)
    number = float(value)
    if number in (float("inf"), float("-inf")):
        raise ValueError(value)
    return Decimal(repr(number))


def plain_number(value: Decimal) -> str:
    """The number itself: up to 15 digits, no exponent, no needless zeros."""
    if not value:
        return "0"
    if not -20 < value.adjusted() < 25:
        return str(_DIGITS.plus(value).normalize())
    if value != value.to_integral_value():
        value = _DIGITS.plus(value)
    text = f"{value:f}"
    return text.rstrip("0").rstrip(".") if "." in text else text


def _split_sections(code: str) -> List[str]:
    sections, start = [], 0
    for match in _TOKEN.finditer(code):
        if match["other"] == ";":
            sections.append(code[start : match.start()])
            start = match.end()
    return [*sections, code[start:]]


def _parse_section(code: str) -> _Section:
    condition = None
    prefix = suffix = ""
    whole: List[Tuple[str, bool]] = []
    decimals: List[str] = []
    in_decimals = general = text = False
    percent = commas = 0
    letters = ""
    known = True
    elapsed = fraction = False
    for match in _TOKEN.finditer(code):
        kind = match.lastgroup
        value = match[kind]
        literal = None
        if kind in ("quoted", "escaped"):
            literal = value
        elif kind == "skipped":
            literal = " "
        elif kind == "bracket":
            found = _CONDITION.match(value)
            if found:
                condition = (found[1], Decimal(found[2]))
            elif value.startswith("$"):  # [$Kč-405], [$Kč-cs-CZ]; [$-405] is a language
                literal = value[1:].split("-", 1)[0]
            elif value and not value.lower().strip("hms"):
                elapsed = True
                letters += value.lower()
            # else a colour
        elif kind == "general":
            general = True
        elif kind == "ampm":
            letters += "h"
        elif kind == "date":
            letters += value.lower()
        elif kind == "exponent":
            fraction = True  # shown as the plain number
        elif kind == "digit":
            commas = 0
            if in_decimals:
                known = known and not suffix
                decimals.append(value)
            else:
                whole.extend((c, False) for c in suffix)
                suffix = ""
                whole.append((value, True))
        elif value == ".":
            if in_decimals or suffix:
                known = known and bool(letters)
                literal = value if letters else None
            else:
                in_decimals = True
        elif value == ",":
            if whole or in_decimals:
                commas += 1
            else:
                literal = value
        elif value == "%":
            percent += 1
            literal = value
        elif value == "@":
            text = True
        elif value == "/" and whole and not letters:
            fraction = True
            known = known and all(c != "0" for c, _ in whole[-2:])
        else:
            literal = value
        if literal:
            if whole or in_decimals or general or text:
                suffix += literal
            else:
                prefix += literal

    if letters:
        # ss.000 is a time; other digits next to date letters are not known.
        if any(c != "0" for c in decimals) or any(is_digit for _, is_digit in whole):
            return _Section("unknown", condition)
        return _Section(
            "date",
            condition,
            has_date="y" in letters
            or "d" in letters
            or not ("h" in letters or "s" in letters),
            elapsed=elapsed,
            # A format of only minutes and seconds would read as hours.
            seconds="s" in letters or "h" not in letters,
        )
    if not known or (in_decimals and not whole and not decimals):
        return _Section("unknown", condition)
    if fraction:
        return _Section("general", condition)
    if general or text:
        return _Section("text" if text else "general", condition, prefix, suffix)
    if not whole and not decimals:
        return _Section("literal", condition, prefix + suffix)
    return _Section(
        "number",
        condition,
        prefix,
        suffix,
        tuple(whole),
        sum(c == "0" for c in decimals),
        len(decimals),
        percent,
        commas,
    )


@lru_cache(maxsize=4096)
def _sections(code: str) -> Tuple[_Section, ...]:
    if len(code) > _MAX_CODE:
        return (_Section("unknown"),)
    return tuple(_parse_section(section) for section in _split_sections(code)[:4])


def _holds(condition: Tuple[str, Decimal], value: Decimal) -> bool:
    sign, limit = condition
    return {
        "<": value < limit,
        "<=": value <= limit,
        ">": value > limit,
        ">=": value >= limit,
        "=": value == limit,
        "<>": value != limit,
    }[sign]


def _choose(sections: Tuple[_Section, ...], value: Decimal) -> _Section:
    numeric = sections[:3]
    if any(section.condition for section in numeric):
        for section in numeric:
            if section.condition is None or _holds(section.condition, value):
                return section
        return _Section("unknown")
    if value < 0 and len(numeric) > 1:
        return numeric[1]
    if not value and len(numeric) > 2:
        return numeric[2]
    return numeric[0]


def _fill(whole: Tuple[Tuple[str, bool], ...], digits: str) -> str:
    """Digits put into the placeholders from the right: 000000/0000."""
    out: List[str] = []
    left = [c for c, is_digit in whole if is_digit]
    for character, is_digit in reversed(whole):
        if is_digit:
            left.pop()
            if digits:
                out.append(digits[-1])
                digits = digits[:-1]
            elif character == "0":
                out.append("0")
            if not left:  # the first placeholder takes all that is left
                out.append(digits[::-1])
        elif character in " \u00a0" and all(c == "#" for c in left):
            continue  # a space between thousands
        elif digits or "0" in left:
            out.append(character)
    return "".join(out)[::-1]


def _joined(section: _Section, value: Decimal, number: str) -> str:
    """``number``, without a sign, between the words of its format.

    The sign is always written here: formats show a negative number by a minus
    of their own, by brackets, or only by a colour.
    """
    prefix, suffix = section.prefix, section.suffix
    # "-"?? is how the accounting formats show zero; A-0000 is a number's own.
    dash = prefix.strip() == "-" or (
        prefix.endswith("-") and not any(c == "0" for c, _ in section.whole)
    )
    if value < 0 or dash:
        if "(" in prefix:
            suffix = suffix.replace(")", "", 1)
        spaced = prefix[-1:].isspace()
        prefix = prefix.strip("-\u2012\u2013\u2212( \u00a0") + (" " if spaced else "")
    if value < 0:
        number = f"-{number}"
    return _SPACES.sub(" ", f"{prefix}{number}{suffix}").strip()


def _number(value: Decimal, section: _Section) -> str:
    size = abs(value).scaleb(2 * section.percent - 3 * section.thousands)
    size = _DIGITS.plus(size) if size != size.to_integral_value() else size
    shown = size.quantize(
        Decimal(1).scaleb(-section.most_decimals),
        rounding=ROUND_HALF_UP,
        context=Context(prec=400),
    )
    digits, _, decimals = f"{shown:f}".partition(".")
    while len(decimals) > section.least_decimals and decimals.endswith("0"):
        decimals = decimals[:-1]
    number = _fill(section.whole, digits.lstrip("0")) or "0"
    if decimals:
        number += f".{decimals}"

    text = _joined(section, value, number)
    error = abs(shown - size)
    money = section.most_decimals >= 2 and not section.percent and size >= 1
    if value and (section.thousands or (error > size / 10000 and not money)):
        text += f" [{plain_number(value)}]"
    return text


def _clock(seconds: int, with_seconds: bool) -> str:
    text = f"{seconds // 3600:02d}:{seconds // 60 % 60:02d}"
    return f"{text}:{seconds % 60:02d}" if with_seconds else text


def _date(value: Decimal, section: _Section, date1904: bool) -> str:
    seconds = int((value * 86400).to_integral_value(rounding=ROUND_HALF_UP))
    days, rest = divmod(seconds, 86400)
    precise = section.seconds or bool(rest % 60)
    invalid = f"{plain_number(value)} [not a valid date]"
    if section.elapsed:
        text = _clock(abs(seconds), precise)
        return f"-{text}" if seconds < 0 else text
    if not section.has_date and 0 <= value < 1:
        return _clock(rest, precise) if not days else "24:00"
    if not section.has_date and 1 <= value < 366:
        # A sum of hours in a format for the time of day: 30:15 shown as 6:15.
        shown = _clock(rest, precise)
        return f"{shown} [{_clock(seconds, precise)}]"
    if date1904:
        start = datetime(1904, 1, 1)
    elif days >= 61:
        start = datetime(1899, 12, 30)
    elif 1 <= days < 60:  # Excel counts a 29 February 1900
        start = datetime(1899, 12, 31)
    else:
        return invalid if value else "0"
    if value < 0 or days > 2958465:
        return invalid
    moment = start + timedelta(days=days)
    text = f"{moment:%Y-%m-%d}" if moment.year >= 1000 else str(moment.date())
    return f"{text} {_clock(rest, precise)}" if rest else text


def format_number(value: Decimal, code: str, date1904: bool = False) -> str:
    """The text of a number cell with this format code."""
    if code == GENERAL:
        return plain_number(value)
    section = _choose(_sections(code), value)
    if not -300 < value.adjusted() < 300 and value:
        return plain_number(value)
    if section.kind == "number":
        return _number(value, section)
    if section.kind == "date":
        return (
            _date(value, section, date1904)
            if abs(value) < 10**8
            else f"{plain_number(value)} [not a valid date]"
        )
    exact = plain_number(value)
    if section.kind in ("general", "text"):
        return _joined(section, value, exact.lstrip("-"))
    if section.kind == "literal":  # [=1]"ano", or nothing at all
        words = section.prefix.strip("-() \u00a0")
        return f"{words} [{exact}]" if words else exact
    return f"{exact} [format: {code[:80]}]"


def is_date_format(code: str) -> bool:
    return code != GENERAL and _sections(code)[0].kind == "date"


def format_text(text: str, code: str) -> str:
    """A text cell: its format can add words around it (``"IČO "@``)."""
    if "@" not in code or code == "@":
        return text
    for section in reversed(_sections(code)):
        if section.kind == "text":
            return f"{section.prefix}{text}{section.suffix}".strip()
    return text
