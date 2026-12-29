"""Number formats: tidy where possible, never another number."""

from decimal import Decimal

import pytest

from app.utils.excel_format import BUILTIN_FORMATS, format_number, format_text

ACCOUNTING = '_-* #,##0.00\\ "Kč"_-;\\-* #,##0.00\\ "Kč"_-;_-* "-"??\\ "Kč"_-;_-@_-'


@pytest.mark.parametrize(
    "value, code, expected",
    [
        ("0.3", "General", "0.3"),
        ("195466.815", "General", "195466.815"),
        ("1234567890123456", "General", "1234567890123456"),
        ("1234.5", ACCOUNTING, "1234.50 Kč"),
        ("-1234.5", ACCOUNTING, "-1234.50 Kč"),
        ("0", ACCOUNTING, "0 Kč"),
        # Half away from zero, on the number as stored.
        ("-1493.745", '#,##0.00\\ "Kč"', "-1493.75 Kč"),
        ("1.005", "0.00", "1.01"),
        ("1234567", "#\\ ##0.00", "1234567.00"),
        # Numbers that are names.
        ("12345", "00000000", "00012345"),
        ("8001011234", "000000\\/0000", "800101/1234"),
        ("11000", "000\\ 00", "110 00"),
        ("777123456", "\\+420\\ 000\\ 000\\ 000", "+420 777 123 456"),
        ("12", "A\\-0000", "A-0012"),
        # Shown with less than is stored: the exact number too.
        ("0.2149", "0%", "21% [0.2149]"),
        ("0.21", "0%", "21%"),
        ("0.004", "0.00", "0.00 [0.004]"),
        ("1234.5", "0", "1235 [1234.5]"),
        ("1234567", "#,##0,", "1235 [1234567]"),
        ("1234567", "0.0,,\\M", "1.2M [1234567]"),
        ("1500", "[>=1000]0.0,\\k;0", "1.5k [1500]"),
        ("500", "[>=1000]0.0,\\k;0", "500"),
        ("1", '[=1]"ano";[=0]"ne"', "ano [1]"),
        # The sign is that of the number, however the format shows it.
        ("-1234", "#,##0;[Red]#,##0", "-1234"),
        ("-5", "#,##0_);(#,##0)", "-5"),
        ("-5", "General;-General", "-5"),
        ("-5", "[$€-2]\\ 0.00;\\-[$€-2]\\ 0.00", "€ -5.00"),
        ("-5", '0 "(ks)"', "-5 (ks)"),
        ("-0.004", "0.00", "-0.00 [-0.004]"),
        # Hidden by the format, not from us.
        ("1234", ";;;", "1234"),
        ("0", '0;-0;"-"', "0"),
        ("5", "[$€-2]\\ #,##0.00", "€ 5.00"),
        ("5", "#,##0.00\\ [$Kč-405]", "5.00 Kč"),
        ("1234.5", "0.00E+00", "1234.5"),
        ("0.5", "# ?/?", "0.5"),
        ("7", '"čl. "0', "čl. 7"),
        # Tags with the name of a language, not its number.
        ("5", "#,##0.00\\ [$Kč-cs-CZ]", "5.00 Kč"),
        ("5", "[$$-en-US]#,##0.00", "$5.00"),
        ("5", "[$€-x-euro2]\\ #,##0.00", "€ 5.00"),
        ("5", "[$-en-US]#,##0.00", "5.00"),
        ("-5", "[$-cs-CZ]General", "-5"),
        ("-5", "0;\u22120", "-5"),
        # Dates, times, durations.
        ("0.5", "[mm]:ss", "12:00:00"),
        ("0.5", "[s]", "12:00:00"),
        ("0.00347222222222222", "mm:ss", "00:05:00"),
        ("46037", "d.m.yyyy", "2026-01-15"),
        ("46037", "[$-405]d. mmmm yyyy", "2026-01-15"),
        ("46037.6", "d.m.yyyy\\ h:mm", "2026-01-15 14:24"),
        ("0.5", "h:mm;@", "12:00"),
        ("1.2604166666667", "[h]:mm", "30:15"),
        ("1.2604166666667", "h:mm", "06:15 [30:15]"),
        ("60", "d.m.yyyy", "60 [not a valid date]"),
        ("10000000", "d.m.yyyy", "10000000 [not a valid date]"),
        ("-1", "d.m.yyyy", "-1 [not a valid date]"),
    ],
)
def test_format(value, code, expected):
    assert format_number(Decimal(value), code) == expected


def test_a_format_not_understood_is_shown_with_the_exact_number():
    assert format_number(Decimal("5"), "0.0x0.0") == "5 [format: 0.0x0.0]"


@pytest.mark.parametrize("code", ['"', "\\", "[>1", ";;;;;", "0;;;;;", "", "_", "*"])
@pytest.mark.parametrize("value", ["1", "0", "-1", "1E400", "1E-400"])
def test_a_broken_format_still_gives_the_number(code, value):
    assert format_number(Decimal(value), code)


def test_an_endless_format_is_not_parsed():
    assert format_number(Decimal("5"), "0" * 100_000).startswith("5 [format: 000")


def test_1904():
    assert format_number(Decimal("0"), "d.m.yyyy", date1904=True) == "1904-01-01"
    assert format_number(Decimal("44575"), "d.m.yyyy", date1904=True) == "2026-01-15"


def test_money_formats_known_only_by_number_have_no_currency():
    assert not any("$" in code for code in BUILTIN_FORMATS.values())
    assert format_number(Decimal("5"), BUILTIN_FORMATS[44]) == "5.00"


def test_text():
    assert format_text("12", '"IČO "@') == "IČO 12"
    assert format_text("abc", ACCOUNTING) == "abc"
