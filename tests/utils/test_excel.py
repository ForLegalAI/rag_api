"""Reading .xlsx and .xls: every value under its own column, nothing silent."""

import io
import random
import re
import time
import zipfile

import msoffcrypto
import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.utils.datetime import CALENDAR_MAC_1904

from app.config import CHUNK_SIZE
from app.routes.document_routes import (
    _prepare_documents_sync,
    extract_text_from_documents,
)
from app.utils import excel, ooxml
from app.utils.document_loader import get_loader, process_documents
from app.utils.excel import ExcelError, ExcelLoader
from tests.utils.excel_fixtures import (
    FIXTURES,
    STRICT,
    XLS,
    XLSX,
    book,
    replaced,
    rows_xml,
    saved,
    shared,
    sheet_xml,
)


@pytest.fixture
def read(tmp_path):
    def _read(data, name="a.xlsx", raw_text=True):
        path = tmp_path / name
        path.write_bytes(data)
        return ExcelLoader(str(path), raw_text=raw_text).load()

    return _read


@pytest.fixture
def text(read):
    def _text(data, name="a.xlsx"):
        return extract_text_from_documents(read(data, name), "xlsx")

    return _text


# --- layout ---------------------------------------------------------------------------
DAMAGES = """\
## Vyčíslení škody

Vyčíslení škody – sp. zn. 12 C 34/2026
Žalobce: ACME s.r.o.

| Č. | Splatnost | Popis | Bez DPH | DPH | Celkem | Poznámka |
|---|---|---|---|---|---|---|
| 1 | 2026-01-15 | Faktura 2026001 | 100000.00 Kč | 21% | 121000.00 Kč |  |
| 2 | 2026-02-15 | Faktura 2026002 | 45500.50 Kč | 12% | 50960.56 Kč | uhrazeno částečně |
| 3 |  | Smluvní pokuta | 25000.00 Kč [comment Unknown Author: Sporné – čl. 7.2] |  | 25000.00 Kč |  |
| 4 | 2026-03-31 | Faktura 2026003 \\| dobropis | -1234.50 Kč | 21% | -1493.75 Kč | viz příloha |
| Celkem |  |  | 169266.00 Kč |  | 195466.82 Kč |  |

## Splátkový kalendář

| Splátka | Datum | Částka | Zaplaceno |
|---|---|---|---|
| 1 | 2026-01-01 | 5000 | ano |
"""


@pytest.mark.parametrize("kind", ["xlsx", "xls"])
def test_a_claim_with_invoices(text, kind):
    result = text((FIXTURES / f"excel_damages.{kind}").read_bytes(), f"a.{kind}")
    assert result.startswith(DAMAGES)
    assert result.endswith("\n\n## Interní (hidden sheet)\n\nskryté poznámky")


def test_xls_layout_and_formats(text):
    assert (
        text((FIXTURES / "excel_layout.xls").read_bytes(), "a.xls")
        == """\
## Dluhy
[hidden in Excel, shown here: rows 4]
[hidden in Excel, shown here: columns D]

| Dlužník | Položka | 2025 / CZK | 2025 / EUR | 2026 / CZK | 2026 / EUR |
|---|---|---|---|---|---|
| Beta a.s. | Nájemné | 100000 |  |  | 4000 |
| Beta a.s. | Služby |  |  |  | 800 |
| Beta a.s. | Pokuta |  |  | 50000 |  |
| Gama s.r.o. | Nájemné |  | 3000 | 70000 |  |
| Celkem |  |  | 3000 |  | 4800 |

## Formáty

| A | B |
|---|---|
| x | 00012345 |
| x | 800101/1234 |
| x | 1235 [1234567] |
| x | -1234 |
| x | 21% [0.2149] |
| x | 2026-01-15 |
| x | 2026-01-15 14:24 |
| x | 30:15 |
| x | -1493.75 Kč |
| x | TRUE |
| x | 0.3 |
| x | #DIV/0! |"""
    )


def test_a_total_after_an_empty_row_stays_in_its_column(text):
    result = text(
        book(
            ["Žalovaný", "Položka", "CZK", "EUR"],
            ["Beta", "Nájemné", 100, None],
            ["Gama", "Nájemné", None, 200],
            [],
            ["Celkem", None, None, 200],
            ["Pozn.: bez DPH"],
        )
    )
    assert result.endswith(
        "| Gama | Nájemné |  | 200 |\n| Celkem |  |  | 200 |\n"
        "| Pozn.: bez DPH |  |  |  |"
    )


def test_a_data_row_is_never_a_header(text):
    assert text(book(["Věřitel:", "ACME"], ["Kurz:", 25.3])) == (
        "## List1\n\n| A | B |\n|---|---|\n| Věřitel: | ACME |\n| Kurz: | 25.3 |"
    )
    rows = [["Beta", "2026-01-01", "zaplaceno"], ["Gama", 5, "zaplaceno"]]
    assert "| A | B | C |" in text(book(*rows))
    assert "| A | B |" in text(book(["Věřitel", "ACME"], ["Kurz", 25.3], ["Rok", 1]))
    assert "| A | C |" in text(book([1, None, 2], [3, None, 4]))


def test_a_bold_first_row_is_a_header(text):
    workbook = Workbook()
    for row in (["Jméno", "Role"], ["Novák", "svědek"], ["Dvořák", "znalec"]):
        workbook.active.append(row)
    for cell in workbook.active[1]:
        cell.font = Font(bold=True)
    assert "| Jméno | Role |\n|---|---|\n| Novák | svědek |" in text(saved(workbook))


def test_an_empty_row_under_the_header(text):
    result = text(book(["Věc", "Kusů", "Cena"], [], ["x", 1, 2]))
    assert result.endswith("| Věc | Kusů | Cena |\n|---|---|---|\n| x | 1 | 2 |")


def test_a_header_below_other_rows(text):
    result = text(
        book(
            ["Věřitel:", "ACME"],
            ["Kurz:", 25.3],
            ["Dlužník", "Položka", 2025, None],
            [None, None, "CZK", "EUR"],
            ["Beta", "Nájem", 1, 2],
            merges=["C3:D3", "A3:A4", "B3:B4"],
        )
    )
    assert result.endswith(
        "| Kurz: | 25.3 |  |  |\n"
        "| Dlužník | Položka | 2025 / CZK | 2025 / EUR |\n"
        "| Beta | Nájem | 1 | 2 |"
    )


def test_merged_labels_repeat_and_merged_amounts_do_not(text):
    result = text(
        book(
            ["Beta", "a", 100],
            [None, "b", None],
            ["Gama", "c", 5],
            merges=["A1:A2", "C1:C2"],
        )
    )
    assert "| Beta | a | 100 |\n| Beta | b |  |\n| Gama | c | 5 |" in result


def test_cell_text_cannot_break_the_table(text):
    result = text(book(["a|b", "1\n2", 1], ["x", "y", 2]))
    assert "| a\\|b | 1<br>2 | 1 |" in result
    assert "\\## Jiný list" in text(book(["## Jiný list"], ["x", 1, 2]))


def test_one_column_is_lines(text):
    assert text(book(["Smlouva"], [5], [], ["Konec"])) == (
        "## List1\n\nSmlouva\n5\n\nKonec"
    )


def test_comments(text):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Smlouva", 5])
    sheet["B1"].comment = Comment("Novák:\nsporné | čl. 7", "Novák")
    sheet["D3"].comment = Comment("chybí doklad", "")
    result = text(saved(workbook))
    assert "| Smlouva | 5 [comment Novák: sporné \\| čl. 7] |  |" in result
    assert "|  |  | [comment: chybí doklad] |" in result


def test_threaded_comments_replace_the_notice_for_old_excel(text):
    workbook = Workbook()
    workbook.active.append(["Smlouva", 5])
    workbook.active["B1"].comment = Comment("[Threaded comment] Your version…", "tc")
    kinds = "http://schemas.microsoft.com/office/2017/10/relationships"
    relation = '<Relationship Id="{0}" Type="{1}/{2}" Target="{3}"/></Relationships>'

    def change(name, part):
        if name.endswith("sheet1.xml.rels"):
            new = relation.format("t1", kinds, "threadedComment", "/xl/t.xml")
        elif name.endswith("workbook.xml.rels"):
            new = relation.format("p1", kinds, "person", "/xl/p.xml")
        else:
            return part
        return part.replace(b"</Relationships>", new.encode())

    data = replaced(
        saved(workbook),
        change,
        {
            "xl/p.xml": '<personList><person id="{1}" displayName="Novák"/></personList>',
            "xl/t.xml": "<ThreadedComments>"
            '<threadedComment ref="B1" personId="{1}"><text>Sporné?</text>'
            '</threadedComment><threadedComment ref="B1" personId="{1}">'
            "<text>Ano.</text></threadedComment></ThreadedComments>",
        },
    )
    result = text(data)
    assert "5 [comment Novák: Sporné?] [comment Novák: Ano.]" in result
    assert "version" not in result


def test_a_formula_without_a_result_is_named(text):
    result = text(book(["Celkem", "=SUM(A1:A2)"], ["x", 1]))
    assert "| Celkem | [no saved result: B1 =SUM(A1:A2)] |" in result
    cells = '<c r="A1"><v>1</v></c><c r="B1" t="str"><f>IF(1,"")</f><v></v></c>'
    assert "no saved result" not in text(rows_xml(f'<row r="1">{cells}</row>'))


def test_a_header_over_formulas_without_results(text):
    result = text(book(["Věc", "Kusů", "Cena"], ["x", "=1+1", "=B2*2"]))
    assert "| Věc | Kusů | Cena |\n|---|---|---|\n| x | [no saved" in result


def test_manual_calculation_is_noted(text):
    workbook = Workbook()
    workbook.active.append([1, 2])
    workbook.calculation.calcMode = "manual"
    assert "results may be out of date" in text(saved(workbook))


def test_dates_of_1904(text):
    workbook = Workbook()
    workbook.epoch = CALENDAR_MAC_1904
    workbook.active.append(["x", 44575])
    workbook.active["B1"].number_format = "d.m.yyyy"
    assert "| x | 2026-01-15 |" in text(saved(workbook))


def test_empty_sheets_are_left_out(read):
    workbook = Workbook()
    workbook.active["A1"] = "x"
    workbook.create_sheet("List2")
    assert [d.metadata["sheet"] for d in read(saved(workbook))] == ["Sheet"]
    assert [d.page_content for d in read(saved(Workbook()))] == [""]


def test_random_sheets_keep_every_value_in_its_column(text):
    """Each value is unique; those of one column share a place in the table."""
    for seed in range(60):
        r = random.Random(seed)
        width, rows, where = r.randint(2, 7), [], {}
        for n in range(r.randint(2, 25)):
            row = [None] * width
            for c in range(width):
                if r.random() < 0.55:
                    value = f"{n + 1}{c + 1:02d}9999"
                    where[value] = c
                    row[c] = int(value) if r.random() < 0.6 else f"t{value}"
            rows.append(row if r.random() < 0.85 else [])
            if not rows[-1]:
                where = {v: c for v, c in where.items() if v[:-6] != str(n + 1)}
        merges = []
        if r.random() < 0.5:
            merges.append(f"A1:A{r.randint(2, 3)}")
        if r.random() < 0.5:
            merges.append(f"{'BC'[width > 2]}1:{'BC'[width > 2]}2")
        workbook = Workbook()
        for row in rows:
            workbook.active.append(row)
        kept = {}
        for value, c in where.items():
            merged = any(
                "ABC".index(m[0]) == c and 1 < int(value[:-6]) <= int(m[-1])
                for m in merges
            )
            if not merged:
                kept[value] = c
        for merge in merges:
            workbook.active.merge_cells(merge)
        result = text(saved(workbook))
        places = {}
        for line in result.split("\n"):
            if line.startswith("| "):
                for at, cell in enumerate(line[2:-2].split(" | ")):
                    for value, c in kept.items():
                        if value in cell.replace("t", "").split(" / "):
                            assert places.setdefault(c, at) == at, (seed, value)
        missing = [v for v in kept if v not in result]
        assert not missing, (seed, missing)
        assert sorted(places, key=places.get) == sorted(places), seed


# --- chunks -----------------------------------------------------------------------------
def _long_book():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Platby"
    sheet.append(["Přehled plateb"])
    sheet.append(["Dlužník", "Položka", "Částka"])
    for n in range(200):
        sheet.append(["Beta", f"Služba {n}", n])
    for _ in range(100):  # equal rows, longer than the overlap of other chunks
        sheet.append(["Gama", "stejná položka " * 8, 7])
    sheet.append(["Delta", "dlouhý text " * 500, 1])
    other = workbook.create_sheet("Druhý")
    other.append(["Věc", "Kusů", "Cena"])
    other.append(["x", 1, 2])
    return saved(workbook)


def test_every_chunk_has_the_sheet_and_the_header(read):
    chunks = read(_long_book(), raw_text=False)
    assert all(len(c.page_content) <= CHUNK_SIZE for c in chunks)
    first = [c for c in chunks if c.metadata["sheet"] == "Platby"]
    assert len(first) > 10
    lead = "## Platby\n| Dlužník | Položka | Částka |\n"
    assert first[0].page_content.startswith("## Platby\nPřehled plateb\n| Dlužník")
    assert all(c.page_content.startswith(lead) for c in first[1:])
    assert chunks[-1].page_content == "## Druhý\n| Věc | Kusů | Cena |\n| x | 1 | 2 |"


def test_the_full_text_of_stored_chunks_repeats_nothing(read):
    data = _long_book()
    stored = _prepare_documents_sync(read(data, raw_text=False), "f", "u", True)
    full = process_documents(stored)
    text = "\n".join(d.page_content for d in read(data))
    rows = [line.rstrip() for line in text.split("\n") if line and "---" not in line]
    assert [line for line in full.split("\n")[1:] if line] == rows


def test_a_header_does_not_reach_into_another_table(read):
    rows = [["Věc", "Kusů", "Cena"], *(["x", n, n] for n in range(100))]
    rows += [[], ["Svědci"], *([f"Novák {n}", "Praha"] for n in range(100))]
    chunks = read(book(*rows), raw_text=False)
    for chunk in chunks:
        assert not ("| Věc |" in chunk.page_content and "Novák" in chunk.page_content)


def _chunk_headers(chunks):
    """The header repeated in each chunk, "" where none is."""
    repeated = [c.page_content[: c.metadata["chunk_prefix"]] for c in chunks[1:]]
    return [lead.split("\n")[1] for lead in repeated]


def _with_bold(rows, bold=(), merges=()):
    workbook = Workbook()
    for row in rows:
        workbook.active.append(row)
    for number in bold:
        for cell in workbook.active[number]:
            cell.font = Font(bold=True)
    for merge in merges:
        workbook.active.merge_cells(merge)
    return saved(workbook)


HEAD = ["Č.", "Popis", "Částka"]
ITEMS = [[n, "položka", n * 10] for n in range(3, 150)]


def test_a_text_row_after_an_empty_one_does_not_become_the_header(read):
    rows = [HEAD, [1, "a", 10], [], ["nezaplaceno", "viz", "smlouva"], *ITEMS]
    plain = _chunk_headers(read(_with_bold(rows), raw_text=False))
    assert plain and set(plain) <= {"", "| Č. | Popis | Částka |"}
    # A header in bold is told from a row that is not.
    marked = _chunk_headers(read(_with_bold(rows, bold=[1]), raw_text=False))
    assert set(marked) == {"| Č. | Popis | Částka |"}


def test_a_bold_subtotal_does_not_become_the_header(read):
    rows = [HEAD, [1, "a", 10], ["Mezisoučet", "za", "leden"], *ITEMS]
    chunks = read(_with_bold(rows, bold=[3]), raw_text=False)
    assert set(_chunk_headers(chunks)) == {"| Č. | Popis | Částka |"}


@pytest.mark.parametrize("gap", [[], [[]]])
@pytest.mark.parametrize("merge", ["A{0}:C{0}", "A{0}:B{0}"])
def test_a_merged_title_is_not_a_header(read, gap, merge):
    rows = [HEAD, [1, "a", 10], *gap, ["Dobropisy 2025"]]
    title = len(rows)
    rows += [["Doklad", "Důvod", "Vráceno"], *ITEMS]
    data = _with_bold(rows, bold=[title], merges=[merge.format(title)])
    assert "| Dobropisy 2025 |  |  |" in read(data)[0].page_content
    headers = _chunk_headers(read(data, raw_text=False))
    assert set(headers) - {""} == {"| Doklad | Důvod | Vráceno |"}
    assert headers[-1]


def test_two_short_tables_with_the_same_header(text):
    head = ["Číslo", "Datum", "Částka"]
    rows = [["Faktury"], head, ["F1", "leden", 1], ["Dobropisy"], head]
    result = text(book(*rows, ["D1", "únor", 2]))
    assert "| Číslo | Datum | Částka |\n|---|---|---|\n| F1 | leden | 1 |" in result


def test_amounts_like_years_are_not_a_header(text):
    rows = [["Nájem", 2000, 1950], ["Služby", 300, 400], ["Energie", 150, 2500]]
    assert "| A | B | C |" in text(book(*rows))
    rows[0] = ["Položka", 2024, 2025]
    assert "| Položka | 2024 | 2025 |\n|---" in text(book(*rows))


def test_a_row_longer_than_a_chunk_goes_on_in_its_columns(read):
    header = ["Č.", "Popis", "Jistina", "Úrok", "Náklady"]
    long = "podrobný popis plnění | " * 120
    rows = [header, [7, long, 100001, 5001, 301], [8, "x", 1, 2, 3]]
    chunks = read(book(*rows), raw_text=False)
    assert all(len(c.page_content) <= CHUNK_SIZE for c in chunks)
    parts = [c for c in chunks if "podrobný" in c.page_content]
    assert len(parts) > 2
    for part in parts:
        title, head, row = part.page_content.split("\n")[:3]
        cells = re.split(r"(?<!\\)\|", row)
        assert cells[1].strip() == "7" and "podrobný" in cells[2]
    assert [c.strip() for c in cells[3:6]] == ["100001", "5001", "301"]
    stored = _prepare_documents_sync(chunks, "f", "u", True)
    line = "| 7 | " + " ".join(long.replace("|", "\\|").split())
    assert f"{line} | 100001 | 5001 | 301 |\n| 8 | x |" in process_documents(stored)


def test_a_very_wide_long_row_is_still_read(read):
    row = [f"hodnota {n}" for n in range(900)]
    chunks = read(book(row, row), raw_text=False)
    assert all(len(c.page_content) <= CHUNK_SIZE for c in chunks)
    full = process_documents(_prepare_documents_sync(chunks, "f", "u", True))
    assert full.count("| hodnota 899 |") == 2 and full.count("hodnota 450 |") == 2


def test_a_wide_header_leaves_room_for_rows(read):
    header = [f"Velmi dlouhý název sloupce číslo {n}" for n in range(40)]
    chunks = read(book(header, *([n] * 40 for n in range(50))), raw_text=False)
    assert all(len(c.page_content) <= CHUNK_SIZE for c in chunks)
    assert "| Velmi dl… |" in chunks[-1].page_content


# --- which file it is -----------------------------------------------------------------
def _encrypted(data: bytes, password: str) -> bytes:
    out = io.BytesIO()
    msoffcrypto.OfficeFile(io.BytesIO(data)).encrypt(password, out)
    return out.getvalue()


def test_the_content_decides_not_the_name(text):
    assert "| 1 | 2 |" in text(book([1, 2]), "a.xls")
    xls = (FIXTURES / "excel_damages.xls").read_bytes()
    assert "Smluvní pokuta" in text(xls, "a.xlsx")


def test_strict_open_xml(text):
    def strict(name, part):
        for old, new in STRICT.items():
            part = part.replace(old.encode(), new.encode())
        return part

    data = book(["Věc", "Cena"], ["x", 5], formats={"B2": '0.00\\ "Kč"'})
    assert text(replaced(data, strict)) == text(data)
    assert "5.00 Kč" in text(data)


def test_passwords(text):
    data = book([1, 2])
    assert "| 1 | 2 |" in text(_encrypted(data, "VelvetSweatshop"))
    with pytest.raises(ExcelError, match="password-protected"):
        text(_encrypted(data, "tajné"))
    xls = (FIXTURES / "excel_default_password.xls").read_bytes()
    assert "| Gama s.r.o. | Nájemné |  | 3000 | 70000 |  |" in text(xls, "a.xls")
    with pytest.raises(ExcelError, match="password-protected"):
        text((FIXTURES / "excel_password.xls").read_bytes(), "a.xls")


@pytest.mark.parametrize(
    "data, message",
    [
        (b"", "is empty"),
        (b"<html><table><tr><td>1</td></tr></table></html>", r"a web page \(HTML\)"),
        (b"a\tb\n1\t2\n", "a plain text file"),
        ("a\tb".encode("utf-16"), "a plain text file"),
        (
            b'<?xml version="1.0"?><Workbook '
            b'xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>',
            "XML spreadsheet of Excel 2003",
        ),
        (b"\x00\x01\x02\x03", "damaged"),
        (b"PK\x03\x04 nothing", "damaged"),
        (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1 nothing", "damaged"),
        (book([1])[:3000], "damaged"),
    ],
)
def test_other_files_are_named(text, data, message):
    with pytest.raises(ExcelError, match=message):
        text(data, "a.xls")


@pytest.mark.parametrize(
    "part, message",
    [
        ("xl/workbook.bin", ".xlsb"),
        ("content.xml", ".ods"),
        ("word/document.xml", "not an Excel workbook"),
    ],
)
def test_other_office_files_are_named(text, part, message):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr(part, "x")
    with pytest.raises(ExcelError, match=message):
        text(out.getvalue())


@pytest.mark.parametrize("size", [600, 3000, 6000])
def test_a_cut_xls_is_damaged(text, size):
    xls = (FIXTURES / "excel_damages.xls").read_bytes()
    with pytest.raises(ExcelError):
        text(xls[:size], "a.xls")


@pytest.mark.parametrize(
    "name, content_type",
    [
        ("a.xlsx", ""),
        ("a.XLS", "text/plain"),
        ("a.xlsm", "text/markdown"),
        ("a.ods", ""),
        ("a", XLSX),
        ("a", XLS + "; charset=binary"),
        ("a", "application/vnd.ms-excel.sheet.macroEnabled.12"),
    ],
)
def test_get_loader(name, content_type):
    loader, known_type, _ = get_loader(name, content_type, "/x", raw_text=True)
    assert isinstance(loader, ExcelLoader)
    assert known_type and loader.raw_text


# --- hostile and broken files ---------------------------------------------------------
def test_merged_ranges_are_never_filled_out(text):
    start = time.perf_counter()
    merges = '<mergeCell ref="A1:XFD1048576"/>' * 1000
    result = text(
        sheet_xml(
            '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
            f"<mergeCells>{merges}</mergeCells>"
        )
    )
    assert result == "## List1\n\n1"
    assert time.perf_counter() - start < 20


def test_many_hidden_ranges_are_read_once(text):
    start = time.perf_counter()
    cells = "<c><v>1</v></c>" * 5000
    columns = '<col min="1" max="16384" hidden="1"/>' * 20_000
    result = text(
        sheet_xml(f"<cols>{columns}</cols><sheetData><row>{cells}</row></sheetData>")
    )
    assert "[hidden in Excel, shown here: columns A-GJH]" in result
    assert time.perf_counter() - start < 20


def test_a_cell_in_the_last_corner(text):
    row = '<row r="{0}"><c r="{1}{0}"><v>{0}</v></c></row>'
    result = text(rows_xml(row.format(1, "A") + row.format(1048576, "XFD")))
    assert result.endswith("| A | XFD |\n|---|---|\n| 1 |  |\n|  | 1048576 |")


@pytest.mark.parametrize(
    "limit, value, rows",
    [
        ("_MAX_CELLS", 9, 5),
        ("_MAX_CHARS", 30, 5),
        ("_MAX_SHEET_BYTES", 300, 5),
        ("_MAX_ELEMENTS", 20, 5),
        ("MAX_HELD_ELEMENTS", 20, 5),
        ("_MAX_PART_BYTES", 300, 1),
    ],
)
def test_limits(text, monkeypatch, limit, value, rows):
    data = book(*([12345, 67890] for _ in range(rows)))
    monkeypatch.setattr(excel if hasattr(excel, limit) else ooxml, limit, value)
    with pytest.raises(ExcelError, match="too large"):
        text(data)


def test_shared_strings(text):
    strings = (
        "<si><r><t>Smluvní </t></r><r><rPr><b/></rPr><t>pokuta</t></r>"
        "<rPh><t>ponetic</t></rPh></si><si><t>a_x000D_\nb</t></si>"
    )
    cells = '<c t="s"><v>0</v></c><c t="s"><v>1</v></c><c><v>5</v></c>'
    result = text(shared(strings, f"<sheetData><row>{cells}</row></sheetData>"))
    assert "| Smluvní pokuta | a<br>b | 5 |" in result


ROW = "<row><c><v>1</v></c></row>"


@pytest.mark.parametrize(
    "limits, strings, inner",
    [
        # One text without an end, in a cell or shared, also as CDATA.
        ({"MAX_SILENT_BYTES": 200_000}, "", "<c><v>" + "1" * 500_000 + "</v></c>"),
        (
            {"MAX_SILENT_BYTES": 200_000},
            "<si><t><![CDATA[" + "<a>" * 200_000 + "]]></t></si>",
            "",
        ),
        # Texts that no cell uses.
        ({"_MAX_CHARS": 1000}, "<si><t>" + "a" * 100 + "</t></si>", ""),
        # Elements that hold nothing.
        ({"_MAX_ELEMENTS": 5000}, "", "<c/>" * 5001),
        ({"_MAX_ELEMENTS": 5000}, "<si/>" * 5001, ""),
        ({"MAX_HELD_ELEMENTS": 5000}, "", "<c/>" * 200_000),
        ({"MAX_HELD_BYTES": 100_000}, "", "<c><v>1</v></c>" * 50_000),
    ],
)
def test_what_gives_no_cell_is_bounded_too(text, monkeypatch, limits, strings, inner):
    for name, value in limits.items():
        monkeypatch.setattr(excel if hasattr(excel, name) else ooxml, name, value)
    if "_MAX_CHARS" in limits:
        strings *= 20
    with pytest.raises(ExcelError, match="too large"):
        text(shared(strings, f"<sheetData>{ROW}<row>{inner}</row></sheetData>"))


def test_a_sparse_diagonal_is_bounded(text, monkeypatch):
    monkeypatch.setattr(excel, "_MAX_CHARS", 20_000)
    rows = [[None] * n + [n] for n in range(120)]
    with pytest.raises(ExcelError, match="too large"):
        text(book(*rows))


@pytest.mark.parametrize(
    "xml",
    [
        '<row r="1"><c r="A1"><v>abc</v></c></row>',
        '<row r="1"><c r="A1"><v>NaN</v></c></row>',
        '<row r="1"><c r="A1"><v>1_000</v></c></row>',
        '<row r="1"><c r="A1"><v>１２</v></c></row>',
        '<row r="1"><c r="A1" t="s"><v>99</v></c></row>',
        '<row r="1"><c r="ZZZ1"><v>1</v></c></row>',
        '<row r="1"><c r="?"><v>1</v></c></row>',
        '<row r="9999999"><c><v>1</v></c></row>',
        '<row r="1"><c',
    ],
)
def test_broken_cells_are_an_error_not_a_gap(text, xml):
    with pytest.raises(ExcelError, match="damaged"):
        text(rows_xml(xml))


def test_a_doctype_is_refused(text):
    doctype = b'<!DOCTYPE x [<!ENTITY a "aaaa">]>'
    data = replaced(
        book([1]),
        lambda name, part: (doctype + part if name.endswith("sheet1.xml") else part),
    )
    with pytest.raises(ExcelError, match="damaged"):
        text(data)


def test_a_missing_sheet_is_an_error(text):
    data = replaced(
        book([1]),
        lambda name, part: (
            part.replace(b"sheet1.xml", b"sheet7.xml")
            if name == "xl/_rels/workbook.xml.rels"
            else part
        ),
    )
    with pytest.raises(ExcelError, match="damaged"):
        text(data)


def test_broken_comments_do_not_lose_the_cells(text):
    workbook = Workbook()
    workbook.active.append([1, 2])
    workbook.active["A1"].comment = Comment("x", "y")
    data = replaced(
        saved(workbook),
        lambda name, part: b"<broken" if "comment" in name else part,
    )
    result = text(data)
    assert "[the comments on this sheet cannot be read]" in result
    assert "| 1 | 2 |" in result


def test_errors_do_not_name_the_file(text, tmp_path):
    with pytest.raises(ExcelError) as error:
        text(b"PK\x03\x04 nothing")
    assert str(tmp_path) not in str(error.value)
