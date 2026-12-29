"""Workbooks for the tests: built with openpyxl, or from raw sheet XML.

The files in ``fixtures/excel_*`` were saved by LibreOffice, which CI does not
have.
"""

import io
import zipfile
from pathlib import Path

from openpyxl import Workbook

FIXTURES = Path(__file__).parent / "fixtures"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLS = "application/vnd.ms-excel"

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELATIONS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT = {
    MAIN: "http://purl.oclc.org/ooxml/spreadsheetml/main",
    RELATIONS: "http://purl.oclc.org/ooxml/officeDocument/relationships",
}


def saved(workbook: Workbook) -> bytes:
    out = io.BytesIO()
    workbook.save(out)
    return out.getvalue()


def book(*rows, merges=(), formats=None, title="List1") -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    for row in rows:
        sheet.append(row)
    for merge in merges:
        sheet.merge_cells(merge)
    for cell, code in (formats or {}).items():
        sheet[cell].number_format = code
    return saved(workbook)


def replaced(data: bytes, change, extra=None) -> bytes:
    """The workbook with ``change(name, bytes)`` applied to its parts."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(
        out, "w", zipfile.ZIP_DEFLATED
    ) as new:
        for name in old.namelist():
            new.writestr(name, change(name, old.read(name)))
        for name, part in (extra or {}).items():
            new.writestr(name, part)
    return out.getvalue()


def sheet_xml(inner: str, data: bytes = None) -> bytes:
    """A workbook whose only sheet has this XML."""
    xml = f'<worksheet xmlns="{MAIN}">{inner}</worksheet>'.encode()
    return replaced(
        data or book(["x"]),
        lambda name, part: xml if name.endswith("sheet1.xml") else part,
    )


def rows_xml(inner: str) -> bytes:
    return sheet_xml(f"<sheetData>{inner}</sheetData>")


def shared(strings_xml: str, inner: str) -> bytes:
    """A workbook with shared strings, as Excel writes it (openpyxl does not)."""
    parts = {
        "sharedStrings.xml": f'<sst xmlns="{MAIN}">{strings_xml}</sst>',
        "sheet1.xml": f'<worksheet xmlns="{MAIN}">{inner}</worksheet>',
        "sheet2.xml": f'<worksheet xmlns="{MAIN}"/>',
        "sheet3.xml": f'<worksheet xmlns="{MAIN}"/>',
        "sheet1.xml.rels": "<Relationships/>",
    }

    def change(name, part):
        return parts.get(name.rsplit("/", 1)[-1], part)

    return replaced((FIXTURES / "excel_damages.xlsx").read_bytes(), change)
