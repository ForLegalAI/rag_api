"""``.odt`` files for the tests.

The files in ``fixtures`` were saved by LibreOffice 24.2, so they hold what it really writes. :func:`odt` builds small
ones for single constructs and for damaged or hostile files.
"""

import io
import zipfile
from pathlib import Path

CONSTRUCTS = Path(__file__).parent / "fixtures" / "odt_constructs.odt"
CHANGES = Path(__file__).parent / "fixtures" / "odt_changes.odt"
LIST_CHANGES = Path(__file__).parent / "fixtures" / "odt_list_changes.odt"
MEDIA_TYPE = "application/vnd.oasis.opendocument.text"

_NAMESPACES = (
    " ".join(
        f'xmlns:{prefix}="urn:oasis:names:tc:opendocument:xmlns:{name}:1.0"'
        for prefix, name in {
            "office": "office",
            "text": "text",
            "table": "table",
            "draw": "drawing",
            "style": "style",
            "fo": "xsl-fo-compatible",
            "svg": "svg-compatible",
        }.items()
    )
    + ' xmlns:dc="http://purl.org/dc/elements/1.1/"'
)

STYLES = f"""<office:document-styles {_NAMESPACES}><office:styles/></office:document-styles>"""


def content(body: str, styles: str = "", kind: str = "text") -> str:
    return (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {_NAMESPACES}>'
        f"<office:automatic-styles>{styles}</office:automatic-styles>"
        f"<office:body><office:{kind}>{body}</office:{kind}></office:body>"
        "</office:document-content>"
    )


def styles_with(master_pages: str) -> str:
    return STYLES.replace(
        "</office:document-styles>",
        f"<office:master-styles>{master_pages}</office:master-styles>"
        "</office:document-styles>",
    )


def pack(parts: dict) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return buffer.getvalue()


def odt(body: str, styles: str = "", master_pages: str = "") -> bytes:
    return pack(
        {
            "mimetype": MEDIA_TYPE,
            "content.xml": content(body, styles),
            "styles.xml": styles_with(master_pages),
        }
    )


def p(text: str) -> str:
    return f"<text:p>{text}</text:p>"


def table(*rows, attributes: str = "") -> str:
    return "<table:table>{}</table:table>".format(
        "".join(
            "<table:table-row>"
            + "".join(
                f"<table:table-cell {attributes}>{c}</table:table-cell>" for c in row
            )
            + "</table:table-row>"
            for row in rows
        )
    )


def region(identifier: str, kind: str, author: str = "Jan", deleted: str = "") -> str:
    return (
        f'<text:changed-region text:id="{identifier}"><text:{kind}><office:change-info>'
        f"<dc:creator>{author}</dc:creator><dc:date>2026-01-01T00:00:00</dc:date>"
        f"</office:change-info>{deleted}</text:{kind}></text:changed-region>"
    )


def changes(*regions: str) -> str:
    return f"<text:tracked-changes>{''.join(regions)}</text:tracked-changes>"
