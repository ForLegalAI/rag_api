"""Hostile and unusual input for the data-box reader and the container helper.

One test (or more) per finding of the PR #25 review: quadratic name
de-duplication, the BER walker's re-walking, UTF-16 XML hiding a DOCTYPE,
OCR key refusals, temporary paths in reasons, the context line's date and
length, decoding past the byte limit, long names, UTF-16 text attachments
and loader metadata.
"""

import codecs
import os
import tempfile
import time

import httpx
import pytest
from langchain_core.documents import Document

from app.utils.containers import (
    TOO_LARGE,
    ContainedFile,
    read_contained_files,
)
from app.utils.document_loader import get_loader
from app.utils.errors import ReaderMisconfigured
from app.utils.zfo import NotADataBoxMessage, ZfoLoader, _context, read_message
from tests.utils.zfo_fixtures import (
    DATA,
    SHA256,
    SIGNED_DATA,
    HTTPStatusError,
    ber,
    der,
    dm_file,
    fake_ocr,
    message_xml,
    zfo,
)


def load(tmp_path, data: bytes, name="DZ_1.zfo"):
    path = tmp_path / "upload_0a1b2c.zfo"
    path.write_bytes(data)
    loader, _, _ = get_loader(name, "", str(path), raw_text=True)
    assert isinstance(loader, ZfoLoader)
    return list(loader.lazy_load())


# --- 1. many files of one name ----------------------------------------------------
def test_many_files_of_one_name_are_named_in_linear_time():
    files = '<p:dmFile dmMimeType="text/plain" dmFileDescr="a.txt"/>' * 20_000
    started = time.perf_counter()
    message = read_message(message_xml(files).encode(), max_files=0)
    elapsed = time.perf_counter() - started
    names = [a.name for a in message.attachments]
    assert names[:3] == ["a.txt", "a (2).txt", "a (3).txt"]
    assert len(set(n.lower() for n in names)) == 20_000
    assert elapsed < 5, f"took {elapsed:.1f}s"


def test_a_generated_name_never_takes_an_existing_one():
    files = "".join(
        dm_file(name, b"x", "text/plain")
        for name in ("a.txt", "a (2).txt", "a.txt", "a.txt")
    )
    names = [a.name for a in read_message(message_xml(files).encode()).attachments]
    assert names == ["a.txt", "a (2).txt", "a (3).txt", "a (4).txt"]


def test_files_past_the_count_limit_are_not_even_decoded():
    # The second file's content is not base64: decoding it would fail.
    files = dm_file("a.txt", b"x", "text/plain") + (
        '<p:dmFile dmMimeType="text/plain" dmFileDescr="b.txt">'
        "<p:dmEncodedContent>@@@</p:dmEncodedContent></p:dmFile>"
    )
    message = read_message(message_xml(files).encode(), max_files=1)
    assert [a.name for a in message.attachments] == ["a.txt"]
    assert message.omitted == 1


def test_the_count_limit_keeps_the_main_document():
    files = dm_file("priloha.txt", b"x", "text/plain") + dm_file(
        "rozsudek.txt", b"y", "text/plain", "main"
    )
    message = read_message(message_xml(files).encode(), max_files=1)
    assert [a.name for a in message.attachments] == ["rozsudek.txt"]


# --- 2. the BER walker --------------------------------------------------------------
def _nested_octets_zfo(depth: int, pieces: int) -> bytes:
    content = b"\x04\x01A" * pieces
    for _ in range(depth):
        content = b"\x24\x80" + content + b"\x00\x00"
    econtent = ber(0xA0, content)
    encap = ber(0x30, der(0x06, DATA), econtent)
    signed = ber(
        0x30,
        der(0x02, b"\x01"),
        der(0x31, der(0x30, der(0x06, SHA256) + der(0x05, b""))),
        encap,
        der(0x31, b""),
    )
    return ber(0x30, der(0x06, SIGNED_DATA), ber(0xA0, signed))


def test_nested_split_content_is_walked_once():
    data = _nested_octets_zfo(depth=50, pieces=100_000)
    started = time.perf_counter()
    with pytest.raises(NotADataBoxMessage):  # "AAAA…" is not XML
        read_message(data)
    elapsed = time.perf_counter() - started
    assert elapsed < 2, f"took {elapsed:.1f}s"


def test_nesting_past_any_message_is_refused_quickly():
    data = _nested_octets_zfo(depth=300, pieces=100_000)
    started = time.perf_counter()
    with pytest.raises(NotADataBoxMessage, match="damaged"):
        read_message(data)
    assert time.perf_counter() - started < 2


# --- 4. encodings that could hide a DOCTYPE ----------------------------------------
# Accepted as a message, with the entity expanded, if the DOCTYPE got through.
_ENTITY_XML = (
    '<?xml version="1.0" encoding="UTF-16"?>'
    '<!DOCTYPE r [<!ENTITY e "Injected">]>'
    "<r><w><dmDm><dmAnnotation>&e;&e;</dmAnnotation></dmDm></w></r>"
)


@pytest.mark.parametrize(
    "encoded",
    [
        codecs.BOM_UTF16_LE + _ENTITY_XML.encode("utf-16-le"),
        codecs.BOM_UTF16_BE + _ENTITY_XML.encode("utf-16-be"),
        _ENTITY_XML.encode("utf-16-le"),
        _ENTITY_XML.encode("utf-16-be"),
        _ENTITY_XML.encode("utf-32-le"),
    ],
    ids=["utf16le-bom", "utf16be-bom", "utf16le", "utf16be", "utf32le"],
)
@pytest.mark.parametrize("signed", [True, False], ids=["cms", "plain"])
def test_xml_in_another_encoding_is_refused(encoded, signed):
    data = zfo_bytes(encoded) if signed else encoded
    with pytest.raises(NotADataBoxMessage, match="not a data-box message"):
        read_message(data)


def test_the_same_entity_in_utf8_is_refused_too():
    with pytest.raises(NotADataBoxMessage, match="not a data-box message"):
        read_message(zfo_bytes(_ENTITY_XML.replace("UTF-16", "UTF-8").encode()))


def test_the_test_document_is_a_message_without_its_doctype():
    """Proves the refusals above are the encoding check, not a parse error."""
    plain = _ENTITY_XML.split("]>", 1)[1].replace("&e;&e;", "Injected")
    assert (
        read_message(zfo_bytes(plain.encode())).envelope["dmAnnotation"] == "Injected"
    )


def zfo_bytes(content: bytes) -> bytes:
    econtent = der(0xA0, der(0x04, content))
    encap = der(0x30, der(0x06, DATA) + econtent)
    signed = der(
        0x30,
        der(0x02, b"\x01")
        + der(0x31, der(0x30, der(0x06, SHA256) + der(0x05, b"")))
        + encap
        + der(0x31, b""),
    )
    return der(0x30, der(0x06, SIGNED_DATA) + der(0xA0, signed))


def test_a_declared_encoding_cannot_change_what_is_parsed():
    xml = message_xml("").replace('encoding="UTF-8"', 'encoding="UTF-16"')
    assert read_message(zfo(xml)).envelope["dmAnnotation"] == "Rozsudek"


# --- 3. OCR key refused, settings that cannot work ----------------------------------
@pytest.mark.parametrize("status", [401, 403])
def test_a_refused_ocr_key_fails_the_whole_message(tmp_path, status):
    with fake_ocr(error=HTTPStatusError(status)), pytest.raises(
        ReaderMisconfigured, match="MISTRAL_API_KEY"
    ):
        load(tmp_path, zfo(message_xml()))


@pytest.mark.parametrize(
    "error",
    [
        httpx.UnsupportedProtocol("ftp://"),
        httpx.LocalProtocolError("bad header"),
        httpx.TooManyRedirects("loop"),
        httpx.DecodingError("gzip"),
        httpx.InvalidURL("bad url"),
        HTTPStatusError(404),
        HTTPStatusError(405),
        HTTPStatusError(407),
        HTTPStatusError(200),  # SDK: "Unexpected response received", a captive portal
    ],
    ids=[
        "protocol",
        "local",
        "redirects",
        "decoding",
        "url",
        "404",
        "405",
        "407",
        "200",
    ],
)
def test_settings_that_cannot_work_are_a_misconfiguration(tmp_path, error):
    with fake_ocr(error=error), pytest.raises(ReaderMisconfigured):
        load(tmp_path, zfo(message_xml()))


# --- 5. temporary paths ---------------------------------------------------------------
def test_no_temporary_path_reaches_the_envelope_or_the_shared_temp_dir(
    tmp_path, monkeypatch
):
    shared = tmp_path / "shared"
    shared.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(shared))
    # A field longer than the csv module allows: the loader fails, naming its file.
    csv = b'a,b\n"' + b"x" * 200_000 + b'",1\n'
    files = dm_file("data.csv", csv, "text/csv")
    docs = load(tmp_path, zfo(message_xml(files)))
    text = docs[0].page_content
    assert "data.csv (nepřečteno: nelze přečíst:" in text
    assert str(shared) not in text and "/tmp" not in text, text
    assert list(shared.iterdir()) == []


def test_reasons_name_the_attachment_instead_of_the_path():
    def loader_for(name, mime, path, raw_text=False):
        raise ValueError(f"Error loading {path}: broken")

    [result] = read_contained_files(
        [ContainedFile("smlouva.txt", "text/plain", b"x")],
        "m.zfo",
        loader_for=loader_for,
    )
    assert result.detail == "Error loading smlouva.txt: broken"


def test_loader_metadata_naming_the_temporary_file_is_dropped():
    class Loader:
        def __init__(self, path):
            self.path = path

        def lazy_load(self):
            yield Document(
                page_content="x",
                metadata={
                    "source": self.path,
                    "filename": os.path.basename(self.path),
                    "last_modified": "2026-12-17T10:00:00",
                    "category": "NarrativeText",
                },
            )

    [result] = read_contained_files(
        [ContainedFile("a.rst", "text/x-rst", b"x")],
        "m.zfo",
        loader_for=lambda name, mime, path, raw_text=False: (Loader(path), True, "rst"),
    )
    assert result.documents[0].metadata == {
        "source": "m.zfo",
        "category": "NarrativeText",
        "attachment": "a.rst",
        "part": "attachment",
    }


# --- 6./7. the context line -------------------------------------------------------------
def test_without_acceptance_the_context_says_delivered_to_the_box():
    xml = message_xml("").replace(
        "<q:dmAcceptanceTime>2026-03-14T10:02:00.0+01:00</q:dmAcceptanceTime>", ""
    )
    context = _context(read_message(xml.encode()))
    assert context.endswith("· dodáno 12. 3. 2026")
    assert "doručeno" not in context


def test_the_context_line_is_bounded():
    xml = (
        message_xml("")
        .replace("Rozsudek</p:dmAnnotation>", "R" * 50_000 + "</p:dmAnnotation>")
        .replace("Krajský soud v Praze</p:dmSender>", "S" * 50_000 + "</p:dmSender>")
    )
    context = _context(read_message(xml.encode()))
    assert len(context) < 250


# --- 8. the byte limit is applied before decoding -------------------------------------
def test_files_past_the_byte_limit_are_not_decoded():
    big = b"x" * 1000
    damaged = (
        '<p:dmFile dmMimeType="text/plain" dmFileDescr="c.txt">'
        "<p:dmEncodedContent>" + "@" * 4000 + "</p:dmEncodedContent></p:dmFile>"
    )
    files = (
        dm_file("a.txt", big, "text/plain")
        + dm_file("b.txt", big, "text/plain")
        + damaged
    )
    message = read_message(message_xml(files).encode(), max_total_bytes=1500)
    a, b, c = message.attachments
    assert a.data == big and a.skipped is None
    assert b.data == b"" and b.skipped == TOO_LARGE
    assert c.data == b"" and c.skipped == TOO_LARGE  # never decoded, so no error


def test_a_file_past_the_byte_limit_is_listed_as_such(tmp_path, monkeypatch):
    from app.utils import containers

    monkeypatch.setattr(containers, "CONTAINER_MAX_TOTAL_BYTES", 5)
    files = dm_file("velky.txt", b"0123456789", "text/plain")
    docs = load(tmp_path, zfo(message_xml(files)))
    assert "velky.txt (nepřečteno: překročen limit celkové velikosti příloh)" in (
        docs[0].page_content
    )


# --- nits -----------------------------------------------------------------------------
def test_a_long_name_keeps_its_extension():
    files = dm_file("x" * 300 + ".pdf", b"%PDF", "application/pdf")
    [attachment] = read_message(message_xml(files).encode()).attachments
    assert len(attachment.name) == 200 and attachment.name.endswith(".pdf")


def test_utf16_text_of_an_unknown_type_is_read_as_text(tmp_path):
    data = codecs.BOM_UTF16_LE + "Faktura 100 Kč".encode("utf-16-le")
    files = dm_file("faktura.isdoc", data, "application/octet-stream")
    docs = load(tmp_path, zfo(message_xml(files)))
    assert docs[1].page_content.endswith("Faktura 100 Kč")


def test_a_proxy_failing_the_connection_is_an_outage(tmp_path):
    from app.utils.errors import ReaderUnavailable

    with fake_ocr(error=httpx.ProxyError("503 on CONNECT")), pytest.raises(
        ReaderUnavailable, match="through the proxy"
    ):
        load(tmp_path, zfo(message_xml()))


@pytest.mark.parametrize(
    "respond,expected",
    [
        (lambda r: httpx.Response(404, text="<html>nf</html>"), "MISTRAL_SERVER_URL"),
        (
            lambda r: httpx.Response(
                200, text="<html>login</html>", headers={"content-type": "text/html"}
            ),
            "not an OCR response",
        ),
        (lambda r: httpx.Response(200, json={"x": 1}), "not an OCR response"),
    ],
    ids=["404", "200-html", "200-wrong-json"],
)
def test_wrong_endpoints_through_the_real_sdk_are_misconfiguration(respond, expected):
    from mistralai.client import Mistral

    from app.utils import document_loader

    client = Mistral(
        api_key="k", client=httpx.Client(transport=httpx.MockTransport(respond))
    )
    with pytest.raises(ReaderMisconfigured, match=expected):
        document_loader._ocr_pages(
            client, {"type": "image_url", "image_url": "data:image/png;base64,AA"}
        )


# --- re-review: the context route, CSV on a read-only mount, reasons, nits -----------
def test_the_context_route_numbers_stored_pages_from_one():
    from app.routes import document_routes
    from app.utils.document_loader import process_documents

    docs = [
        Document(
            page_content=f"text of page {n}", metadata={"source": "a.pdf", "page": n}
        )
        for n in (1, 2, 3)  # as loaders give them
    ]
    stored = document_routes._prepare_documents_sync(docs, "f", "u", False)
    text = process_documents(stored)
    assert "# PAGE 1\n\ntext of page 1" in text
    assert "# PAGE 2\n\ntext of page 2" in text
    assert "# PAGE 3\n\ntext of page 3" in text
    assert "# PAGE 4" not in text


def test_the_context_route_reads_a_message_without_context_lines(monkeypatch):
    """The context line is for search: the full text reads as if it were not
    there, joining chunks exactly as it does for any other file."""
    import app.utils.document_loader as dl
    from app.routes import document_routes
    from app.utils.document_loader import process_documents

    monkeypatch.setattr(document_routes, "CHUNK_SIZE", 200)
    monkeypatch.setattr(document_routes, "CHUNK_OVERLAP", 40)
    monkeypatch.setattr(dl, "CHUNK_OVERLAP", 40)
    body = " ".join(f"slovo{i}" for i in range(200))
    attachment = {
        "source": "m.zfo",
        "part": "attachment",
        "attachment": "a.txt",
        "container_context": "Datová zpráva: Rozsudek · Soud · doručeno 14. 3. 2026",
    }
    docs = [
        Document(
            page_content="# Datová zpráva: Rozsudek",
            metadata={"source": "m.zfo", "part": "envelope"},
        ),
        Document(page_content=body, metadata=attachment),
    ]
    stored = document_routes._prepare_documents_sync(docs, "f", "u", False)
    assert sum(c.page_content.startswith("[Datová zpráva") for c in stored) > 3
    text = process_documents(stored)

    plain = process_documents(
        document_routes._prepare_documents_sync(
            [Document(page_content=body, metadata={"source": "m.zfo"})], "f", "u", False
        )
    )
    assert "[Datová zpráva" not in text
    assert text == "m.zfo\n# Datová zpráva: Rozsudek\n\n" + plain.split("\n", 1)[1]


def test_a_csv_on_a_read_only_directory_is_converted_in_the_temp_dir(tmp_path):
    readonly = tmp_path / "ro"
    readonly.mkdir()
    csv = readonly / "data.csv"
    csv.write_bytes(b"a,b\n1,2\n")
    readonly.chmod(0o555)
    try:
        if os.access(readonly, os.W_OK):
            pytest.skip("running as a user that can write anywhere (root)")
        loader, _, _ = get_loader("data.csv", "text/csv", str(csv))
        assert os.path.dirname(loader._temp_filepath) == tempfile.gettempdir()
        assert loader.load()[0].page_content
    finally:
        readonly.chmod(0o755)


def test_the_csv_copy_falls_back_when_writing_beside_the_original_fails(
    tmp_path, monkeypatch
):
    from app.utils import document_loader

    csv = tmp_path / "data.csv"
    csv.write_bytes(b"a,b\n1,2\n")
    real = tempfile.NamedTemporaryFile

    def refuse_beside(*args, **kwargs):
        if kwargs.get("dir") == str(tmp_path):
            raise PermissionError(13, "Permission denied")
        return real(*args, **kwargs)

    monkeypatch.setattr(document_loader.tempfile, "NamedTemporaryFile", refuse_beside)
    loader, _, _ = get_loader("data.csv", "text/csv", str(csv))
    try:
        assert os.path.dirname(loader._temp_filepath) != str(tmp_path)
        assert loader.load()[0].page_content
    finally:
        os.remove(loader._temp_filepath)


def test_reasons_never_name_the_random_temp_file():
    def loader_for(name, mime, path, raw_text=False):
        raise ValueError(f"{os.path.basename(path)} is not an Outlook MSG file")

    [result] = read_contained_files(
        [ContainedFile("zprava.msg", "application/vnd.ms-outlook", b"x")],
        "m.zfo",
        loader_for=loader_for,
    )
    assert result.detail == "zprava.msg is not an Outlook MSG file"


def test_a_name_that_looks_like_a_regex_template_is_used_literally():
    def loader_for(name, mime, path, raw_text=False):
        raise ValueError(f"Error loading {path}")

    [result] = read_contained_files(
        [ContainedFile(r"a\1b\g<0>.txt", "text/plain", b"x")],
        "m.zfo",
        loader_for=loader_for,
    )
    assert result.detail == r"Error loading a\1b\g<0>.txt"


def test_a_service_error_is_reduced_to_its_status():
    class SDKError(Exception):
        status_code = 400

    def loader_for(name, mime, path, raw_text=False):
        raise SDKError(
            'API error occurred: Status 400. Body: {"message": "internal details"}'
        )

    [result] = read_contained_files(
        [ContainedFile("a.pdf", "application/pdf", b"%PDF")],
        "m.zfo",
        loader_for=loader_for,
    )
    assert result.detail == "HTTP 400"


@pytest.mark.parametrize(
    "replace,value",
    [
        (
            "<q:dmMessageStatus>6</q:dmMessageStatus>",
            "<q:dmMessageStatus>²</q:dmMessageStatus>",
        ),
        (
            "<q:dmMessageStatus>6</q:dmMessageStatus>",
            "<q:dmMessageStatus>" + "9" * 5000 + "</q:dmMessageStatus>",
        ),
        (
            "<q:dmAcceptanceTime>2026-03-14T10:02:00.0+01:00</q:dmAcceptanceTime>",
            "<q:dmAcceptanceTime>0001-01-01T00:00:00+14:00</q:dmAcceptanceTime>",
        ),
    ],
    ids=["superscript", "huge", "overflow"],
)
def test_malformed_values_are_left_out_not_a_crash(tmp_path, replace, value):
    xml = message_xml("").replace(replace, value)
    docs = load(tmp_path, zfo(xml))
    assert docs[0].page_content.startswith("# Datová zpráva: Rozsudek")


def test_deeply_nested_xml_content_is_refused_as_damaged():
    deep = "<a>" * 3000 + "</a>" * 3000
    files = (
        '<p:dmFile dmMimeType="text/xml" dmFileDescr="form">'
        f"<p:dmXMLContent>{deep}</p:dmXMLContent></p:dmFile>"
    )
    with pytest.raises(NotADataBoxMessage, match="nested too deeply"):
        read_message(message_xml(files).encode())


def test_a_deduplicated_long_name_stays_within_200_characters():
    name = "x" * 300 + ".pdf"
    files = dm_file(name, b"%PDF", "application/pdf") * 2
    second = read_message(message_xml(files).encode()).attachments[1]
    assert len(second.name) == 200 and second.name.endswith(" (2).pdf")
