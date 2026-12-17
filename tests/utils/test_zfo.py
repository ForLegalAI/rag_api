"""Data-box messages (.zfo): the signed container, the envelope, and the
attached files read by the other loaders."""

import os

import pytest

from app.utils.document_loader import get_loader
from app.utils.errors import ReaderMisconfigured, ReaderUnavailable
from app.utils.zfo import NotADataBoxMessage, ZfoLoader, read_message
from tests.utils.zfo_fixtures import (
    RECEIPT_XML,
    HTTPStatusError,
    dm_file,
    fake_ocr,
    message_xml,
    zfo,
)


def load(tmp_path, data: bytes, name="DZ_1234567890.zfo", raw_text=True):
    path = tmp_path / "upload_0a1b2c.zfo"
    path.write_bytes(data)
    loader, known_type, ext = get_loader(name, "", str(path), raw_text=raw_text)
    assert isinstance(loader, ZfoLoader) and known_type is True and ext == "zfo"
    return list(loader.lazy_load())


# --- the container ---------------------------------------------------------------
@pytest.mark.parametrize("form", ["der", "ber"])
def test_the_message_is_read_out_of_its_signed_container(form):
    message = read_message(zfo(message_xml(), form=form))
    assert message.envelope["dmID"] == "1234567890"
    assert message.envelope["dmSender"] == "Krajský soud v Praze"
    assert message.envelope["dmSenderIdent"] == "12 C 34/2025"
    assert "dmRecipientRefNumber" not in message.envelope  # empty is absent
    assert message.accepted == "2026-03-14T10:02:00.0+01:00"
    assert message.delivered == "2026-03-12T09:15:33.123+01:00"
    assert message.status == 6
    assert not message.receipt


def test_plain_xml_is_read_too():
    assert read_message(message_xml().encode()).envelope["dmAnnotation"] == "Rozsudek"


def test_attachments_come_main_first_without_paths():
    attachments = read_message(zfo(message_xml())).attachments
    assert [a.name for a in attachments] == [
        "rozsudek.pdf",
        "poučení.txt",
        "faktura.isdocx",
    ]
    assert attachments[0].main and attachments[0].data == b"%PDF-1.7 rozsudek"
    assert attachments[1].data.decode() == "Poučení: lze se odvolat do 15 dnů."


def test_attachments_of_one_name_are_told_apart():
    scan = dm_file("scan.pdf", b"%PDF", "application/pdf")
    names = [a.name for a in read_message(zfo(message_xml(scan * 3))).attachments]
    assert names == ["scan.pdf", "scan (2).pdf", "scan (3).pdf"]


def test_deep_nesting_is_refused_as_damaged():
    deep = b"\x30\x80" * 5000 + b"\x00\x00" * 5000
    with pytest.raises(NotADataBoxMessage):
        read_message(deep)


def test_a_nameless_attachment_is_named_by_its_type():
    files = dm_file("", b"%PDF", "application/pdf", "main")
    assert read_message(zfo(message_xml(files))).attachments[0].name == "priloha-1.pdf"


@pytest.mark.parametrize(
    "data",
    [
        b"%PDF-1.7 not a message",
        b"PK\x03\x04 a 602 form",
        b"\x30\x03\x02\x01\x01",  # a SEQUENCE, but not SignedData
        b"\x30\x84\xff\xff\xff\xff",  # a length past the end
        b"",
    ],
)
def test_what_is_not_a_message_is_refused(data):
    with pytest.raises(NotADataBoxMessage):
        read_message(data)


def test_xml_that_is_not_a_message_is_refused():
    with pytest.raises(NotADataBoxMessage, match="not a data-box message"):
        read_message(zfo("<form><field>x</field></form>"))


def test_entities_are_never_expanded():
    xml = '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]><x>&a;</x>'
    with pytest.raises(NotADataBoxMessage):
        read_message(zfo(xml))


def test_damaged_base64_is_refused():
    files = (
        '<p:dmFile dmMimeType="application/pdf" dmFileMetaType="main" dmFileDescr="a.pdf">'
        "<p:dmEncodedContent>@@@not base64@@@</p:dmEncodedContent></p:dmFile>"
    )
    with pytest.raises(NotADataBoxMessage, match="a.pdf"):
        read_message(zfo(message_xml(files)))


def test_not_a_message_is_a_value_error_so_the_routes_answer_400():
    assert issubclass(NotADataBoxMessage, ValueError)


# --- the documents -----------------------------------------------------------------
def test_the_envelope_leads_and_each_attachment_follows(tmp_path):
    with fake_ocr() as ocr:
        docs = load(tmp_path, zfo(message_xml()))

    envelope = docs[0]
    assert envelope.metadata == {
        "source": "DZ_1234567890.zfo",
        "part": "envelope",
        "title": "2026-03-14 Rozsudek",
    }
    text = envelope.page_content
    assert text.startswith("# Datová zpráva: Rozsudek\n\n- Věc: Rozsudek\n")
    for line in (
        "- Odesílatel: Krajský soud v Praze, náměstí Kinských 5, 150 75 Praha 5 "
        "(datová schránka abc2def)",
        "- Adresát: Advokátní kancelář Novák s.r.o., Národní 1, 110 00 Praha 1 "
        "(datová schránka xyz9876)",
        "- K rukám: Mgr. Jana Nováková",
        "- Č. j. odesílatele: 12 C 34/2025-56",
        "- Sp. zn. odesílatele: 12 C 34/2025",
        "- Dodáno do datové schránky: 12. 3. 2026 09:15 (2026-03-12)",
        "- Doručeno: 14. 3. 2026 10:02 (2026-03-14), přihlášením",
        "- Stav zprávy: doručena přihlášením",
        "- Do vlastních rukou: ano",
        "- Zmocnění: zákon č. 99/1963 Sb., § 45",
        "- ID zprávy: 1234567890",
        "- Přílohy:",
        "  1. rozsudek.pdf (hlavní písemnost)",
        "  2. poučení.txt",
        "  3. faktura.isdocx (nepřečteno: nepodporovaný formát)",
    ):
        assert line in text.split("\n"), line
    assert "Č. j. adresáta" not in text  # empty fields are left out

    assert ocr.call_count == 1, "only the PDF goes to OCR"
    rest = docs[1:]
    assert [(d.metadata.get("page"), d.metadata["attachment"]) for d in rest] == [
        (1, "rozsudek.pdf"),
        (2, "rozsudek.pdf"),
        (None, "poučení.txt"),
    ]
    assert all(d.metadata["part"] == "attachment" for d in rest)
    assert rest[0].page_content.startswith("## Příloha 1: rozsudek.pdf\n\n# ROZSUDEK")
    assert not rest[1].page_content.startswith("## Příloha")  # only the first page
    assert (
        rest[2].page_content
        == "## Příloha 2: poučení.txt\n\nPoučení: lze se odvolat do 15 dnů."
    )
    assert rest[0].metadata["container_context"] == (
        "Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026"
    )


def test_source_is_never_a_temporary_path(tmp_path):
    with fake_ocr():
        docs = load(tmp_path, zfo(message_xml()))
    for doc in docs:
        assert doc.metadata["source"] == "DZ_1234567890.zfo"
        for value in doc.metadata.values():
            assert not (
                isinstance(value, str) and os.sep + "tmp" in value
            ), doc.metadata


def test_attachments_are_removed_after_reading(tmp_path, monkeypatch):
    import tempfile

    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path / "t"))
    (tmp_path / "t").mkdir()
    with fake_ocr():
        load(tmp_path, zfo(message_xml()))
    assert list((tmp_path / "t").iterdir()) == []


def test_acceptance_by_fiction_is_said(tmp_path):
    with fake_ocr():
        text = load(tmp_path, zfo(message_xml(status=5)))[0].page_content
    assert "- Doručeno: 14. 3. 2026 10:02 (2026-03-14), fikcí" in text
    assert "- Stav zprávy: doručena fikcí" in text


def test_a_delivery_receipt_lists_its_events(tmp_path):
    with fake_ocr() as ocr:
        docs = load(tmp_path, zfo(RECEIPT_XML), name="DD_555.zfo")
    assert len(docs) == 1
    assert docs[0].metadata["title"] == "2026-04-01 Doručenka: Odvolání"
    text = docs[0].page_content
    assert text.startswith("# Doručenka: Odvolání")
    assert "## Události" in text
    assert (
        "- 1. 4. 2026 08:30 (2026-04-01): EV2: Zpráva byla doručena přihlášením."
        in text
    )
    assert "Přílohy" not in text
    assert ocr.call_count == 0


def test_a_message_without_attachments_says_so(tmp_path):
    docs = load(tmp_path, zfo(message_xml("")))
    assert "- Přílohy: žádné" in docs[0].page_content


def test_an_attachment_the_loader_rejects_is_noted_not_fatal(tmp_path):
    with fake_ocr(error=HTTPStatusError(400)):
        docs = load(tmp_path, zfo(message_xml()))
    assert (
        "  1. rozsudek.pdf (hlavní písemnost; nepřečteno: nelze přečíst: HTTP 400)"
        in docs[0].page_content
    )
    assert [d.metadata.get("attachment") for d in docs] == [None, "poučení.txt"]


def test_a_legacy_doc_attachment_is_noted_with_the_reason(tmp_path):
    files = dm_file(
        "stary.doc", b"\xd0\xcf\x11\xe0 old word", "application/msword", "main"
    )
    docs = load(tmp_path, zfo(message_xml(files)))
    assert "stary.doc (hlavní písemnost; nepřečteno: nelze přečíst: Legacy .doc" in (
        docs[0].page_content
    )


@pytest.mark.parametrize(
    "error",
    [HTTPStatusError(503), HTTPStatusError(429)],
    ids=["503", "429"],
)
def test_an_ocr_outage_fails_the_whole_message(tmp_path, error):
    with fake_ocr(error=error), pytest.raises(ReaderUnavailable):
        load(tmp_path, zfo(message_xml()))


def test_a_missing_ocr_key_fails_the_whole_message(tmp_path):
    from unittest.mock import patch

    from app.utils import document_loader

    with patch.object(document_loader, "MISTRAL_API_KEY", None), pytest.raises(
        ReaderMisconfigured
    ):
        load(tmp_path, zfo(message_xml()))


def test_a_message_inside_a_message_is_not_opened(tmp_path):
    inner = zfo(message_xml())
    files = dm_file(
        "puvodni.zfo", inner, "application/vnd.software602.filler.form-xml-zip", "main"
    )
    with fake_ocr() as ocr:
        docs = load(tmp_path, zfo(message_xml(files)))
    assert (
        "puvodni.zfo (hlavní písemnost; nepřečteno: vložená datová zpráva; nahrajte ji samostatně)"
        in docs[0].page_content
    )
    assert len(docs) == 1 and ocr.call_count == 0


def test_an_empty_attachment_is_noted(tmp_path):
    files = dm_file("prazdny.pdf", b"", "application/pdf")
    docs = load(tmp_path, zfo(message_xml(files)))
    assert "prazdny.pdf (nepřečteno: prázdný soubor)" in docs[0].page_content


def test_an_unknown_text_attachment_is_read_as_text(tmp_path):
    files = dm_file(
        "faktura.isdoc", b"<Invoice>100 CZK</Invoice>", "application/octet-stream"
    )
    docs = load(tmp_path, zfo(message_xml(files)))
    assert (
        docs[1].page_content
        == "## Příloha 1: faktura.isdoc\n\n<Invoice>100 CZK</Invoice>"
    )


def test_attachments_past_the_count_limit_are_listed_not_read(tmp_path, monkeypatch):
    from app.utils import containers

    monkeypatch.setattr(containers, "CONTAINER_MAX_ATTACHMENTS", 1)
    files = dm_file("a.txt", b"first", "text/plain") + dm_file(
        "b.txt", b"second", "text/plain"
    )
    docs = load(tmp_path, zfo(message_xml(files)))
    text = docs[0].page_content
    assert "  1. a.txt" in text and "b.txt" not in text
    assert "  … další přílohy: 1 (nepřečteno: překročen limit počtu příloh)" in text
    assert [d.metadata.get("attachment") for d in docs] == [None, "a.txt"]


def test_attachments_past_the_size_limit_are_listed_not_read(tmp_path, monkeypatch):
    from app.utils import containers

    monkeypatch.setattr(containers, "CONTAINER_MAX_TOTAL_BYTES", 10)
    files = dm_file("a.txt", b"12345", "text/plain") + dm_file(
        "b.txt", b"1234567", "text/plain"
    )
    docs = load(tmp_path, zfo(message_xml(files)))
    assert "  2. b.txt (nepřečteno: překročen limit celkové velikosti příloh)" in (
        docs[0].page_content
    )


def test_title_falls_back_to_delivery_and_message_id(tmp_path):
    xml = message_xml("").replace("<p:dmAnnotation>Rozsudek</p:dmAnnotation>", "")
    xml = xml.replace(
        "<q:dmAcceptanceTime>2026-03-14T10:02:00.0+01:00</q:dmAcceptanceTime>", ""
    )
    docs = load(tmp_path, zfo(xml))
    assert docs[0].metadata["title"] == "2026-03-12 datová zpráva 1234567890"
    assert docs[0].page_content.startswith("# Datová zpráva: 1234567890")


# --- routing ------------------------------------------------------------------------
@pytest.mark.parametrize(
    "name,content_type",
    [
        ("zprava.ZFO", ""),
        ("zprava", "application/vnd.software602.filler.form-xml-zip"),
    ],
)
def test_zfo_is_routed_by_extension_or_type(tmp_path, name, content_type):
    path = tmp_path / "f"
    path.write_bytes(b"")
    loader, known_type, _ = get_loader(name, content_type, str(path))
    assert isinstance(loader, ZfoLoader) and known_type


@pytest.mark.parametrize(
    "name,content_type",
    [
        ("smlouva.asice", ""),
        ("smlouva.asics", ""),
        ("smlouva.sce", ""),
        ("smlouva.scs", ""),
        ("smlouva", "application/vnd.etsi.asic-e+zip"),
        ("smlouva", "application/vnd.etsi.asic-s+zip"),
    ],
)
def test_asic_containers_are_refused_for_now(tmp_path, name, content_type):
    path = tmp_path / "f"
    path.write_bytes(b"PK\x03\x04")
    with pytest.raises(ValueError, match="ASiC containers .* are not supported yet"):
        get_loader(name, content_type, str(path))
