"""/text pages and title, the 503 for outages, and what /embed stores."""

import io
from unittest.mock import patch

import pytest
from fastapi.testclient import TestClient

from main import app
from app.routes import document_routes
from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.utils.zfo_fixtures import HTTPStatusError, fake_ocr, message_xml, zfo

client = TestClient(app)


def post_text(headers, name, data, content_type="application/octet-stream", **form):
    return client.post(
        "/text",
        data={"file_id": "f1", "entity_id": "testuser", **form},
        files={"file": (name, io.BytesIO(data), content_type)},
        headers=headers,
    )


@pytest.fixture
def stored(monkeypatch):
    """The chunks /embed prepares for the vector store."""
    chunks = []
    original = document_routes._prepare_documents_sync

    def capture(*args, **kwargs):
        result = original(*args, **kwargs)
        chunks.extend(result)
        return result

    monkeypatch.setattr(document_routes, "_prepare_documents_sync", capture)
    return chunks


def post_embed(headers, name, data, content_type="application/octet-stream"):
    return client.post(
        "/embed",
        data={"file_id": "f1", "entity_id": "testuser"},
        files={"file": (name, io.BytesIO(data), content_type)},
        headers=headers,
    )


# --- /text ------------------------------------------------------------------------
def test_text_without_pages_is_unchanged(auth_headers):
    response = post_text(auth_headers, "a.txt", b"hello", "text/plain")
    assert response.status_code == 200
    assert response.json() == {
        "text": "hello",
        "file_id": "f1",
        "filename": "a.txt",
        "known_type": True,
    }


def test_text_with_pages_for_a_pdf(auth_headers):
    with fake_ocr(pages=["one\x00", "two"]):
        response = post_text(
            auth_headers, "a.pdf", b"%PDF-1.7", "application/pdf", pages="true"
        )
    assert response.status_code == 200
    body = response.json()
    assert body["text"] == "one\ntwo"
    assert body["title"] is None
    assert body["pages"] == [
        {"page": 1, "file": None, "text": "one"},
        {"page": 2, "file": None, "text": "two"},
    ]


def test_text_with_pages_for_a_page_less_file(auth_headers):
    response = post_text(auth_headers, "a.txt", b"hello", "text/plain", pages="true")
    assert response.json()["pages"] == [{"page": None, "file": None, "text": "hello"}]


def test_text_for_a_data_box_message(auth_headers):
    with fake_ocr():
        response = post_text(auth_headers, "DZ_1.zfo", zfo(message_xml()), pages="true")
    assert response.status_code == 200, response.text
    body = response.json()
    assert body["title"] == "2026-03-14 Rozsudek"
    assert body["known_type"] is True
    pages = body["pages"]
    assert [(p["page"], p["file"]) for p in pages] == [
        (None, None),
        (1, "rozsudek.pdf"),
        (2, "rozsudek.pdf"),
        (None, "poučení.txt"),
    ]
    assert pages[0]["text"].startswith("# Datová zpráva: Rozsudek")
    assert pages[1]["text"].startswith("## Příloha 1: rozsudek.pdf\n\n# ROZSUDEK")
    assert body["text"] == "\n".join(p["text"] for p in pages)
    # /text never carries the /embed context line
    assert "[Datová zpráva" not in body["text"]


def test_text_for_a_data_box_message_without_pages_adds_only_the_title(auth_headers):
    with fake_ocr():
        response = post_text(auth_headers, "DZ_1.zfo", zfo(message_xml()))
    body = response.json()
    assert set(body) == {"text", "file_id", "filename", "known_type", "title"}


def test_text_for_something_that_is_not_a_message_is_400(auth_headers):
    response = post_text(auth_headers, "x.zfo", b"%PDF not a message")
    assert response.status_code == 400
    assert "not a data-box message" in response.json()["detail"]


def test_asic_is_refused_with_400(auth_headers):
    response = post_text(auth_headers, "smlouva.asice", b"PK\x03\x04")
    assert response.status_code == 400
    assert "not supported yet" in response.json()["detail"]


# --- 503 ----------------------------------------------------------------------------
@pytest.mark.parametrize(
    "name,data",
    [("a.pdf", b"%PDF-1.7"), ("DZ_1.zfo", zfo(message_xml()))],
    ids=["pdf", "zfo"],
)
def test_an_ocr_outage_is_503_on_text(auth_headers, name, data):
    with fake_ocr(error=HTTPStatusError(503)):
        response = post_text(auth_headers, name, data)
    assert response.status_code == 503
    assert "Mistral OCR answered HTTP 503" in response.json()["detail"]


def test_an_ocr_outage_is_503_on_embed(auth_headers, stored):
    with fake_ocr(error=HTTPStatusError(429)):
        response = post_embed(auth_headers, "a.pdf", b"%PDF-1.7")
    assert response.status_code == 503
    assert "HTTP 429" in response.json()["detail"]
    assert stored == []


def test_an_ocr_rejection_stays_400(auth_headers):
    with fake_ocr(error=HTTPStatusError(400)):
        response = post_text(auth_headers, "a.pdf", b"%PDF-1.7")
    assert response.status_code == 400
    assert response.json()["detail"].startswith("Error during text extraction")


# --- /embed -------------------------------------------------------------------------
def test_embed_stores_pdf_pages_zero_based(auth_headers, stored):
    with fake_ocr(pages=["first", "second"]):
        response = post_embed(auth_headers, "a.pdf", b"%PDF-1.7")
    assert response.status_code == 200, response.text
    assert [(c.page_content, c.metadata["page"]) for c in stored] == [
        ("first", 0),
        ("second", 1),
    ]


def test_embed_prefixes_attachment_chunks_with_their_message(auth_headers, stored):
    with fake_ocr():
        response = post_embed(auth_headers, "DZ_1.zfo", zfo(message_xml()))
    assert response.status_code == 200, response.text

    envelope = [c for c in stored if c.metadata["part"] == "envelope"]
    attachments = [c for c in stored if c.metadata["part"] == "attachment"]
    assert envelope and attachments
    assert all(c.page_content.startswith("# Datová zpráva") for c in envelope[:1])
    assert not any(c.page_content.startswith("[") for c in envelope)
    assert all("page" not in c.metadata for c in envelope)

    by_page = {
        (c.metadata["attachment"], c.metadata.get("page")): c for c in attachments
    }
    second = by_page[("rozsudek.pdf", 1)]  # page 2 of the PDF, stored 0-based
    assert second.page_content.startswith(
        "[Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026"
        " · příloha rozsudek.pdf, s. 2]\n## Odůvodnění"
    )
    notice = by_page[("poučení.txt", None)]
    assert notice.page_content.startswith(
        "[Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026"
        " · příloha poučení.txt]\n## Příloha 2: poučení.txt"
    )
    for chunk in stored:
        assert chunk.metadata["source"] == "DZ_1.zfo"
        assert chunk.metadata["digest"] == document_routes.generate_digest(
            chunk.page_content
        )


def test_prepare_does_not_touch_pages_that_are_not_positive_ints():
    from langchain_core.documents import Document

    docs = [
        Document(page_content="a", metadata={"page": 0}),
        Document(page_content="b", metadata={"page": "3"}),
        Document(page_content="c", metadata={}),
    ]
    prepared = document_routes._prepare_documents_sync(docs, "f", "u", False)
    assert [d.metadata.get("page") for d in prepared] == [0, "3", None]
