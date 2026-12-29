"""The limit on what /text returns: a clear refusal, never a cut text."""

import logging

import pytest

from app.routes import document_routes
from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.test_zfo_routes import post_embed, post_text, stored  # noqa: F401


@pytest.fixture
def limit(monkeypatch):
    def _limit(value):
        monkeypatch.setattr(document_routes, "TEXT_EXTRACTION_MAX_CHARS", value)

    return _limit


@pytest.mark.parametrize("value", [0, -1])
def test_no_limit(auth_headers, limit, value):
    limit(value)
    text = "smlouva " * 50_000
    response = post_text(auth_headers, "a.txt", text.encode(), "text/plain")
    assert response.status_code == 200
    assert response.json()["text"] == text


def test_a_text_at_the_limit_is_returned(auth_headers, limit):
    limit(5)
    # Characters are counted, not bytes.
    response = post_text(auth_headers, "a.txt", "čtyři".encode(), "text/plain")
    assert response.status_code == 200


@pytest.mark.parametrize("form", [{}, {"pages": "true"}])
def test_a_longer_text_is_refused_with_both_sizes(auth_headers, limit, form):
    limit(1000)
    response = post_text(
        auth_headers, "a.txt", b"tajemstvi " * 200, "text/plain", **form
    )
    assert response.status_code == 413
    body = response.json()
    assert "2,000 characters" in body["detail"] and "1,000" in body["detail"]
    assert "text" not in body and "tajemstvi" not in body["detail"]


def test_the_size_is_logged_without_the_file_name(auth_headers, limit, caplog):
    caplog.set_level(logging.INFO)
    post_text(auth_headers, "Novák v. Beta.txt", b"hello", "text/plain")
    post_text(auth_headers, "Novák v. Beta", b"hello", "text/plain")
    limit(3)
    post_text(auth_headers, "Novák v. Beta.txt", b"hello", "text/plain")
    records = [r for r in caplog.records if "Text extracted" in r.getMessage()]
    assert [r.levelname for r in records] == ["INFO", "INFO", "WARNING"]
    assert "type=txt | parts=1 | chars=5" in records[0].getMessage()
    for record in records:
        assert "Novák" not in record.getMessage()


def test_embedding_is_not_limited(auth_headers, limit, stored):
    limit(10)
    response = post_embed(auth_headers, "a.txt", b"slovo " * 1000, "text/plain")
    assert response.status_code == 200
    assert len(stored) > 1
