"""The limit on what /text returns: a clear refusal, never a cut text."""

import logging
import os
import subprocess
import sys

import pytest

from app.routes import document_routes
from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.test_zfo_routes import post_embed, post_text, stored  # noqa: F401
from tests.utils.zfo_fixtures import dm_file, message_xml, zfo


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


def logged(caplog):
    return [r for r in caplog.records if "Text extracted" in r.getMessage()]


def test_the_size_is_logged(auth_headers, limit, caplog):
    caplog.set_level(logging.INFO)
    post_text(auth_headers, "a.TXT", b"hello", "text/plain")
    limit(3)
    post_text(auth_headers, "a.txt", b"hello", "text/plain")
    assert [r.levelname for r in logged(caplog)] == ["INFO", "WARNING"]
    for record in logged(caplog):
        assert "type=txt | parts=1 | chars=5" in record.getMessage()
    assert not [r for r in caplog.records if r.levelname == "ERROR"]


@pytest.mark.parametrize(
    "name, kind",
    [
        ("Novak v. Beta", "other"),
        ("Novak vs.Beta", "other"),
        ("Smlouva.Novak", "other"),
        ("spis 12.2024", "other"),
        ("Novak vs.Swift", "code"),
        ("Plna moc Novak J.R", "code"),
        ("Zaloba Alfa s.r.o", "other"),
    ],
)
def test_no_piece_of_the_file_name_is_logged(auth_headers, caplog, name, kind):
    caplog.set_level(logging.INFO)
    post_text(auth_headers, name, b"hello", "text/plain")
    (record,) = logged(caplog)
    # The whole line, so that nothing else can be in it.
    assert record.getMessage() == (
        f"Text extracted | type={kind} | parts=1 | chars=5 | file_id='f1'"
    )


def test_a_file_id_cannot_forge_a_log_line(auth_headers, caplog):
    caplog.set_level(logging.INFO)
    file_id = "f1\nINFO - Text extracted | file_id=evil" + "x" * 1000
    post_text(auth_headers, "a.txt", b"hello", "text/plain", file_id=file_id)
    (record,) = logged(caplog)
    message = record.getMessage()
    assert "\n" not in message and len(message) < 250


def test_a_container_counts_as_a_whole_and_leaves_nothing_behind(
    auth_headers, limit, caplog, tmp_path, monkeypatch
):
    monkeypatch.setattr(document_routes, "RAG_UPLOAD_DIR", str(tmp_path))
    limit(100)
    message = zfo(
        message_xml(
            dm_file("a.txt", b"a" * 80, "text/plain", "main")
            + dm_file("b.txt", b"b" * 80, "text/plain", "enclosure")
        )
    )
    assert post_text(auth_headers, "zprava.zfo", message).status_code == 413
    (record,) = logged(caplog)
    assert "type=zfo | parts=3" in record.getMessage()
    assert not [path for path in tmp_path.rglob("*") if path.is_file()]


@pytest.mark.parametrize("value, expected", [(None, 0), ("", 0), ("250000", 250000)])
def test_the_setting_is_read_from_the_environment(value, expected):
    code = (
        "import tests.conftest\n"
        "from app.routes.document_routes import TEXT_EXTRACTION_MAX_CHARS as limit\n"
        "print('limit', limit)"
    )
    env = {k: v for k, v in os.environ.items() if k != "TEXT_EXTRACTION_MAX_CHARS"}
    if value is not None:
        env["TEXT_EXTRACTION_MAX_CHARS"] = value
    done = subprocess.run(
        [sys.executable, "-c", code], env=env, capture_output=True, text=True
    )
    assert f"limit {expected}\n" in done.stdout


def test_embedding_is_not_limited(auth_headers, limit, stored):
    limit(10)
    response = post_embed(auth_headers, "a.txt", b"slovo " * 1000, "text/plain")
    assert response.status_code == 200
    assert len(stored) > 1
