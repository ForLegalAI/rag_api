"""An .odt through /text and /embed, on its own and in a data-box message."""

import pypandoc
import pytest

from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.test_zfo_routes import post_embed, post_text, stored  # noqa: F401
from tests.utils.odt_fixtures import CONSTRUCTS, MEDIA_TYPE, odt, p
from tests.utils.test_odt import pytestmark  # noqa: F401 (skips without pandoc)
from tests.utils.zfo_fixtures import dm_file, message_xml, zfo


def test_text(auth_headers):
    response = post_text(
        auth_headers, "podani.odt", CONSTRUCTS.read_bytes(), MEDIA_TYPE
    )
    assert response.status_code == 200
    body = response.json()
    assert body["known_type"] is True
    assert "# Vyjádření žalovaného" in body["text"]


def test_text_with_pages_has_one_entry_without_a_page(auth_headers):
    response = post_text(auth_headers, "a.odt", odt(p("x")), MEDIA_TYPE, pages="true")
    assert response.json()["pages"] == [{"page": None, "file": None, "text": "x"}]


def test_a_damaged_file_is_400_and_says_so(auth_headers):
    response = post_text(auth_headers, "a.odt", b"nothing", MEDIA_TYPE)
    assert response.status_code == 400
    assert "This .odt file is damaged and cannot be read." in response.json()["detail"]


@pytest.mark.parametrize("path", [None, "/nonexistent/pandoc"])
def test_missing_pandoc_is_answered_as_for_docx(auth_headers, monkeypatch, path):
    def lookup():
        if path is None:
            raise OSError("No pandoc was found: either install pandoc ...")
        return path

    monkeypatch.setattr(pypandoc, "get_pandoc_path", lookup)
    message = zfo(message_xml(dm_file("a.odt", odt(p("x")), MEDIA_TYPE, "main")))
    for name, data in (("a.odt", odt(p("x"))), ("m.zfo", message)):
        response = post_text(auth_headers, name, data)
        assert response.status_code == 400
        assert "Pandoc is not installed" in response.json()["detail"]


def test_embed(auth_headers, stored):
    response = post_embed(auth_headers, "a.odt", CONSTRUCTS.read_bytes(), MEDIA_TYPE)
    assert response.status_code == 200
    assert response.json()["known_type"] is True
    text = "\n".join(chunk.page_content for chunk in stored)
    assert "Splátka | Datum | Částka" in text


def test_attached_to_a_data_box_message(auth_headers):
    message = zfo(
        message_xml(
            dm_file("podani.odt", odt(p("Text podání.")), MEDIA_TYPE, "main")
            + dm_file("bez pripony", odt(p("Druhá příloha.")), MEDIA_TYPE)
            + dm_file("vadna.odt", b"nothing", MEDIA_TYPE)
        )
    )
    response = post_text(auth_headers, "m.zfo", message, pages="true")
    assert response.status_code == 200
    envelope, *parts = response.json()["pages"]
    assert [(part["file"], part["text"].split("\n\n")[-1]) for part in parts] == [
        ("podani.odt", "Text podání."),
        ("bez pripony.odt", "Druhá příloha."),
    ]
    assert "vadna.odt" in envelope["text"]
    assert "This .odt file is damaged and cannot be read." in envelope["text"]
