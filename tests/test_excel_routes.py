"""A workbook through /text and /embed, on its own and in a data-box message."""

from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.test_zfo_routes import post_embed, post_text, stored  # noqa: F401
from tests.utils.excel_fixtures import FIXTURES, XLS, XLSX, book
from tests.utils.zfo_fixtures import dm_file, message_xml, zfo

DAMAGES = (FIXTURES / "excel_damages.xlsx").read_bytes()


def test_text_with_pages(auth_headers):
    response = post_text(auth_headers, "skoda.xlsx", DAMAGES, XLSX, pages="true")
    assert response.status_code == 200
    body = response.json()
    assert body["known_type"] is True
    assert "| 3 |  | Smluvní pokuta | 25000.00 Kč" in body["text"]
    assert "|\n\n## Splátkový kalendář\n\n|" in body["text"]
    assert [(p["page"], p["file"]) for p in body["pages"]] == [(None, None)] * 3


def test_an_unreadable_file_is_400_and_says_why(auth_headers):
    response = post_text(auth_headers, "a.xls", b"<html></html>", XLS)
    assert response.status_code == 400
    assert "a web page (HTML)" in response.json()["detail"]


def test_embed(auth_headers, stored):
    response = post_embed(auth_headers, "skoda.xlsx", DAMAGES, XLSX)
    assert response.status_code == 200
    assert [chunk.metadata["sheet"] for chunk in stored] == [
        "Vyčíslení škody",
        "Splátkový kalendář",
        "Interní",
    ]
    assert "page" not in stored[0].metadata


def test_attached_to_a_data_box_message(auth_headers):
    message = zfo(
        message_xml(
            dm_file("skoda.xlsx", DAMAGES, XLSX, "main")
            + dm_file("jiny.ods", b"PK\x03\x04", "application/zip", "enclosure")
        )
    )
    response = post_text(auth_headers, "zprava.zfo", message)
    assert response.status_code == 200
    text = response.json()["text"]
    assert "## Příloha 1: skoda.xlsx" in text
    assert "| 3 |  | Smluvní pokuta | 25000.00 Kč" in text


def test_chunks_of_an_attachment_keep_the_header(auth_headers, stored):
    rows = [["Věc", "Kusů", "Cena"], *(["zboží", n, n * 2] for n in range(300))]
    message = zfo(message_xml(dm_file("a.xlsx", book(*rows), XLSX, "main")))
    assert post_embed(auth_headers, "zprava.zfo", message).status_code == 200
    chunks = [c for c in stored if c.metadata.get("sheet")]
    assert len(chunks) > 3
    for chunk in chunks:
        assert "| Věc | Kusů | Cena |" in chunk.page_content
