"""A presentation through /text and /embed, on its own and in a data-box message."""

from app.utils.document_loader import process_documents
from tests.test_main import auth_headers, override_vector_store  # noqa: F401 (fixtures)
from tests.test_zfo_routes import post_embed, post_text, stored  # noqa: F401
from tests.utils.pptx_fixtures import PPTX, deck
from tests.utils.zfo_fixtures import dm_file, message_xml, zfo

DECK = deck(("Nároky", "pokuta 25 000 Kč"), (None, None), ("Závěr", "smír"))


def test_text_with_pages(auth_headers):
    response = post_text(auth_headers, "a.pptx", DECK, PPTX, pages="true")
    assert response.status_code == 200
    body = response.json()
    assert body["text"] == (
        "## Slide 1: Nároky\n\n- pokuta 25 000 Kč\n\n## Slide 2\n\n"
        "## Slide 3: Závěr\n\n- smír"
    )
    assert [page["page"] for page in body["pages"]] == [1, 2, 3]


def test_an_unreadable_file_is_400_and_says_why(auth_headers):
    response = post_text(auth_headers, "a.pptx", DECK[:-300], PPTX)
    assert response.status_code == 400
    assert "PowerPoint file is damaged" in response.json()["detail"]


def test_embed_stores_the_slide_as_the_page(auth_headers, stored):
    assert post_embed(auth_headers, "a.pptx", DECK, PPTX).status_code == 200
    # Stored pages count from 0; LibreChat shows them from 1.
    assert [(c.metadata["page"], c.page_content) for c in stored] == [
        (0, "## Slide 1: Nároky\n\n- pokuta 25 000 Kč"),
        (2, "## Slide 3: Závěr\n\n- smír"),
    ]


def test_two_presentations_in_one_message_keep_all_headings(auth_headers, stored):
    message = zfo(
        message_xml(
            dm_file("a.pptx", DECK, PPTX, "main")
            + dm_file("b.pptx", DECK, PPTX, "enclosure")
        )
    )
    assert post_embed(auth_headers, "zprava.zfo", message).status_code == 200
    whole = process_documents(stored)
    assert whole.count("## Slide 1: Nároky") == whole.count("## Slide 3: Závěr") == 2


def test_attached_to_a_data_box_message(auth_headers, stored):
    message = zfo(message_xml(dm_file("a.pptx", DECK, PPTX, "main")))
    text = post_text(auth_headers, "zprava.zfo", message).json()["text"]
    assert "## Příloha 1: a.pptx" in text and "- pokuta 25 000 Kč" in text
    assert post_embed(auth_headers, "zprava.zfo", message).status_code == 200
    last = stored[-1]
    assert last.metadata["page"] == 2 and "s. 3]\n" in last.page_content
