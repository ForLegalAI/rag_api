"""Text files that are not UTF-8: Czech in Windows-1250 and ISO-8859-2.

chardet 5.x read both as Western encodings (Windows-1252, ISO-8859-1, ...),
garbling every č, ř, ž; chardet 7 tells them apart. langchain_community's own
detection helper cannot take chardet 7's results, so the loader detects by
itself (``AutoEncodingTextLoader``).
"""

import codecs

import pytest
from langchain_community.document_loaders import TextLoader

from app.utils.document_loader import (
    AutoEncodingTextLoader,
    decode_text,
    get_loader,
)

CONTRACT = (
    "Smluvní strany se dohodly, že kupující zaplatí prodávajícímu kupní cenu ve "
    "výši 1 250 000 Kč do čtrnácti dnů ode dne podpisu této smlouvy. Žalobce se "
    "domáhá zaplacení částky s příslušenstvím; soud žalobu zamítl.\n"
)
CSV = (
    "Jméno;Příjmení;Částka;Účet\n"
    "Jiří;Novák;12 500 Kč;Úvěr\n"
    "Žaneta;Dvořáková;8 300 Kč;Půjčka\n"
    "Štěpán;Černý;1 100 Kč;Záloha\n"
)


@pytest.mark.parametrize("encoding", ["windows-1250", "iso-8859-2", "utf-8"])
def test_czech_text_files_load_unchanged(tmp_path, encoding):
    path = tmp_path / "smlouva.txt"
    path.write_bytes(CONTRACT.encode(encoding))
    loader, known_type, _ = get_loader("smlouva.txt", "text/plain", str(path))
    assert isinstance(loader, TextLoader) and known_type
    [doc] = loader.load()
    assert doc.page_content == CONTRACT
    assert doc.metadata == {"source": str(path)}


@pytest.mark.parametrize("encoding", ["windows-1250", "iso-8859-2"])
def test_czech_csv_files_load_unchanged(tmp_path, encoding):
    from app.utils.document_loader import cleanup_temp_encoding_file

    path = tmp_path / "platby.csv"
    path.write_bytes(CSV.encode(encoding))
    loader, _, _ = get_loader("platby.csv", "text/csv", str(path))
    try:
        rows = loader.load()
    finally:
        cleanup_temp_encoding_file(loader)
    text = "\n".join(row.page_content for row in rows)
    for word in ("Jméno", "Příjmení", "Žaneta", "Dvořáková", "Štěpán", "Černý", "Úvěr"):
        assert word in text, (word, text)


@pytest.mark.parametrize(
    "bom,codec",
    [
        (codecs.BOM_UTF8, "utf-8"),
        (codecs.BOM_UTF16_LE, "utf-16-le"),
        (codecs.BOM_UTF16_BE, "utf-16-be"),
        (codecs.BOM_UTF32_LE, "utf-32-le"),
    ],
    ids=["utf8", "utf16le", "utf16be", "utf32le"],
)
def test_a_byte_order_mark_decides(bom, codec):
    assert decode_text(bom + CONTRACT.encode(codec)) == CONTRACT


def test_undecodable_bytes_fail_as_textloader_did(tmp_path, monkeypatch):
    import chardet

    # Nothing detected, and the bytes are not UTF-8.
    monkeypatch.setattr(chardet, "detect_all", lambda raw, **kw: [])
    path = tmp_path / "x.txt"
    path.write_bytes(b"\xff\xfe\xfd not utf-8 \x81")
    with pytest.raises(RuntimeError, match=f"^Error loading {path}$"):
        AutoEncodingTextLoader(str(path)).load()


def test_a_wrong_candidate_is_skipped_for_the_next(monkeypatch):
    import chardet

    monkeypatch.setattr(
        chardet,
        "detect_all",
        lambda raw, **kw: [
            {"encoding": "ascii", "confidence": 0.9},
            {"encoding": "no-such-codec", "confidence": 0.5},
            {"encoding": "windows-1250", "confidence": 0.3},
        ],
    )
    assert decode_text(CONTRACT.encode("windows-1250")) == CONTRACT


def test_chardet_results_with_extra_keys_are_fine(monkeypatch):
    import chardet

    monkeypatch.setattr(
        chardet,
        "detect_all",
        lambda raw, **kw: [
            {
                "encoding": "windows-1250",
                "confidence": 0.3,
                "language": "cs",
                "mime_type": "text/plain",
            }
        ],
    )
    assert decode_text(CONTRACT.encode("windows-1250")) == CONTRACT
