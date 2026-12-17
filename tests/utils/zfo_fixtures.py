"""Data-box messages built by the tests, and a fake Mistral OCR.

A CMS SignedData structure around the XML a data box exports (namespaces and
element names as the ISDS system and libisds use them), in DER and in BER's
indefinite and split forms. Nothing checks the signature, so none is needed.
Ported from the ForLegal knowledge base's tests.
"""

import base64
from contextlib import contextmanager
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

SIGNED_DATA = bytes.fromhex("2a864886f70d010702")
DATA = bytes.fromhex("2a864886f70d010701")
SHA256 = bytes.fromhex("608648016503040201")


def der(tag: int, content: bytes) -> bytes:
    n = len(content)
    if n < 0x80:
        length = bytes([n])
    else:
        size = (n.bit_length() + 7) // 8
        length = bytes([0x80 | size]) + n.to_bytes(size, "big")
    return bytes([tag]) + length + content


def ber(tag: int, *parts: bytes) -> bytes:
    """A constructed element of indefinite length."""
    return bytes([tag, 0x80]) + b"".join(parts) + b"\x00\x00"


def zfo(xml: str, *, form: str = "der") -> bytes:
    content = xml.encode("utf-8")
    if form == "der":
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
    # BER: indefinite lengths throughout, the content split into pieces.
    pieces = [content[i : i + 100] for i in range(0, len(content), 100)]
    econtent = ber(0xA0, ber(0x24, *(der(0x04, p) for p in pieces)))
    encap = ber(0x30, der(0x06, DATA), econtent)
    signed = ber(
        0x30,
        der(0x02, b"\x01"),
        der(0x31, der(0x30, der(0x06, SHA256) + der(0x05, b""))),
        encap,
        der(0x31, b""),
    )
    return ber(0x30, der(0x06, SIGNED_DATA), ber(0xA0, signed))


def b64(data: bytes) -> str:
    text = base64.b64encode(data).decode()
    # Exports wrap long base64 lines.
    return "\n".join(text[i : i + 76] for i in range(0, len(text), 76))


def dm_file(name: str, data: bytes, mime: str, meta: str = "enclosure") -> str:
    return (
        f'<p:dmFile dmMimeType="{mime}" dmFileMetaType="{meta}" dmFileDescr="{name}">'
        f"<p:dmEncodedContent>{b64(data)}</p:dmEncodedContent></p:dmFile>"
    )


# A binary file of no known type (a signed XML invoice packed as ZIP).
BINARY = b"PK\x03\x04\x00\x00binary\x00\x01\x02"


def message_xml(files=None, *, status: int = 6) -> str:
    if files is None:
        files = (
            dm_file(
                "poučení.txt",
                "Poučení: lze se odvolat do 15 dnů.".encode(),
                "text/plain",
            )
            + dm_file(
                "C:\\Spis\\rozsudek.pdf",
                b"%PDF-1.7 rozsudek",
                "application/pdf",
                "main",
            )
            + dm_file("faktura.isdocx", BINARY, "application/octet-stream")
        )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<q:MessageDownloadResponse xmlns:q="http://isds.czechpoint.cz/v20/message"
    xmlns:p="http://isds.czechpoint.cz/v20">
  <q:dmReturnedMessage>
    <p:dmDm>
      <p:dmID>1234567890</p:dmID>
      <p:dbIDSender>abc2def</p:dbIDSender>
      <p:dmSender>Krajský soud v Praze</p:dmSender>
      <p:dmSenderAddress>náměstí Kinských 5, 150 75 Praha 5</p:dmSenderAddress>
      <p:dmSenderType>10</p:dmSenderType>
      <p:dmRecipient>Advokátní kancelář Novák s.r.o.</p:dmRecipient>
      <p:dmRecipientAddress>Národní 1, 110 00 Praha 1</p:dmRecipientAddress>
      <p:dbIDRecipient>xyz9876</p:dbIDRecipient>
      <p:dmToHands>Mgr. Jana Nováková</p:dmToHands>
      <p:dmAnnotation>Rozsudek</p:dmAnnotation>
      <p:dmRecipientRefNumber/>
      <p:dmSenderRefNumber>12 C 34/2025-56</p:dmSenderRefNumber>
      <p:dmRecipientIdent/>
      <p:dmSenderIdent>12 C 34/2025</p:dmSenderIdent>
      <p:dmLegalTitleLaw>99</p:dmLegalTitleLaw>
      <p:dmLegalTitleYear>1963</p:dmLegalTitleYear>
      <p:dmLegalTitleSect>45</p:dmLegalTitleSect>
      <p:dmLegalTitlePar>0</p:dmLegalTitlePar>
      <p:dmLegalTitlePoint/>
      <p:dmPersonalDelivery>true</p:dmPersonalDelivery>
      <p:dmAllowSubstDelivery>true</p:dmAllowSubstDelivery>
      <p:dmFiles>{files}</p:dmFiles>
    </p:dmDm>
    <q:dmHash algorithm="SHA-256">AAAA</q:dmHash>
    <q:dmQTimestamp>AAAA</q:dmQTimestamp>
    <q:dmMessageStatus>{status}</q:dmMessageStatus>
    <q:dmAttachmentSize>12</q:dmAttachmentSize>
    <q:dmDeliveryTime>2026-03-12T09:15:33.123+01:00</q:dmDeliveryTime>
    <q:dmAcceptanceTime>2026-03-14T10:02:00.0+01:00</q:dmAcceptanceTime>
  </q:dmReturnedMessage>
</q:MessageDownloadResponse>"""


RECEIPT_XML = """<?xml version="1.0" encoding="UTF-8"?>
<q:GetDeliveryInfoResponse xmlns:q="http://isds.czechpoint.cz/v20/delivery"
    xmlns:p="http://isds.czechpoint.cz/v20">
  <q:dmDelivery>
    <p:dmDm>
      <p:dmID>555</p:dmID>
      <p:dbIDSender>xyz9876</p:dbIDSender>
      <p:dmSender>Advokátní kancelář Novák s.r.o.</p:dmSender>
      <p:dmRecipient>Krajský soud v Praze</p:dmRecipient>
      <p:dbIDRecipient>abc2def</p:dbIDRecipient>
      <p:dmAnnotation>Odvolání</p:dmAnnotation>
    </p:dmDm>
    <q:dmHash algorithm="SHA-256">AAAA</q:dmHash>
    <q:dmDeliveryTime>2026-04-01T08:00:00+02:00</q:dmDeliveryTime>
    <q:dmAcceptanceTime>2026-04-01T08:30:00+02:00</q:dmAcceptanceTime>
    <q:dmMessageStatus>6</q:dmMessageStatus>
    <q:dmEvents>
      <q:dmEvent>
        <q:dmEventTime>2026-04-01T08:00:00+02:00</q:dmEventTime>
        <q:dmEventDescr>EV5: Zpráva byla dodána do schránky příjemce.</q:dmEventDescr>
      </q:dmEvent>
      <q:dmEvent>
        <q:dmEventTime>2026-04-01T08:30:00+02:00</q:dmEventTime>
        <q:dmEventDescr>EV2: Zpráva byla doručena přihlášením.</q:dmEventDescr>
      </q:dmEvent>
    </q:dmEvents>
  </q:dmDelivery>
</q:GetDeliveryInfoResponse>"""


PDF_PAGES = [
    "# ROZSUDEK\n\nJménem republiky. Žaloba se zamítá.",
    "## Odůvodnění\n\nVýpovědní doba činí třicet dnů.",
]


@contextmanager
def fake_ocr(pages=None, error=None):
    """Mistral OCR answering every request with ``pages`` (markdown strings),
    or raising ``error``. Yields the fake client's ``ocr.process`` mock."""
    from app.utils import document_loader

    client = MagicMock()
    if error is not None:
        client.ocr.process.side_effect = error
    else:
        response = SimpleNamespace(
            pages=[
                SimpleNamespace(markdown=md, images=[]) for md in (pages or PDF_PAGES)
            ]
        )
        client.ocr.process.return_value = response
    with patch.object(
        document_loader, "_mistral_ocr_client", return_value=client
    ), patch.object(document_loader, "MISTRAL_OCR_EMBEDDED_IMAGES", False):
        yield client.ocr.process


class HTTPStatusError(Exception):
    """Shaped like the Mistral SDK's errors: a ``status_code`` attribute."""

    def __init__(self, status_code: int):
        super().__init__(f"HTTP {status_code}")
        self.status_code = status_code
