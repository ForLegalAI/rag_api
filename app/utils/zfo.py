# app/utils/zfo.py
"""Czech data-box messages (``.zfo``).

A ``.zfo`` exported from a Czech data box (ISDS) is the message as the system
signed it: a CMS (PKCS#7) SignedData structure whose content is XML. That XML
holds the envelope (``dmDm``: sender, recipient, subject, reference numbers),
the attached files base64-encoded inside it and, beside the envelope, when the
message was delivered to the box and when it was accepted (``dmDeliveryTime``,
``dmAcceptanceTime``), from which procedural deadlines run. A delivery receipt
(doručenka) is the same envelope with the delivery events and no files.

:class:`ZfoLoader` returns the envelope, written in Czech, as the first
Document, then the Documents of each attached file, read by the loader a
standalone upload of it would get (:mod:`app.utils.containers`).

**The signature is not verified.** The file is trusted as any upload is;
verifying it would need the ISDS certificate chain and timestamp.

Only what is needed of CMS is read, without a library: the content inside
``SignedData`` (``encapContentInfo``), in DER or BER, its OCTET STRING
primitive or split into pieces. A file that is plain XML is read as it is.
XML with a DOCTYPE is refused, so no entity is ever expanded or fetched.

Ported from the ForLegal knowledge base's reader (``kb/ingestion/zfo.py``),
whose envelope text this writes the same way.
"""

from __future__ import annotations

import base64
import binascii
import os
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import PurePosixPath, PureWindowsPath
from typing import Iterator, List, Optional, Tuple
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from langchain_core.documents import Document

from app.utils.containers import (
    EMPTY,
    NESTED,
    TOO_LARGE,
    TOO_MANY,
    UNSUPPORTED,
    ContainedFile,
    ContainedResult,
    ContainerLoader,
    read_contained_files,
)

ZFO_EXTENSIONS = frozenset({"zfo"})
ZFO_MEDIA_TYPE = "application/vnd.software602.filler.form-xml-zip"

# 1.2.840.113549.1.7.2, id-signedData, as its DER content bytes.
_SIGNED_DATA = bytes.fromhex("2a864886f70d010702")

# What the attached files are commonly sent as, for naming one that came
# without an extension; the loader for it is chosen by that name.
_EXTENSION_FOR = {
    "application/pdf": ".pdf",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/rtf": ".rtf",
    "text/rtf": ".rtf",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/tiff": ".tif",
    "text/plain": ".txt",
    "message/rfc822": ".eml",
}

# dmMessageStatus, as data-box clients name them.
_STATUS = {
    1: "podána",
    2: "označena časovým razítkem",
    3: "neprošla antivirovou kontrolou",
    4: "dodána do datové schránky",
    5: "doručena fikcí",
    6: "doručena přihlášením",
    7: "přečtena",
    8: "nedoručitelná",
    9: "obsah smazán",
    10: "uložena v datovém trezoru",
}

# Why an attachment was not read, as the envelope lists it.
_NOT_READ = {
    EMPTY: "prázdný soubor",
    UNSUPPORTED: "nepodporovaný formát",
    NESTED: "vložená datová zpráva; nahrajte ji samostatně",
    TOO_MANY: "překročen limit počtu příloh",
    TOO_LARGE: "překročen limit celkové velikosti příloh",
}

_PRAGUE: Optional[ZoneInfo]
try:
    _PRAGUE = ZoneInfo("Europe/Prague")
except ZoneInfoNotFoundError:  # no time-zone data: times stay as written
    _PRAGUE = None

_CONTROL = re.compile(r"[\x00-\x1f\x7f]+")


class NotADataBoxMessage(ValueError):
    """The file is not a data-box message, or it is damaged (HTTP 400)."""


# --- what a message holds ------------------------------------------------------
@dataclass
class DataBoxMessage:
    receipt: bool  # a delivery receipt (doručenka): envelope and events, no files
    envelope: dict = field(default_factory=dict)
    delivered: Optional[str] = None  # dmDeliveryTime, as written
    accepted: Optional[str] = None  # dmAcceptanceTime, as written
    status: Optional[int] = None
    events: List[Tuple[Optional[str], str]] = field(default_factory=list)
    attachments: List[ContainedFile] = field(default_factory=list)


def read_message(data: bytes) -> DataBoxMessage:
    """The message in a ``.zfo`` file (or its plain XML)."""
    xml = _xml_of(data)
    if b"<!DOCTYPE" in xml or b"<!ENTITY" in xml:
        # A data-box message never has one; refused so no entity can be
        # expanded or fetched.
        raise NotADataBoxMessage("This .zfo file is not a data-box message.")
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        raise NotADataBoxMessage(
            "This .zfo file is damaged: its message cannot be read."
        ) from None

    container, envelope = _envelope(root)
    if envelope is None or container is None:
        raise NotADataBoxMessage(
            "This .zfo file is not a data-box message (it may be a form from another program)."
        )
    message = DataBoxMessage(receipt=_local(container.tag) == "dmDelivery")
    for child in envelope:
        name = _local(child.tag)
        if name != "dmFiles" and len(child) == 0:
            value = _clean(child.text)
            if value:
                message.envelope[name] = value
    message.delivered = _child_text(
        container, "dmDeliveryTime"
    ) or message.envelope.get("dmDeliveryTime")
    message.accepted = _child_text(
        container, "dmAcceptanceTime"
    ) or message.envelope.get("dmAcceptanceTime")
    status = _child_text(container, "dmMessageStatus") or message.envelope.get(
        "dmMessageStatus"
    )
    if status and status.isdigit():
        message.status = int(status)
    for event in container.iter():
        if _local(event.tag) == "dmEvent":
            message.events.append(
                (
                    _child_text(event, "dmEventTime"),
                    _child_text(event, "dmEventDescr") or "",
                )
            )
    files = [el for el in container.iter() if _local(el.tag) == "dmFile"]
    taken: set = set()
    for position, element in enumerate(files, start=1):
        attachment = _attachment(element, position)
        # Two files of one name would be one name in every citation.
        name, n = attachment.name, 1
        while name.lower() in taken:
            n += 1
            path = PurePosixPath(attachment.name)
            name = f"{path.stem} ({n}){path.suffix}"
        taken.add(name.lower())
        if name != attachment.name:
            attachment = ContainedFile(
                name=name,
                media_type=attachment.media_type,
                data=attachment.data,
                main=attachment.main,
            )
        message.attachments.append(attachment)
    # The main document first, as data-box clients list them.
    message.attachments.sort(key=lambda a: not a.main)
    return message


# --- the loader ----------------------------------------------------------------
class ZfoLoader(ContainerLoader):
    """A data-box message: the envelope, then each attached file's Documents.

    Envelope Document metadata: ``source`` (the ``.zfo``'s file name),
    ``part="envelope"``, ``title`` and no ``page``. Attachment Documents:
    ``source``, ``attachment``, ``part="attachment"``, ``page`` as the
    attachment's loader gave it, and ``container_context``, the one line
    ``/embed`` puts before each of their chunks. The first Document of each
    attachment starts with ``## Příloha N: <name>``.
    """

    def __init__(self, filepath: str, filename: str, raw_text: bool = False):
        self.filepath = filepath
        self.filename = (
            os.path.basename((filename or "").replace("\\", "/")) or "zprava.zfo"
        )
        self.raw_text = raw_text
        self.title: Optional[str] = None
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        from app.utils.document_loader import clean_text

        with open(self.filepath, "rb") as f:
            message = read_message(f.read())
        results = read_contained_files(
            message.attachments, self.filename, raw_text=self.raw_text
        )
        self.title = _title(message)
        context = _context(message)

        documents = [
            Document(
                page_content=_envelope_markdown(message, results),
                metadata={
                    "source": self.filename,
                    "part": "envelope",
                    "title": self.title,
                },
            )
        ]
        for position, result in enumerate(results, start=1):
            if not result.read:
                continue
            name = result.file.name
            heading = f"## Příloha {position}: {name}"
            parts = result.documents or [
                Document(
                    page_content="",
                    metadata={
                        "source": self.filename,
                        "attachment": name,
                        "part": "attachment",
                    },
                )
            ]
            for index, document in enumerate(parts):
                text = clean_text(document.page_content or "")
                if index == 0:
                    text = f"{heading}\n\n{text}".rstrip()
                document.page_content = text
                document.metadata["container_context"] = context
                documents.append(document)
        return documents

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()


# --- the envelope ----------------------------------------------------------------
def _title(message: DataBoxMessage) -> str:
    env = message.envelope
    subject = env.get("dmAnnotation") or (
        f"datová zpráva {env['dmID']}" if env.get("dmID") else "datová zpráva"
    )
    if message.receipt:
        subject = f"Doručenka: {subject}"
    when = _parse_time(message.accepted or message.delivered)
    title = f"{when:%Y-%m-%d} {subject}" if when else subject
    return title[:200].strip()


def _context(message: DataBoxMessage) -> str:
    """'Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026'."""
    env = message.envelope
    kind = "Doručenka" if message.receipt else "Datová zpráva"
    parts = [f"{kind}: {env.get('dmAnnotation') or env.get('dmID') or 'bez předmětu'}"]
    if env.get("dmSender"):
        parts.append(env["dmSender"])
    moment = _parse_time(message.accepted or message.delivered)
    if moment is not None:
        parts.append(f"doručeno {moment.day}. {moment.month}. {moment.year}")
    return " · ".join(parts)


def _envelope_markdown(message: DataBoxMessage, results: List[ContainedResult]) -> str:
    env = message.envelope
    kind = "Doručenka" if message.receipt else "Datová zpráva"
    lines = [
        f"# {kind}: {env.get('dmAnnotation') or env.get('dmID') or 'bez předmětu'}",
        "",
    ]

    def item(label: str, value: Optional[str]) -> None:
        if value:
            lines.append(f"- {label}: {value}")

    item("Věc", env.get("dmAnnotation"))
    item("Odesílatel", _party(env, "dmSender", "dmSenderAddress", "dbIDSender"))
    item("Adresát", _party(env, "dmRecipient", "dmRecipientAddress", "dbIDRecipient"))
    item("K rukám", env.get("dmToHands"))
    item("Č. j. odesílatele", env.get("dmSenderRefNumber"))
    item("Sp. zn. odesílatele", env.get("dmSenderIdent"))
    item("Č. j. adresáta", env.get("dmRecipientRefNumber"))
    item("Sp. zn. adresáta", env.get("dmRecipientIdent"))
    item("Dodáno do datové schránky", _when(message.delivered))
    accepted = _when(message.accepted)
    if accepted and message.status == 5:
        accepted += ", fikcí"
    elif accepted and message.status == 6:
        accepted += ", přihlášením"
    item("Doručeno", accepted)
    if message.status in _STATUS:
        item("Stav zprávy", _STATUS[message.status])
    if (env.get("dmPersonalDelivery") or "").lower() in ("true", "1"):
        item("Do vlastních rukou", "ano")
    item("Zmocnění", _legal_title(env))
    item("ID zprávy", env.get("dmID"))
    if results:
        lines.append("- Přílohy:")
        for position, result in enumerate(results, start=1):
            notes = ["hlavní písemnost"] if result.file.main else []
            if not result.read:
                problem = (
                    _NOT_READ.get(result.problem) or f"nelze přečíst: {result.detail}"
                )
                notes.append(f"nepřečteno: {problem}")
            suffix = f" ({'; '.join(notes)})" if notes else ""
            lines.append(f"  {position}. {result.file.name}{suffix}")
    elif not message.receipt:
        lines.append("- Přílohy: žádné")
    if message.events:
        lines += ["", "## Události", ""]
        for when, description in message.events:
            stamp = _when(when)
            lines.append(f"- {stamp}: {description}" if stamp else f"- {description}")
    return "\n".join(lines).rstrip()


def _party(env: dict, name: str, address: str, box: str) -> Optional[str]:
    parts = [p for p in (env.get(name), env.get(address)) if p]
    if not parts and not env.get(box):
        return None
    text = ", ".join(parts) or "neuvedeno"
    return f"{text} (datová schránka {env[box]})" if env.get(box) else text


def _legal_title(env: dict) -> Optional[str]:
    law, year = env.get("dmLegalTitleLaw"), env.get("dmLegalTitleYear")
    if not law or law == "0":
        return None
    parts = [
        f"zákon č. {law}/{year} Sb." if year and year != "0" else f"zákon č. {law}"
    ]
    for key, label in (
        ("dmLegalTitleSect", "§ "),
        ("dmLegalTitlePar", "odst. "),
        ("dmLegalTitlePoint", "písm. "),
    ):
        value = env.get(key)
        if value and value != "0":
            parts.append(f"{label}{value}")
    return ", ".join(parts)


def _parse_time(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    try:
        moment = datetime.fromisoformat(value)
    except ValueError:
        return None
    if moment.tzinfo is not None and _PRAGUE is not None:
        moment = moment.astimezone(_PRAGUE)
    return moment


def _when(value: Optional[str]) -> Optional[str]:
    """'14. 3. 2024 10:02 (2024-03-14)', in Prague time; as written if it
    is not a time this can read."""
    moment = _parse_time(value)
    if moment is None:
        return value
    return f"{moment.day}. {moment.month}. {moment.year} {moment:%H:%M} ({moment:%Y-%m-%d})"


# --- XML -----------------------------------------------------------------------
def _local(tag: object) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _clean(text: Optional[str]) -> str:
    return _CONTROL.sub(" ", text or "").strip()


def _child_text(element: ET.Element, name: str) -> Optional[str]:
    for child in element:
        if _local(child.tag) == name:
            return _clean(child.text) or None
    return None


def _envelope(root: ET.Element) -> Tuple[Optional[ET.Element], Optional[ET.Element]]:
    """``dmDm`` and the element holding it (``dmReturnedMessage``, ``dmDelivery``).

    Matched by local name, whatever the namespace: received, sent and receipt
    messages use different ones, and versions of the system differ.
    """
    for parent in root.iter():
        for child in parent:
            if _local(child.tag) == "dmDm":
                return parent, child
    return None, None


def _attachment(element: ET.Element, position: int) -> ContainedFile:
    media_type = (element.get("dmMimeType") or "").strip().lower() or None
    main = (element.get("dmFileMetaType") or "").strip().lower() == "main"
    name = _file_name(element.get("dmFileDescr"), media_type, position)
    data = b""
    for child in element:
        local = _local(child.tag)
        if local == "dmEncodedContent":
            raw = re.sub(rb"\s+", b"", (child.text or "").encode("ascii", "ignore"))
            try:
                data = base64.b64decode(raw, validate=True)
            except (binascii.Error, ValueError):
                raise NotADataBoxMessage(
                    f"This .zfo file is damaged: its attachment {name!r} cannot be decoded."
                ) from None
        elif local == "dmXMLContent":
            data = b"".join(ET.tostring(part, encoding="utf-8") for part in child)
            if not PurePosixPath(name).suffix:
                name += ".xml"
    return ContainedFile(name=name, media_type=media_type, data=data, main=main)


def _file_name(
    described: Optional[str], media_type: Optional[str], position: int
) -> str:
    """The attached file's name, without any path, and with an extension
    where its type gives one."""
    name = _clean(described)
    name = PureWindowsPath(PurePosixPath(name).name).name.strip(". ")
    if not name:
        name = f"priloha-{position}"
    if not PurePosixPath(name).suffix and media_type in _EXTENSION_FOR:
        name += _EXTENSION_FOR[media_type]
    return name[:200]


# --- CMS -----------------------------------------------------------------------
def _xml_of(data: bytes) -> bytes:
    """The XML inside a ``.zfo``: the content of its CMS SignedData, or the
    file itself when it is plain XML."""
    head = data.lstrip(b"\xef\xbb\xbf \t\r\n")[:1]
    if head == b"<":
        return data
    if data[:1] != b"\x30":
        raise NotADataBoxMessage("This .zfo file is not a data-box message.")
    try:
        content = _signed_content(data)
    except (IndexError, ValueError, RecursionError):
        # RecursionError: nesting no real message has, built to exhaust the stack.
        content = None
    if content is None:
        raise NotADataBoxMessage(
            "This .zfo file is not a data-box message, or it is damaged."
        )
    return content


def _signed_content(data: bytes) -> Optional[bytes]:
    # ContentInfo ::= SEQUENCE { contentType OID, content [0] EXPLICIT ... }
    content_info = _children(data, *_value(data, 0))
    if len(content_info) < 2 or content_info[0][0] != 0x06:
        return None
    if data[content_info[0][1] : content_info[0][2]] != _SIGNED_DATA:
        return None
    if content_info[1][0] != 0xA0:
        return None
    explicit = _children(data, content_info[1][1], content_info[1][2])
    if not explicit or explicit[0][0] != 0x30:
        return None
    # SignedData ::= SEQUENCE { version, digestAlgorithms SET, encapContentInfo, ... }
    signed = _children(data, explicit[0][1], explicit[0][2])
    if len(signed) < 3 or signed[2][0] != 0x30:
        return None
    # EncapsulatedContentInfo ::= SEQUENCE { eContentType OID, eContent [0] EXPLICIT OCTET STRING }
    encap = _children(data, signed[2][1], signed[2][2])
    if len(encap) < 2 or encap[1][0] != 0xA0:
        return None  # detached: the content is not in the file
    inner = _children(data, encap[1][1], encap[1][2])
    if not inner:
        return None
    return _octets(data, *inner[0])


def _octets(data: bytes, tag: int, start: int, end: int) -> bytes:
    """An OCTET STRING's bytes, joined when BER split it into pieces."""
    if tag == 0x04:
        return data[start:end]
    if tag == 0x24:
        return b"".join(_octets(data, *part) for part in _children(data, start, end))
    raise ValueError("not an OCTET STRING")


def _value(data: bytes, pos: int) -> Tuple[int, int]:
    """Where the value of the element at ``pos`` starts and ends."""
    _tag, start, end, _next = _element(data, pos)
    return start, end


def _children(data: bytes, start: int, end: int) -> List[Tuple[int, int, int]]:
    """(tag, value start, value end) of each element between start and end."""
    found = []
    pos = start
    while pos < end:
        if data[pos] == 0 and data[pos + 1] == 0:  # end of an indefinite length
            break
        tag, value_start, value_end, pos = _element(data, pos)
        found.append((tag, value_start, value_end))
    if pos > end:
        raise ValueError("element runs past its parent")
    return found


def _element(data: bytes, pos: int) -> Tuple[int, int, int, int]:
    """(tag, value start, value end, next element) of the element at ``pos``.

    Only low tag numbers, which is all CMS uses up to the content. BER's
    indefinite length is found by walking the children to their end mark.
    """
    tag = data[pos]
    if tag & 0x1F == 0x1F:
        raise ValueError("high tag numbers are not used here")
    length = data[pos + 1]
    pos += 2
    if length == 0x80:
        if not tag & 0x20:
            raise ValueError("indefinite length on a primitive element")
        start = pos
        while not (data[pos] == 0 and data[pos + 1] == 0):
            _tag, _s, _e, pos = _element(data, pos)
        return tag, start, pos, pos + 2
    if length & 0x80:
        size = length & 0x7F
        if size == 0 or size > 4:
            raise ValueError("unsupported length")
        length = int.from_bytes(data[pos : pos + size], "big")
        pos += size
    end = pos + length
    if end > len(data):
        raise ValueError("element runs past the end")
    return tag, pos, end, end
