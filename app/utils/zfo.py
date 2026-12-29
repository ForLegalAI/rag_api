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

from app.utils import containers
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
    "application/vnd.oasis.opendocument.text": ".odt",
    "application/rtf": ".rtf",
    "text/rtf": ".rtf",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-excel": ".xls",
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
    # Attached files past CONTAINER_MAX_ATTACHMENTS: counted, never decoded.
    omitted: int = 0


def read_message(
    data: bytes,
    *,
    max_files: Optional[int] = None,
    max_total_bytes: Optional[int] = None,
) -> DataBoxMessage:
    """The message in a ``.zfo`` file (or its plain XML).

    At most ``max_files`` attached files are taken (main first); the rest are
    only counted. Attachments are decoded only while their total stays within
    ``max_total_bytes``; the others are kept by name, marked as over the limit.
    Both default to the CONTAINER_MAX_* settings; ``0`` means no limit.
    """
    if max_files is None:
        max_files = containers.CONTAINER_MAX_ATTACHMENTS
    if max_total_bytes is None:
        max_total_bytes = containers.CONTAINER_MAX_TOTAL_BYTES
    xml = _xml_of(data)
    # ISDS writes UTF-8. Decoding it here, and handing the parser text (which
    # it reads as UTF-8 whatever the declaration says), means the check below
    # sees exactly what the parser will: UTF-16 or another encoding cannot
    # hide a DOCTYPE from it.
    try:
        text = xml.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = None
    # NUL is valid UTF-8 but never in XML; UTF-16 and UTF-32 without a byte
    # order mark decode "successfully" with one after every ASCII character.
    if text is None or "\x00" in text:
        raise NotADataBoxMessage(
            "This .zfo file is not a data-box message (its XML is not UTF-8)."
        )
    if "<!DOCTYPE" in text or "<!ENTITY" in text:
        # A data-box message never has one; refused so no entity can be
        # expanded or fetched.
        raise NotADataBoxMessage("This .zfo file is not a data-box message.")
    try:
        root = ET.fromstring(text)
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
    if status and status.isascii() and status.isdigit() and len(status) <= 3:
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
    # The main document first, as data-box clients list them; the limit keeps
    # the first ones, so the main document is always among them.
    files.sort(key=lambda el: not _is_main(el))
    if max_files > 0 and len(files) > max_files:
        message.omitted = len(files) - max_files
        files = files[:max_files]
    taken: set = set()
    counters: dict = {}  # lower-case name -> last number tried for it
    budget = [max_total_bytes if max_total_bytes > 0 else None]
    for position, element in enumerate(files, start=1):
        attachment = _attachment(element, position, budget)
        # Two files of one name would be one name in every citation. Each
        # name's counter carries on from where it stopped, so many files of
        # one name cost linear time, not quadratic.
        name = attachment.name
        key = name.lower()
        if key in taken:
            path = PurePosixPath(attachment.name)
            n = counters.get(key, 1)
            while True:
                n += 1
                suffix = f" ({n}){path.suffix}"
                name = path.stem[: _MAX_NAME - len(suffix)] + suffix
                if name.lower() not in taken:
                    break
            counters[key] = n
        taken.add(name.lower())
        if name != attachment.name:
            attachment = ContainedFile(
                name=name,
                media_type=attachment.media_type,
                data=attachment.data,
                main=attachment.main,
                skipped=attachment.skipped,
            )
        message.attachments.append(attachment)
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


def _short(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 1].rstrip() + "…"


def _context(message: DataBoxMessage) -> str:
    """'Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026'.

    Put before every attachment chunk, so it is kept short whatever the
    envelope holds. The date is the acceptance ("doručeno"), from which
    deadlines run; without one, the delivery to the box ("dodáno").
    """
    env = message.envelope
    kind = "Doručenka" if message.receipt else "Datová zpráva"
    subject = env.get("dmAnnotation") or env.get("dmID") or "bez předmětu"
    parts = [f"{kind}: {_short(subject, 100)}"]
    if env.get("dmSender"):
        parts.append(_short(env["dmSender"], 80))
    accepted = _parse_time(message.accepted)
    delivered = _parse_time(message.delivered)
    if accepted is not None:
        parts.append(f"doručeno {accepted.day}. {accepted.month}. {accepted.year}")
    elif delivered is not None:
        parts.append(f"dodáno {delivered.day}. {delivered.month}. {delivered.year}")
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
    if results or message.omitted:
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
        if message.omitted:
            lines.append(
                f"  … další přílohy: {message.omitted} "
                f"(nepřečteno: {_NOT_READ[TOO_MANY]})"
            )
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
        if moment.tzinfo is not None and _PRAGUE is not None:
            moment = moment.astimezone(_PRAGUE)
    except (ValueError, OverflowError):  # 0001-01-01T00:00+14:00 overflows
        return None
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


def _is_main(element: ET.Element) -> bool:
    return (element.get("dmFileMetaType") or "").strip().lower() == "main"


def _attachment(
    element: ET.Element, position: int, budget: List[Optional[int]]
) -> ContainedFile:
    """One attached file. ``budget[0]`` is how many more decoded bytes may be
    taken (None: no limit); a file that would go past it is not decoded."""
    media_type = (element.get("dmMimeType") or "").strip().lower() or None
    main = _is_main(element)
    name = _file_name(element.get("dmFileDescr"), media_type, position)
    data = b""
    skipped = None
    for child in element:
        local = _local(child.tag)
        if local == "dmEncodedContent":
            raw = re.sub(rb"\s+", b"", (child.text or "").encode("ascii", "ignore"))
            size = len(raw) * 3 // 4 - raw[-2:].count(b"=")
            if budget[0] is not None and size > budget[0]:
                skipped = TOO_LARGE
                continue
            try:
                data = base64.b64decode(raw, validate=True)
            except (binascii.Error, ValueError):
                raise NotADataBoxMessage(
                    f"This .zfo file is damaged: its attachment {name!r} cannot be decoded."
                ) from None
        elif local == "dmXMLContent":
            if not PurePosixPath(name).suffix:
                name += ".xml"
            try:
                data = b"".join(ET.tostring(part, encoding="utf-8") for part in child)
            except RecursionError:
                raise NotADataBoxMessage(
                    f"This .zfo file is damaged: its attachment {name!r} is nested too deeply."
                ) from None
            if budget[0] is not None and len(data) > budget[0]:
                data, skipped = b"", TOO_LARGE
    if budget[0] is not None:
        budget[0] -= len(data)
    return ContainedFile(
        name=name, media_type=media_type, data=data, main=main, skipped=skipped
    )


_MAX_NAME = 200


def _file_name(
    described: Optional[str], media_type: Optional[str], position: int
) -> str:
    """The attached file's name, without any path, and with an extension
    where its type gives one; cut to 200 characters, keeping the extension."""
    name = _clean(described)
    name = PureWindowsPath(PurePosixPath(name).name).name.strip(". ")
    if not name:
        name = f"priloha-{position}"
    if not PurePosixPath(name).suffix and media_type in _EXTENSION_FOR:
        name += _EXTENSION_FOR[media_type]
    if len(name) > _MAX_NAME:
        suffix = PurePosixPath(name).suffix
        if len(suffix) > 20:
            suffix = ""
        name = name[: _MAX_NAME - len(suffix)].rstrip(". ") + suffix
    return name


# --- CMS -----------------------------------------------------------------------
# No real message nests deeper than a dozen elements on the way to its content.
_MAX_DEPTH = 64


def _xml_of(data: bytes) -> bytes:
    """The XML inside a ``.zfo``: the content of its CMS SignedData, or the
    file itself when it is plain XML."""
    head = data.lstrip(b"\xef\xbb\xbf \t\r\n")[:1]
    if head == b"<":
        return data
    if data[:1] != b"\x30":
        raise NotADataBoxMessage("This .zfo file is not a data-box message.")
    try:
        content = _Ber(data).signed_content()
    except (IndexError, ValueError, RecursionError):
        content = None
    if content is None:
        raise NotADataBoxMessage(
            "This .zfo file is not a data-box message, or it is damaged."
        )
    return content


class _Ber:
    """Just enough of a DER/BER reader to reach the signed content.

    Each element is measured once (``_seen``): an indefinite length is found
    by walking the children, and without the memo every ancestor would walk
    the same subtree again. Nesting past :data:`_MAX_DEPTH` is refused.
    """

    def __init__(self, data: bytes):
        self.data = data
        self._seen: dict = {}

    def signed_content(self) -> Optional[bytes]:
        # ContentInfo ::= SEQUENCE { contentType OID, content [0] EXPLICIT ... }
        _tag, start, end, _next = self.element(0, 0)
        content_info = self.children(start, end, 1)
        if len(content_info) < 2 or content_info[0][0] != 0x06:
            return None
        if self.data[content_info[0][1] : content_info[0][2]] != _SIGNED_DATA:
            return None
        if content_info[1][0] != 0xA0:
            return None
        explicit = self.children(content_info[1][1], content_info[1][2], 2)
        if not explicit or explicit[0][0] != 0x30:
            return None
        # SignedData ::= SEQUENCE { version, digestAlgorithms SET, encapContentInfo, ... }
        signed = self.children(explicit[0][1], explicit[0][2], 3)
        if len(signed) < 3 or signed[2][0] != 0x30:
            return None
        # EncapsulatedContentInfo ::= SEQUENCE { eContentType OID, eContent [0] EXPLICIT OCTET STRING }
        encap = self.children(signed[2][1], signed[2][2], 4)
        if len(encap) < 2 or encap[1][0] != 0xA0:
            return None  # detached: the content is not in the file
        inner = self.children(encap[1][1], encap[1][2], 5)
        if not inner:
            return None
        pieces: List[bytes] = []
        self.octets(*inner[0], 6, pieces)
        return b"".join(pieces)

    def octets(self, tag: int, start: int, end: int, depth: int, out: list) -> None:
        """An OCTET STRING's bytes, collected when BER split it into pieces."""
        if tag == 0x04:
            out.append(self.data[start:end])
        elif tag == 0x24:
            for part in self.children(start, end, depth + 1):
                self.octets(*part, depth + 1, out)
        else:
            raise ValueError("not an OCTET STRING")

    def children(self, start: int, end: int, depth: int) -> List[Tuple[int, int, int]]:
        """(tag, value start, value end) of each element between start and end."""
        data = self.data
        found = []
        pos = start
        while pos < end:
            if data[pos] == 0 and data[pos + 1] == 0:  # end of an indefinite length
                break
            tag, value_start, value_end, pos = self.element(pos, depth)
            found.append((tag, value_start, value_end))
        if pos > end:
            raise ValueError("element runs past its parent")
        return found

    def element(self, pos: int, depth: int) -> Tuple[int, int, int, int]:
        """(tag, value start, value end, next element) of the element at ``pos``.

        Only low tag numbers, which is all CMS uses up to the content.
        """
        seen = self._seen.get(pos)
        if seen is not None:
            return seen
        if depth > _MAX_DEPTH:
            raise ValueError("nested deeper than any message")
        data = self.data
        origin = pos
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
                _tag, _s, _e, pos = self.element(pos, depth + 1)
            result = (tag, start, pos, pos + 2)
        else:
            if length & 0x80:
                size = length & 0x7F
                if size == 0 or size > 4:
                    raise ValueError("unsupported length")
                length = int.from_bytes(data[pos : pos + size], "big")
                pos += size
            end = pos + length
            if end > len(data):
                raise ValueError("element runs past the end")
            result = (tag, pos, end, end)
        self._seen[origin] = result
        return result
