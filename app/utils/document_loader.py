# app/utils/document_loader.py

import os
import codecs
import hashlib
import mimetypes
import re
import tempfile
import threading

from concurrent.futures import ThreadPoolExecutor
from typing import Iterator, List, Optional
import chardet

from langchain_core.documents import Document

from app.utils.errors import ReaderMisconfigured, ReaderUnavailable
from app.utils.excel import (
    EXCEL_CONTENT_TYPES,
    EXCEL_EXTENSIONS,
    OTHER_SPREADSHEET_EXTENSIONS,
    ExcelLoader,
    join_sheet_chunk,
)
from app.utils.powerpoint import (
    OTHER_PRESENTATION_EXTENSIONS,
    POWERPOINT_CONTENT_TYPES,
    POWERPOINT_EXTENSIONS,
    PowerPointLoader,
)
from app.utils.odt import ODT_EXTENSIONS, ODT_MEDIA_TYPE, OdtLoader
from app.utils.zfo import ZFO_EXTENSIONS, ZFO_MEDIA_TYPE, ZfoLoader
from app.utils.containers import strip_chunk_context_line
from app.config import (
    known_source_ext,
    CHUNK_OVERLAP,
    logger,
    MISTRAL_API_KEY,
    MISTRAL_OCR_MODEL,
    MISTRAL_SERVER_URL,
    MISTRAL_OCR_EMBEDDED_IMAGES,
    MISTRAL_OCR_IMAGE_MIN_SIZE,
    MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION,
    MISTRAL_OCR_MAX_EXTRACTED_IMAGES,
    MISTRAL_OCR_MAX_EMBEDDED_IMAGES,
    MISTRAL_OCR_IMAGE_CONCURRENCY,
    DOCX_TEXT_USE_PANDOC,
    DOCX_TEXT_TRACK_CHANGES,
    DOCX_TEXT_INCLUDE_HEADERS_FOOTERS,
    DOCX_TEXT_TABLE_STYLE,
    DOCX_TEXT_CLEANUP,
    DOCX_TEXT_STRIP_HEADING_ANCHORS,
    DOCX_TEXT_DROP_TOC,
    EMAIL_INCLUDE_HEADERS,
    IMAGE_OCR_MAX_PAGES,
)
from langchain_community.document_loaders import (
    TextLoader,
    CSVLoader,
    Docx2txtLoader,
    UnstructuredEPubLoader,
    UnstructuredMarkdownLoader,
    UnstructuredXMLLoader,
    UnstructuredRSTLoader,
    UnstructuredRTFLoader,
    UnstructuredEmailLoader,
)


# Standalone raster image formats routed to OCR. SVG is excluded (vector/text,
# not raster-OCR friendly).
_IMAGE_EXTENSIONS = frozenset(
    {"png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "webp"}
)

# Extensions that identify binary file formats handled by dedicated loaders.
# Used to prevent a conflicting multipart Content-Type (e.g. ``text/markdown``)
# from hijacking these files into a text loader. RTF is markup (not plain text),
# so it belongs here too, as do raster image formats.
_BINARY_FILE_EXTENSIONS = (
    frozenset(
        {"pdf", "doc", "docx", "epub", "msg", "eml", "rtf"}
    )
    | _IMAGE_EXTENSIONS
    | ZFO_EXTENSIONS
    | ODT_EXTENSIONS
    | EXCEL_EXTENSIONS
    | POWERPOINT_EXTENSIONS
    | OTHER_PRESENTATION_EXTENSIONS
)

# ASiC signature containers (ZIP). Not read yet: a ZIP needs its own safety
# limits (entry count, compression ratio, never extracting by entry name).
_ASIC_EXTENSIONS = frozenset({"asice", "asics", "sce", "scs"})
_ASIC_CONTENT_TYPES = frozenset(
    {"application/vnd.etsi.asic-e+zip", "application/vnd.etsi.asic-s+zip"}
)

# .msg content types: the registered one, plus the alias some Windows clients
# with Outlook installed report.
_OUTLOOK_MSG_CONTENT_TYPES = frozenset(
    {"application/vnd.ms-outlook", "application/x-msg"}
)

# JSON and JSON Lines / NDJSON, loaded verbatim as text.
_JSON_EXTENSIONS = frozenset({"json", "jsonl", "ndjson"})
_JSON_CONTENT_TYPES = frozenset(
    {
        "application/json",
        "application/jsonl",
        "application/jsonlines",
        "application/x-jsonlines",
        "application/ndjson",
        "application/x-ndjson",
    }
)


_LOGGED_EXTENSIONS = (
    _BINARY_FILE_EXTENSIONS
    | _ASIC_EXTENSIONS
    | OTHER_SPREADSHEET_EXTENSIONS
    | _JSON_EXTENSIONS
    | {"csv", "htm", "html", "md", "ppt", "pptx", "rst", "txt", "xml"}
)


def loggable_type(file_ext: str) -> str:
    """The kind of a file for the log, never a piece of its name.

    What follows the last dot may be a party: "Novak vs.Beta", or "vs.Swift",
    which is an extension of source code too.
    """
    if file_ext in _LOGGED_EXTENSIONS:
        return file_ext
    return "code" if file_ext in known_source_ext else "other"


def detect_file_encoding(filepath: str) -> str:
    """
    Detect the encoding of a file using BOM markers and chardet for broader support.
    Returns the detected encoding or 'utf-8' as default.
    """
    with open(filepath, "rb") as f:
        raw = f.read(4096)  # Read a larger sample for better detection

    # Check for BOM markers first
    if raw.startswith(codecs.BOM_UTF16_LE):
        return "utf-16-le"
    elif raw.startswith(codecs.BOM_UTF16_BE):
        return "utf-16-be"
    elif raw.startswith(codecs.BOM_UTF16):
        return "utf-16"
    elif raw.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"
    elif raw.startswith(codecs.BOM_UTF32_LE):
        return "utf-32-le"
    elif raw.startswith(codecs.BOM_UTF32_BE):
        return "utf-32-be"

    # Use chardet to detect encoding if no BOM is found
    result = chardet.detect(raw)
    encoding = result.get("encoding")
    if encoding:
        return encoding.lower()
    # Default to utf-8 if detection fails
    return "utf-8"


# Byte-order marks, longest first (UTF-32-LE starts with UTF-16-LE's).
_TEXT_BOMS = (
    (codecs.BOM_UTF32_LE, "utf-32"),
    (codecs.BOM_UTF32_BE, "utf-32"),
    (codecs.BOM_UTF8, "utf-8-sig"),
    (codecs.BOM_UTF16_LE, "utf-16"),
    (codecs.BOM_UTF16_BE, "utf-16"),
)
# How much of a file chardet looks at; decoding still covers the whole file.
_DETECT_SAMPLE_BYTES = 1024 * 1024


def decode_text(raw: bytes, source: str = "") -> str:
    """Decode a text file's bytes: by its byte-order mark, else as UTF-8, else
    by chardet's candidates in order of confidence.

    Raises ``RuntimeError("Error loading <source>")``, as langchain's
    ``TextLoader`` does, when no candidate decodes the whole file.
    """
    for bom, encoding in _TEXT_BOMS:
        if raw.startswith(bom):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                break  # bytes that only look like a mark: detect as usual
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        pass
    # detect_all's result is a list of dicts whose keys grew across chardet
    # releases (7.x adds mime_type); only "encoding" is read here.
    for candidate in chardet.detect_all(raw[:_DETECT_SAMPLE_BYTES]):
        encoding = candidate.get("encoding")
        if not encoding:
            continue
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    raise RuntimeError(f"Error loading {source}")


class AutoEncodingTextLoader(TextLoader):
    """``TextLoader`` with ``autodetect_encoding``, detecting by itself.

    langchain_community's helper builds its ``FileEncoding`` from every key
    of chardet's result, so chardet 7 (which adds ``mime_type``) breaks it;
    chardet 7 is also the release that tells Czech Windows-1250 and
    ISO-8859-2 apart, which earlier ones misread.
    """

    def __init__(self, file_path):
        super().__init__(file_path, autodetect_encoding=True)

    def lazy_load(self) -> Iterator[Document]:
        with open(self.file_path, "rb") as f:
            raw = f.read()
        text = decode_text(raw, str(self.file_path))
        yield Document(page_content=text, metadata={"source": str(self.file_path)})


def cleanup_temp_encoding_file(loader) -> None:
    """
    Clean up temporary UTF-8 file if it was created for encoding conversion.

    :param loader: The document loader that may have created a temporary file
    """
    if hasattr(loader, "_temp_filepath") and loader._temp_filepath is not None:
        try:
            os.remove(loader._temp_filepath)
        except Exception as e:
            logger.warning(f"Failed to remove temporary UTF-8 file: {e}")


def _converted_copy(filepath: str):
    """A new UTF-8 copy of ``filepath``, open for writing (kept on close).

    Beside the original when that directory is writable, so a copy of an
    attachment stays in its container's private directory and is never left
    in the shared temp dir; otherwise (a read-only upload mount) in the
    default temp dir, as before.
    """
    options = dict(mode="w", encoding="utf-8", suffix=".csv", delete=False)
    directory = os.path.dirname(filepath)
    if directory and os.path.isdir(directory):
        try:
            return tempfile.NamedTemporaryFile(dir=directory, **options)
        except OSError:
            pass
    return tempfile.NamedTemporaryFile(**options)


def get_loader(
    filename: str,
    file_content_type: str,
    filepath: str,
    raw_text: bool = False,
):
    """Get the appropriate document loader based on file type and/or content type.

    When ``raw_text`` is True, text-formatted files (e.g. Markdown) are loaded
    verbatim with :class:`TextLoader` so their original formatting is
    preserved. This is intended for the ``/text`` endpoint, where the caller
    wants the raw file contents. The embedding path should keep the default
    (``raw_text=False``) so semantic loaders continue to strip formatting for
    better vector search quality.
    """
    file_ext = filename.split(".")[-1].lower()
    content_type = (file_content_type or "").split(";", 1)[0].strip().lower()
    known_type = True

    # File Content Type reference:
    # ref.: https://developer.mozilla.org/en-US/docs/Web/HTTP/Guides/MIME_types/Common_types
    if file_ext in _ASIC_EXTENSIONS or content_type in _ASIC_CONTENT_TYPES:
        raise ValueError(
            "ASiC containers (.asice, .asics, .sce, .scs) are not supported yet. "
            "Please upload the signed document itself."
        )
    if file_ext in ZFO_EXTENSIONS or (
        content_type == ZFO_MEDIA_TYPE and file_ext not in _BINARY_FILE_EXTENSIONS
    ):
        # A Czech data-box message: the envelope, then its attached files, each
        # read by the loader a standalone upload of it would get.
        loader = ZfoLoader(filepath, filename, raw_text=raw_text)
    elif file_ext in ODT_EXTENSIONS or (
        content_type == ODT_MEDIA_TYPE and file_ext not in _BINARY_FILE_EXTENSIONS
    ):
        loader = OdtLoader(filepath, raw_text=raw_text)
    elif file_ext in POWERPOINT_EXTENSIONS | OTHER_PRESENTATION_EXTENSIONS or (
        content_type in POWERPOINT_CONTENT_TYPES
        and file_ext not in _BINARY_FILE_EXTENSIONS
    ):
        loader = PowerPointLoader(filepath, raw_text=raw_text)
    elif file_ext == "pdf" or file_content_type == "application/pdf":
        loader = SafePyPDFLoader(filepath)
    elif file_ext == "csv" or file_content_type == "text/csv":
        # Detect encoding for CSV files
        encoding = detect_file_encoding(filepath)

        if encoding != "utf-8":
            # For non-UTF-8 encodings, convert to UTF-8 using streaming
            # to avoid holding the entire file in memory as a single string
            temp_file = None
            try:
                with _converted_copy(filepath) as temp_file:
                    with open(
                        filepath, "r", encoding=encoding, errors="replace"
                    ) as original_file:
                        while True:
                            chunk = original_file.read(64 * 1024)
                            if not chunk:
                                break
                            temp_file.write(chunk)

                    temp_filepath = temp_file.name

                loader = CSVLoader(temp_filepath)
                loader._temp_filepath = temp_filepath
            except Exception as e:
                if temp_file and os.path.exists(temp_file.name):
                    os.unlink(temp_file.name)
                raise e
        else:
            loader = CSVLoader(filepath)
    elif file_ext == "rst":
        loader = UnstructuredRSTLoader(filepath, mode="elements")
    elif file_ext == "rtf" or file_content_type in ["application/rtf", "text/rtf"]:
        loader = UnstructuredRTFLoader(filepath)
    elif file_ext == "xml" or file_content_type in [
        "application/xml",
        "text/xml",
        "application/xhtml+xml",
    ]:
        loader = UnstructuredXMLLoader(filepath)
    elif file_ext == "md" or (
        file_content_type
        in [
            "text/markdown",
            "text/x-markdown",
            "application/markdown",
            "application/x-markdown",
        ]
        and file_ext not in _BINARY_FILE_EXTENSIONS
        # JSON / JSON Lines must stay verbatim: the markdown loader would
        # reflow the records as prose on the embedding path.
        and file_ext not in _JSON_EXTENSIONS
    ):
        if raw_text:
            loader = AutoEncodingTextLoader(filepath)
        else:
            loader = UnstructuredMarkdownLoader(filepath)
    elif file_ext == "epub" or file_content_type == "application/epub+zip":
        loader = UnstructuredEPubLoader(filepath)
    elif file_ext == "docx" or file_content_type == (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    ):
        # Checked before the legacy-.doc branch so a valid .docx is never
        # rejected just because a client sent the generic application/msword
        # Content-Type. On the /text endpoint (raw_text=True), use pandoc so
        # tracked changes, comments and headers/footers are preserved; the
        # embedding path uses Docx2txtLoader.
        if raw_text and DOCX_TEXT_USE_PANDOC:
            loader = PandocDocxLoader(filepath)
        else:
            loader = Docx2txtLoader(filepath)
    elif file_ext == "doc" or file_content_type == "application/msword":
        # Legacy binary .doc (OLE2) is not supported: Docx2txtLoader only reads
        # OOXML .docx and pandoc can't read .doc either, so it could never load.
        # Reject clearly instead of failing later with a confusing error.
        raise ValueError(
            "Legacy .doc files are not supported. Please convert the document to .docx."
        )
    elif file_ext == "eml" or content_type == "message/rfc822":
        loader = EmailLoader(filepath)
    elif file_ext == "msg" or content_type in _OUTLOOK_MSG_CONTENT_TYPES:
        loader = OutlookMsgLoader(filepath)
    elif file_ext in _IMAGE_EXTENSIONS or file_content_type in [
        "image/png",
        "image/jpeg",
        "image/gif",
        "image/bmp",
        "image/tiff",
        "image/webp",
    ]:
        # Standalone images (scanned exhibits, screenshots) run through OCR.
        loader = ImageOCRLoader(filepath)
    elif (
        file_ext in EXCEL_EXTENSIONS | OTHER_SPREADSHEET_EXTENSIONS
        or content_type in EXCEL_CONTENT_TYPES
    ):
        loader = ExcelLoader(filepath, raw_text=raw_text)
    elif file_ext in _JSON_EXTENSIONS or content_type in _JSON_CONTENT_TYPES:
        loader = AutoEncodingTextLoader(filepath)
    elif file_ext in known_source_ext or (
        file_content_type and file_content_type.find("text/") >= 0
    ):
        loader = AutoEncodingTextLoader(filepath)
    else:
        loader = AutoEncodingTextLoader(filepath)
        known_type = False

    return loader, known_type, file_ext


def clean_text(text: str) -> str:
    """
    Clean up text from PDF lopader

    :param text: The original text
    :return: Cleaned text
    """
    text = remove_null(text)
    text = remove_non_utf8(text)
    return text


def remove_null(text: str) -> str:
    """
    Remove NUL (0x00) characters from a string.

    :param text: The original text with potential NUL characters.
    :return: Cleaned text without NUL characters.
    """
    return text.replace("\x00", "")


def remove_non_utf8(text: str) -> str:
    """
    Remove invalid UTF-8 characters from a string, such as surrogate characters

    :param text: The original text with potential invalid utf-8 characters
    :return: Cleaned text without invalid utf-8 characters.
    """
    try:
        return text.encode("utf-8", "ignore").decode("utf-8")
    except UnicodeError:
        return text


def process_documents(documents: List[Document]) -> str:
    processed_text = ""
    last_page: Optional[int] = None
    last_part = None
    doc_basename = ""

    for doc in documents:
        if "source" in doc.metadata:
            doc_basename = doc.metadata["source"].split("/")[-1]
            break

    processed_text += f"{doc_basename}\n"

    for doc in documents:
        current_page = doc.metadata.get("page")
        # Stored chunks number pages from 0 (see _prepare_documents_sync);
        # the header shows them from 1, as a reader counts.
        if (
            isinstance(current_page, int)
            and not isinstance(current_page, bool)
            and current_page != last_page
        ):
            processed_text += f"\n# PAGE {current_page + 1}\n\n"
            last_page = current_page

        # The line /embed puts before a container attachment's chunks is for
        # search; the full text reads without it (and its overlap then matches).
        new_content = strip_chunk_context_line(doc.page_content, doc.metadata)
        # A container's parts (its envelope, each attachment) start on their own.
        part = (doc.metadata.get("part"), doc.metadata.get("attachment"))
        if last_part is not None and part != last_part:
            processed_text = processed_text.rstrip("\n") + "\n\n"
        last_part = part
        if "sheet" in doc.metadata or "slide" in doc.metadata:
            # Rows never overlap, and equal ones must not be taken for one.
            processed_text = join_sheet_chunk(processed_text, new_content, doc.metadata)
            continue
        if processed_text.endswith(new_content[:CHUNK_OVERLAP]):
            processed_text += new_content[CHUNK_OVERLAP:]
        else:
            processed_text += new_content

    return processed_text.strip()


def _mistral_ocr_client():
    """Import mistralai, validate the API key, and return a configured client.

    Raised before any file encoding so OCR work is skipped when it can't run,
    and so a multi-page image builds the client only once.
    """
    # Lazy import to avoid hard dependency at import time
    try:
        from mistralai.client import Mistral
    except Exception as e:
        raise ReaderMisconfigured(
            "mistralai package is required for OCR. Please install 'mistralai>=2.0.0' and set MISTRAL_API_KEY."
        ) from e

    if not MISTRAL_API_KEY:
        raise ReaderMisconfigured(
            "MISTRAL_API_KEY is not set. Please configure it in environment variables."
        )

    # Only pass server_url when configured so the SDK keeps its own default.
    # Regional endpoints (e.g. api.eu.mistral.ai) lack the Files API; OCR here
    # sends documents inline as base64, so it works against them unchanged.
    if MISTRAL_SERVER_URL:
        return Mistral(api_key=MISTRAL_API_KEY, server_url=MISTRAL_SERVER_URL)
    return Mistral(api_key=MISTRAL_API_KEY)


def _field(obj, name: str):
    """Read ``name`` from an SDK model or a dict-like response object."""
    return obj.get(name) if isinstance(obj, dict) else getattr(obj, name, None)


def _ocr_retries():
    """Retry policy for every OCR call.

    The SDK retries HTTP 429/500/502/503/504 (its per-operation default for
    ``ocr.process``) and connection errors, with exponential backoff that honors
    a ``Retry-After`` header.
    """
    from mistralai.client import utils

    return utils.RetryConfig(
        "backoff",
        utils.BackoffStrategy(
            initial_interval=500, max_interval=10_000, exponent=1.5, max_elapsed_time=60_000
        ),
        retry_connection_errors=True,
    )


# HTTP statuses that say the OCR service, not the file, is the problem.
_OCR_OUTAGE_STATUSES = frozenset({408, 425, 429})
# HTTP statuses that say this service's OCR key is wrong (invalid, revoked,
# not allowed): a setting to fix, not something a retry mends.
_OCR_REFUSED_STATUSES = frozenset({401, 403})


def _ocr_outage(exc: BaseException) -> Optional[str]:
    """Why an OCR call failed, when it is the service's fault and not the file's.

    Returns None for anything else (a 400 for a damaged or encrypted file, a
    bug), which keeps propagating as it is.
    """
    import httpx

    status_code = getattr(exc, "status_code", None)
    if isinstance(status_code, int) and (
        status_code in _OCR_OUTAGE_STATUSES or status_code >= 500
    ):
        return f"answered HTTP {status_code}"
    if isinstance(exc, httpx.TimeoutException):
        return "timed out"
    if isinstance(exc, (httpx.NetworkError, httpx.RemoteProtocolError)):
        return "could not be reached"
    if isinstance(exc, httpx.ProxyError):
        # A proxy failing the connection (e.g. 503 on CONNECT) is usually
        # passing; a 503 lets the caller retry.
        return "could not be reached through the proxy"
    if type(exc).__name__ == "NoResponseError":  # mistralai: no response at all
        return "sent no response"
    return None


def _ocr_misconfiguration(exc: BaseException) -> Optional[str]:
    """Why an OCR call failed, when this service's settings are at fault: the
    key refused, a proxy or URL that cannot work. None for anything else."""
    import httpx

    status_code = getattr(exc, "status_code", None)
    if isinstance(status_code, int):
        if status_code in _OCR_REFUSED_STATUSES:
            return f"Mistral OCR refused the API key (HTTP {status_code}); check MISTRAL_API_KEY"
        if status_code in (404, 405):
            return f"Mistral OCR was not found (HTTP {status_code}); check MISTRAL_SERVER_URL"
        if status_code == 407:
            return "the proxy in front of Mistral OCR requires authentication (HTTP 407)"
        if status_code < 400:
            # A success status without an OCR response: a captive portal or a
            # wrong MISTRAL_SERVER_URL answering instead of Mistral.
            return (
                f"Mistral OCR answered something that is not an OCR response "
                f"(HTTP {status_code}); check MISTRAL_SERVER_URL and any proxy"
            )
    if isinstance(
        exc,
        (
            httpx.UnsupportedProtocol,
            httpx.LocalProtocolError,
            httpx.TooManyRedirects,
            httpx.DecodingError,
            httpx.InvalidURL,
        ),
    ):
        return f"Mistral OCR cannot be called with these settings ({type(exc).__name__}); check MISTRAL_SERVER_URL and any proxy"
    return None


def _ocr_pages(client, document_payload: dict, include_image_base64: bool = False, **request_kwargs) -> list:
    """Run one Mistral OCR request and return the raw response pages (possibly empty).

    Transient failures are retried (see :func:`_ocr_retries`). When they
    persist, or the service cannot be reached, :class:`ReaderUnavailable` is
    raised so the routes answer 503. Other errors propagate unlogged, as each
    caller decides how severe a failure is.
    """
    try:
        ocr_response = client.ocr.process(
            model=MISTRAL_OCR_MODEL,
            document=document_payload,
            include_image_base64=include_image_base64,
            include_blocks=False,  # paragraph bounding boxes are unused; keep responses small
            retries=_ocr_retries(),
            **request_kwargs,
        )
    except Exception as e:
        cause = _ocr_outage(e)
        if cause is not None:
            raise ReaderUnavailable(f"Mistral OCR {cause}") from e
        fault = _ocr_misconfiguration(e)
        if fault is not None:
            raise ReaderMisconfigured(fault) from e
        raise
    pages = _field(ocr_response, "pages")
    return list(pages) if pages else []


def _page_markdowns(pages: list) -> List[str]:
    """Markdown of each response page ("" when a page has none)."""
    return [_field(page, "markdown") or "" for page in pages]


# Markdown image syntax (``![alt](target)``) — what OCR leaves for pictures and
# tables it did not transcribe.
_MARKDOWN_IMAGE_RE = re.compile(r"!\[[^\]]*\]\([^)]*\)")


def _image_data_uri(image_id: str, image_base64: str) -> str:
    """Return ``image_base64`` as a data URI, deriving the mime from the image id if bare."""
    if image_base64.startswith("data:"):
        return image_base64
    mime = mimetypes.guess_type(image_id)[0]
    if not mime or not mime.startswith("image/"):
        mime = "image/jpeg"
    return f"data:{mime};base64,{image_base64}"


# Bounds embedded-image OCR calls in flight across all documents and requests.
_IMAGE_OCR_SLOTS = threading.BoundedSemaphore(MISTRAL_OCR_IMAGE_CONCURRENCY)


def _ocr_embedded_image(client, image_id: str, image_base64: str, source: str) -> str:
    """OCR one embedded image and return its text, or "" if there is none or the call fails.

    A failure only costs this image's text (its placeholder is kept), never the document.
    """
    data_uri = _image_data_uri(image_id, image_base64)
    try:
        with _IMAGE_OCR_SLOTS:
            pages = _ocr_pages(client, {"type": "image_url", "image_url": data_uri})
    except Exception as e:
        logger.warning(
            "OCR of embedded image %s in %s failed; keeping placeholder: %s",
            image_id,
            source,
            e,
        )
        return ""

    text = "\n\n".join(
        _MARKDOWN_IMAGE_RE.sub("", md).strip() for md in _page_markdowns(pages)
    )
    return text.strip()


# What may precede a placeholder that still stands alone on its line: indentation
# and one markdown block marker (heading, bullet, quote or ordered-list number).
_BLOCK_MARKER_PREFIX_RE = re.compile(r"[ \t]*(?:(?:#{1,6}|[-*+>]|\d+[.)])[ \t]+)?")


def _replace_line(markdown: str, line_start: int, line_end: int, text: str) -> str:
    """Replace a whole line with ``text`` as its own paragraph (or drop it if ``text`` is empty).

    Adjacent newlines are folded into one blank line of separation; the rest of
    the page is untouched.
    """
    while line_start > 0 and markdown[line_start - 1] == "\n":
        line_start -= 1
    while line_end < len(markdown) and markdown[line_end] == "\n":
        line_end += 1
    parts = (markdown[:line_start], text, markdown[line_end:])
    return "\n\n".join(part for part in parts if part)


def _replace_placeholder(markdown: str, image_id: str, text: str) -> str:
    """Swap the image's placeholder (``![alt](id)``) for ``text``; append it if there is none.

    A placeholder alone on its line (optionally behind a markdown block marker
    such as ``#``, ``-``, ``>`` or ``1.``) becomes its own paragraph, dropping
    the marker. Elsewhere (a table cell or a sentence) the text goes inline with
    its newlines collapsed, and ``|`` escaped inside a table row. The text goes
    at the first occurrence only; repeated placeholders of the same image are removed.
    """
    pattern = re.compile(rf"!\[[^\]]*\]\({re.escape(image_id)}\)")
    matches = list(pattern.finditer(markdown))
    if not matches:
        return f"{markdown.rstrip()}\n\n{text}" if markdown.strip() else text

    inline_text = re.sub(r"\s*\n\s*", " ", text)
    for index in reversed(range(len(matches))):  # later first, so earlier offsets stay valid
        start, end = matches[index].span()
        line_start = markdown.rfind("\n", 0, start) + 1
        line_end = markdown.find("\n", end)
        line_end = len(markdown) if line_end == -1 else line_end
        keep_text = index == 0
        if _BLOCK_MARKER_PREFIX_RE.fullmatch(markdown[line_start:start]) and not markdown[end:line_end].strip():
            markdown = _replace_line(markdown, line_start, line_end, text if keep_text else "")
            continue
        replacement = ""
        if keep_text:
            is_table_row = markdown[line_start:line_end].lstrip().startswith("|")
            replacement = inline_text.replace("|", "\\|") if is_table_row else inline_text
        elif markdown[start - 1 : start] in (" ", "\t") and markdown[end : end + 1] in (" ", "\t"):
            end += 1  # don't leave a double space where the placeholder was
        markdown = markdown[:start] + replacement + markdown[end:]
    return markdown


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _page_fraction(image, page):
    """``(fraction, fits)``: the share of ``page`` that ``image`` covers, and whether its box lies on the page.

    The bounding box and the page dimensions are both taken to be in the pixel
    space of the rendered page (UNVERIFIED against the live API). ``fraction`` is
    None when it can't be computed (missing coordinates or dimensions). ``fits``
    is False when the box extends beyond the page (with 1% tolerance), which
    suggests the two are in different units.
    """
    dimensions = _field(page, "dimensions")
    page_width, page_height = _field(dimensions, "width"), _field(dimensions, "height")
    corners = [
        _field(image, name)
        for name in ("top_left_x", "top_left_y", "bottom_right_x", "bottom_right_y")
    ]
    if not all(_is_number(v) for v in [page_width, page_height, *corners]):
        return None, True
    left, top, right, bottom = corners
    if page_width <= 0 or page_height <= 0 or right <= left or bottom <= top:
        return None, True
    if right > page_width * 1.01 or bottom > page_height * 1.01:
        return None, False
    return (right - left) * (bottom - top) / (page_width * page_height), True


def _drop_small_images(found: list, source: str) -> list:
    """Drop images covering less than MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION of their page.

    ``found`` holds ``(page position, page, image, image id, image base64)``.
    Images whose box doesn't fit their page are kept: the filter can't be trusted
    for them.
    """
    if MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION <= 0:
        return found
    kept = []
    units_warned = False
    for entry in found:
        position, page, image, image_id, _ = entry
        fraction, fits = _page_fraction(image, page)
        if not fits and not units_warned:
            units_warned = True
            logger.warning(
                "Embedded image %s in %s has a bounding box outside its page; "
                "page coordinates may be in other units, so such images are not filtered by size",
                image_id,
                source,
            )
        if fraction is not None and fraction < MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION:
            logger.debug(
                "Skipping embedded image %s on page %d of %s: covers %.1f%% of the page",
                image_id,
                position + 1,
                source,
                fraction * 100,
            )
            continue
        kept.append(entry)
    return kept


def _collect_embedded_images(pages: list, source: str) -> list:
    """Embedded images worth OCR'ing as ``(page position, image id, image base64)``.

    Mistral is asked for one image more than MISTRAL_OCR_MAX_EXTRACTED_IMAGES, so
    receiving more than that means the document has images beyond it; those are
    dropped with a warning. Images too small relative to their page are skipped.
    """
    found = []  # (page position, page, image, image id, image base64)
    for position, page in enumerate(pages):
        for image in _field(page, "images") or []:
            image_id = _field(image, "id")
            image_base64 = _field(image, "image_base64")
            if isinstance(image_id, str) and isinstance(image_base64, str) and image_base64:
                found.append((position, page, image, image_id, image_base64))

    if len(found) > MISTRAL_OCR_MAX_EXTRACTED_IMAGES:
        logger.warning(
            "%s has more than MISTRAL_OCR_MAX_EXTRACTED_IMAGES=%d embedded images; later images were not extracted",
            source,
            MISTRAL_OCR_MAX_EXTRACTED_IMAGES,
        )
        found = found[:MISTRAL_OCR_MAX_EXTRACTED_IMAGES]
    return [
        (position, image_id, image_base64)
        for position, _, _, image_id, image_base64 in _drop_small_images(found, source)
    ]


def _inline_embedded_images(client, pages: list, markdowns: List[str], source: str) -> List[str]:
    """Return per-page markdown with embedded images' OCR text in place of their placeholders.

    Image ids repeat across pages (``img-0.jpeg`` on each), so images are matched
    to their own page. Identical images (a logo on every page) are OCR'd once and
    their text reused; at most MISTRAL_OCR_MAX_EMBEDDED_IMAGES distinct images are
    OCR'd, in page order. Images are OCR'd concurrently but applied in page order,
    so the result doesn't depend on which call finishes first.
    """
    placements = {}  # (page position, image id) -> content digest
    distinct = {}  # content digest -> (image id, image base64) of its first occurrence
    for position, image_id, image_base64 in _collect_embedded_images(pages, source):
        digest = hashlib.sha256(image_base64.encode()).hexdigest()
        distinct.setdefault(digest, (image_id, image_base64))
        placements.setdefault((position, image_id), digest)

    if len(distinct) > MISTRAL_OCR_MAX_EMBEDDED_IMAGES:
        logger.warning(
            "%s has more than MISTRAL_OCR_MAX_EMBEDDED_IMAGES=%d distinct embedded images; the rest keep their placeholders",
            source,
            MISTRAL_OCR_MAX_EMBEDDED_IMAGES,
        )
        distinct = dict(list(distinct.items())[:MISTRAL_OCR_MAX_EMBEDDED_IMAGES])
    if not distinct:
        return markdowns

    with ThreadPoolExecutor(max_workers=MISTRAL_OCR_IMAGE_CONCURRENCY) as executor:
        results = executor.map(
            lambda image: _ocr_embedded_image(client, image[0], image[1], source),
            distinct.values(),
        )
        texts = dict(zip(distinct, results))

    result = list(markdowns)
    for (position, image_id), digest in placements.items():
        if texts.get(digest):  # absent when the image was over the OCR cap
            result[position] = _replace_placeholder(result[position], image_id, texts[digest])
    return result


def _ocr_document(
    client,
    document_payload: dict,
    source: str,
    start_page: int = 1,
    embedded_images: bool = False,
) -> List[Document]:
    """Run one Mistral OCR request and map its pages to Documents.

    Pages are numbered sequentially (1-based) from ``start_page`` in response
    order, so callers don't depend on the provider's own (0-based) page index.
    Returns a single empty placeholder when the response has no pages.

    With ``embedded_images``, the images Mistral extracts from the document are
    OCR'd separately and their text is inlined where the page markdown only has
    an image placeholder.
    """
    request_kwargs = {}
    if embedded_images:
        request_kwargs = {
            "include_image_base64": True,
            "image_min_size": MISTRAL_OCR_IMAGE_MIN_SIZE,
            # One more than the cap, so exceeding it is detectable.
            "image_limit": MISTRAL_OCR_MAX_EXTRACTED_IMAGES + 1,
        }

    try:
        pages = _ocr_pages(client, document_payload, **request_kwargs)
    except Exception as e:
        logger.error(f"Mistral OCR API call failed: {e}")
        raise
    if not pages:
        # Return an empty single document to avoid downstream crashes
        return [Document(page_content="", metadata={"source": source, "page": start_page})]

    markdowns = _page_markdowns(pages)
    if embedded_images:
        markdowns = _inline_embedded_images(client, pages, markdowns, source)

    return [
        Document(
            page_content=markdown,
            metadata={"source": source, "page": start_page + offset},
        )
        for offset, markdown in enumerate(markdowns)
    ]


class SafePyPDFLoader:
    """
    Replacement for previous PyPDF-based loader that now uses Mistral OCR API.
    Keeps the class name for compatibility with existing imports/tests.

    It returns one Document per page with metadata similar to PyPDFLoader:
    - metadata.source: original filepath
    - metadata.page: 1-based page index

    Mistral OCR leaves only a placeholder for a raster image embedded in a page
    (e.g. a photo of a document). With ``MISTRAL_OCR_EMBEDDED_IMAGES`` enabled,
    those images are OCR'd separately and their text replaces the placeholder.
    """

    def __init__(self, filepath: str):
        self.filepath = filepath
        self._temp_filepath = None  # For compatibility with cleanup function

    def _encode_pdf_b64(self) -> str:
        import base64

        with open(self.filepath, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")

    def load(self) -> List[Document]:
        client = _mistral_ocr_client()  # validates the key before encoding the file
        payload = {
            "type": "document_url",
            "document_url": f"data:application/pdf;base64,{self._encode_pdf_b64()}",
        }
        return _ocr_document(
            client, payload, self.filepath, embedded_images=MISTRAL_OCR_EMBEDDED_IMAGES
        )

    def lazy_load(self) -> Iterator[Document]:
        """Yield OCR-extracted pages one at a time.

        Mistral OCR returns the whole document in a single response, so true
        streaming isn't possible; this simply yields from :meth:`load`. It
        exists to satisfy the loader interface used by the document routes,
        which call ``lazy_load()``.
        """
        yield from self.load()


class ImageOCRLoader:
    """OCR a standalone image file via Mistral OCR.

    For images uploaded directly (scanned exhibits, screenshots, photos of
    documents) — not for images embedded inside PDFs. Single-frame PNG/JPEG are
    sent as-is; other formats and modes are normalized to PNG via Pillow, and
    multi-frame images (e.g. TIFF productions, animated GIF) yield one Document
    per frame, capped at ``IMAGE_OCR_MAX_PAGES``.
    """

    def __init__(self, filepath: str):
        self.filepath = filepath
        self._temp_filepath = None  # For compatibility with cleanup function

    def _iter_image_payloads(self) -> Iterator[tuple]:
        """Yield ``(mime, base64)`` for each frame to OCR.

        A single-frame PNG/JPEG is passed through unmodified (no decode/re-encode);
        everything else (multi-frame TIFF/GIF, palette/CMYK/RGBA modes) is
        normalized to PNG via Pillow.
        """
        import base64
        import io
        from PIL import Image, ImageSequence

        with Image.open(self.filepath) as img:
            fmt = (img.format or "").upper()
            # Only pass through when the bytes are already in a mode OCR reads
            # reliably; CMYK/palette/16-bit/RGBA etc. still go through Pillow's
            # RGB normalization below.
            if (
                getattr(img, "n_frames", 1) == 1
                and fmt in ("PNG", "JPEG")
                and img.mode in ("RGB", "L")
            ):
                with open(self.filepath, "rb") as f:
                    raw = f.read()
                mime = "image/png" if fmt == "PNG" else "image/jpeg"
                yield mime, base64.b64encode(raw).decode("utf-8")
                return

            for frame in ImageSequence.Iterator(img):
                # PNG supports RGB/L directly; convert other modes (P, RGBA,
                # CMYK, ...) to RGB so the encode never fails.
                normalized = frame if frame.mode in ("RGB", "L") else frame.convert("RGB")
                buf = io.BytesIO()
                normalized.save(buf, format="PNG")
                yield "image/png", base64.b64encode(buf.getvalue()).decode("utf-8")

    def load(self) -> List[Document]:
        client = _mistral_ocr_client()  # validates the key before decoding the image

        documents: List[Document] = []
        for mime, b64 in self._iter_image_payloads():
            # IMAGE_OCR_MAX_PAGES <= 0 means "no cap" rather than "process nothing".
            if 0 < IMAGE_OCR_MAX_PAGES <= len(documents):
                logger.warning(
                    "Image %s exceeds IMAGE_OCR_MAX_PAGES=%d; remaining frames skipped",
                    self.filepath,
                    IMAGE_OCR_MAX_PAGES,
                )
                break
            payload = {"type": "image_url", "image_url": f"data:{mime};base64,{b64}"}
            documents.extend(
                _ocr_document(client, payload, self.filepath, start_page=len(documents) + 1)
            )

        if not documents:
            # Preserve the always-at-least-one-Document invariant.
            return [Document(page_content="", metadata={"source": self.filepath, "page": 1})]
        return documents

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()


def _decode_mime_words(value: Optional[str]) -> Optional[str]:
    """Decode RFC 2047 encoded-word header values (e.g. ``=?utf-8?q?...?=``).

    Outlook ``.msg`` transport headers store non-ASCII values (subjects, display
    names) as encoded-words. Unlike the ``.eml`` path — where
    ``email.policy.default`` decodes headers for us — python-oxmsg hands back the
    raw header string, so a Czech subject would otherwise be prepended verbatim
    as ``=?utf-8?q?Va=C5=A1e...?=``. Returns the input unchanged when it holds no
    encoded-words or can't be decoded.
    """
    if not value:
        return value
    try:
        from email.header import decode_header, make_header

        return str(make_header(decode_header(value)))
    except Exception:  # pragma: no cover - defensive: never block extraction
        return value


def _format_email_headers(headers: dict) -> str:
    """Build a header block from available email header values.

    Renders ``Label: value`` lines for the standard headers, skipping any that
    are missing/empty. Returns an empty string when no headers are present.
    """
    lines = []
    for label in ("From", "To", "Cc", "Subject", "Date"):
        value = headers.get(label)
        if value:
            lines.append(f"{label}: {value}")
    return "\n".join(lines)


def _combine_headers_and_body(header_block: str, body: str) -> str:
    """Join a header block and body with a blank line, tolerating empty sides."""
    if header_block and body:
        return f"{header_block}\n\n{body}"
    return header_block or body


# ---------------------------------------------------------------------------
# pandoc Markdown compaction (.docx via the /text endpoint)
# ---------------------------------------------------------------------------

# A pipe-table row: pandoc writes every cell between unescaped "|" delimiters,
# escaping any literal pipe in the content as "\|".
_PIPE_ROW_RE = re.compile(r"^\s*\|.*\|\s*$")
_PIPE_SPLIT_RE = re.compile(r"(?<!\\)\|")
_SEPARATOR_CELL_RE = re.compile(r"^:?-+:?$")

# Tracked-change spans with no text: Word records the deletion of a space or of a
# formatting-only run, and pandoc renders it as ~70 bytes of author/date metadata
# around nothing. Two such spans in a row are merged by pandoc into one holding a
# single space, so whitespace-only content counts as empty too. Spans that carry
# text are left untouched, metadata included.
_EMPTY_CHANGE_SPAN_RE = re.compile(
    r"\[[ \t]*\]\{\.(?:insertion|deletion)\b[^}]*\}[ \t]*"
)

_BLANK_RUN_RE = re.compile(r"\n{3,}")

# A line of a Word-generated table of contents: nothing but links to "_Toc"
# bookmarks, plus the numbering, dot leaders and page numbers around them. Word
# reuses the same bookmarks for in-body cross-references ("as set out in [Section
# 3.2](#_Toc123) below, ..."), so matching the link alone would delete real
# clauses; a line with prose left over after the links is never a TOC entry.
_TOC_ENTRY_LINE_RE = re.compile(
    r"^[\s\d.\-–—]*(?:\[[^\]]*\]\(#_Toc\d+\)[\s\d.\-–—]*)+$"
)

# Invisible characters Word sprinkles through documents. They inflate token counts
# and break substring search ("§ 52" typed with a NBSP never matches "§ 52").
_INVISIBLE_TRANSLATION = {
    0x00A0: " ",  # no-break space
    0x2007: " ",  # figure space
    0x202F: " ",  # narrow no-break space
    0x00AD: None,  # soft hyphen
    0x200B: None,  # zero-width space
    0x200C: None,  # zero-width non-joiner
    0x200D: None,  # zero-width joiner
    0xFEFF: None,  # zero-width no-break space / BOM
}


def _pandoc_markdown_format(
    table_style: str = DOCX_TEXT_TABLE_STYLE,
    strip_heading_anchors: bool = DOCX_TEXT_STRIP_HEADING_ANCHORS,
) -> str:
    """Build the pandoc Markdown writer spec for .docx extraction.

    With grid/multiline/simple tables disabled pandoc writes pipe tables and falls
    back to an HTML ``<table>`` only for cells holding block content, so no cell is
    ever padded to the width of the longest line in its column.
    """
    fmt = "markdown"
    if table_style != "grid":
        fmt += "-grid_tables-multiline_tables-simple_tables"
    if strip_heading_anchors:
        fmt += "-header_attributes"
    return fmt


def _split_pipe_row(line: str) -> List[str]:
    """Split a pipe-table row into its stripped cells (outer delimiters dropped)."""
    return [cell.strip() for cell in _PIPE_SPLIT_RE.split(line.strip())[1:-1]]


def _compact_separator_cell(cell: str) -> str:
    """Shrink a separator cell to three dashes, keeping its alignment colons."""
    left = cell.startswith(":")
    right = cell.endswith(":")
    return f"{':' if left else ''}---{':' if right else ''}"


def _looks_like_rule_row(row: List[str]) -> bool:
    """True for a "|---|---|" row. ``any(row)``: a row of empty cells is a spacer."""
    return any(row) and all(_SEPARATOR_CELL_RE.match(cell) for cell in row if cell)


def _drop_empty_columns_from_table(rows: List[List[str]]) -> Optional[List[str]]:
    """Rebuild a pipe table without the columns that are empty in every row.

    Returns ``None`` when nothing can be dropped, so the caller keeps the original
    lines byte-for-byte.
    """
    width = max(len(row) for row in rows)
    padded = [row + [""] * (width - len(row)) for row in rows]

    # pandoc writes exactly one rule row, directly under the header. Any later row
    # of dashes is a cell whose content happens to be dashes, and stays verbatim.
    rule_index = 1 if len(padded) > 1 and _looks_like_rule_row(padded[1]) else None

    body = [row for i, row in enumerate(padded) if i != rule_index]
    kept = [i for i in range(width) if any(row[i] for row in body)]
    if len(kept) == width or not kept:
        return None

    compacted = []
    for index, row in enumerate(padded):
        cells = [row[i] for i in kept]
        if index == rule_index:
            cells = [_compact_separator_cell(cell or "---") for cell in cells]
        compacted.append("| " + " | ".join(cells) + " |")
    return compacted


def _drop_empty_table_columns(text: str) -> str:
    """Remove table columns that hold no content in any row.

    Bilingual contracts routinely carry spare columns (numbering gutters Word never
    filled), which survive extraction as "| | |" on every row. Only pipe tables are
    rewritten; the HTML fallback pandoc emits for block-content cells, and anything
    inside a fenced code block, are left alone.
    """
    out: List[str] = []
    block: List[str] = []
    in_fence = False

    def flush() -> None:
        if not block:
            return
        if len(block) > 1:
            compacted = _drop_empty_columns_from_table(
                [_split_pipe_row(line) for line in block]
            )
            out.extend(compacted if compacted is not None else block)
        else:
            out.extend(block)
        block.clear()

    for line in text.split("\n"):
        # An unterminated fence leaves every later table unpruned rather than
        # rewritten: the fail-safe direction, since nothing is altered.
        if line.lstrip().startswith(("```", "~~~")):
            flush()
            in_fence = not in_fence
            out.append(line)
        elif not in_fence and _PIPE_ROW_RE.match(line):
            block.append(line)
        else:
            flush()
            out.append(line)
    flush()
    return "\n".join(out)


def _normalize_invisible_characters(text: str) -> str:
    return text.translate(_INVISIBLE_TRANSLATION)


def _strip_empty_change_spans(text: str) -> str:
    """Remove tracked-change spans that carry no text.

    The span takes its own trailing whitespace with it, and leaves a single space
    behind only where it was glued to the preceding word — where a space or a line
    break already separates, nothing is added. Whitespace elsewhere on the line is
    never touched, so double spaces in prose, indentation and the contents of code
    spans survive exactly as pandoc wrote them.
    """

    def replace(match: "re.Match[str]") -> str:
        start = match.start()
        if start == 0 or text[start - 1] in " \t\n":
            return ""
        return " "

    return _EMPTY_CHANGE_SPAN_RE.sub(replace, text)


def _drop_toc_entries(text: str) -> str:
    """Drop the lines of a Word-generated table of contents.

    Only lines that consist entirely of "_Toc" bookmark links (with their
    numbering and page numbers) are dropped: a sentence that merely cross-refers
    to a heading is body text and stays.
    """
    return "\n".join(
        line for line in text.split("\n") if not _TOC_ENTRY_LINE_RE.match(line)
    )


def _clean_pandoc_markdown(text: str, drop_toc: bool = DOCX_TEXT_DROP_TOC) -> str:
    """Strip extraction noise that carries no document content.

    Drops all-empty table columns, empty tracked-change spans, invisible characters
    and runs of blank lines (Word spacer paragraphs). Content, tracked changes that
    carry text, and comments are preserved.
    """
    # Order matters: a cell holding nothing but a zero-width space or a change
    # span's metadata is an empty cell, and both have to be gone before the column
    # pass decides which columns are empty.
    text = _normalize_invisible_characters(text)
    text = _strip_empty_change_spans(text)
    text = _drop_empty_table_columns(text)
    if drop_toc:
        text = _drop_toc_entries(text)
    text = "\n".join(line.rstrip() for line in text.split("\n"))
    return _BLANK_RUN_RE.sub("\n\n", text).strip("\n")


# A header/footer holding nothing but a page number ("4", "Page 4 of 10",
# "Strana 4/10"). It survives extraction as a "[Footer] 4" line that says nothing
# about the document, so it is skipped.
# Only the decoration a page number is actually written with. Deliberately excludes
# "§" and brackets, so a running header of "§ 3" or "(5)" — an article indicator, not
# a page number — survives.
_PAGE_DECORATION = r"[\s.\-–—_]*"
_PAGE_NUMBER_ONLY_RE = re.compile(
    r"^" + _PAGE_DECORATION + r"(?:"
    # "Page 4", "Strana 4/10" — the word makes the intent explicit.
    r"(?:page|pg\.?|strana|str\.?|seite|s\.)\s*\d{1,4}(?:\s*(?:/|of|z|von|aus)\s*\d{1,4})?"
    # A bare "4" or "- 12 -". Capped at three digits so a numeric matter number
    # in a footer is not mistaken for a page number.
    r"|\d{1,3}(?:\s*(?:/|of|z|von|aus)\s*\d{1,3})?)" + _PAGE_DECORATION + r"$",
    re.IGNORECASE,
)


def _is_page_number_only(text: str) -> bool:
    """True for header/footer text that is just a page number."""
    return bool(_PAGE_NUMBER_ONLY_RE.match(text))


def _extract_docx_headers_footers(filepath: str) -> str:
    """Extract distinct header/footer text from a .docx via python-docx.

    pandoc drops .docx headers/footers, but in legal documents they carry
    significant content (matter numbers, "PRIVILEGED & CONFIDENTIAL", "DRAFT").
    Returns a block of ``[Header] ...`` / ``[Footer] ...`` lines, deduplicated
    across sections and first/even-page variants. Returns "" on any failure so
    body extraction is never blocked.
    """
    try:
        from docx import Document as DocxDocument
    except Exception as e:
        logger.warning(f"python-docx unavailable; skipping header/footer extraction: {e}")
        return ""

    try:
        doc = DocxDocument(filepath)
    except Exception as e:
        logger.warning(f"Failed to read .docx headers/footers for {filepath}: {e}")
        return ""

    lines = []
    seen = set()
    for section in doc.sections:
        parts = (
            (section.header, "Header"),
            (section.first_page_header, "Header"),
            (section.even_page_header, "Header"),
            (section.footer, "Footer"),
            (section.first_page_footer, "Footer"),
            (section.even_page_footer, "Footer"),
        )
        for hf, label in parts:
            text = "\n".join(p.text for p in hf.paragraphs).strip()
            if not text or _is_page_number_only(text) or text in seen:
                continue
            seen.add(text)
            lines.append(f"[{label}] {text}")
    return "\n".join(lines)


class PandocDocxLoader:
    """Load a ``.docx`` via pandoc so tracked changes and comments are preserved.

    Used by the ``/text`` endpoint (``raw_text=True``); the embedding path keeps
    using ``Docx2txtLoader``. Produces a single :class:`Document` whose
    ``page_content`` is pandoc Markdown. ``track_changes`` maps to pandoc's
    ``--track-changes`` flag (``all`` keeps insertions/deletions and, with the
    Markdown output used here, records each edit's author/date plus comments).
    pandoc only reads OOXML ``.docx``, not legacy binary ``.doc``.

    When ``include_headers_footers`` is enabled, header/footer text (which pandoc
    drops) is extracted separately via python-docx and prepended to the body.

    ``table_style`` selects between compact pipe tables (default) and pandoc's
    padded grid tables; ``cleanup`` runs :func:`_clean_pandoc_markdown` over the
    result. Both exist because a bilingual contract laid out as one long table used
    to extract at several times its content size, the surplus being cell padding.
    """

    def __init__(
        self,
        filepath: str,
        track_changes: str = DOCX_TEXT_TRACK_CHANGES,
        include_headers_footers: bool = DOCX_TEXT_INCLUDE_HEADERS_FOOTERS,
        table_style: str = DOCX_TEXT_TABLE_STYLE,
        cleanup: bool = DOCX_TEXT_CLEANUP,
        strip_heading_anchors: bool = DOCX_TEXT_STRIP_HEADING_ANCHORS,
        drop_toc: bool = DOCX_TEXT_DROP_TOC,
    ):
        self.filepath = filepath
        self.track_changes = track_changes
        self.include_headers_footers = include_headers_footers
        self.table_style = table_style
        self.cleanup = cleanup
        self.strip_heading_anchors = strip_heading_anchors
        self.drop_toc = drop_toc
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        try:
            import pypandoc
        except Exception as e:
            raise ReaderMisconfigured(
                "pypandoc is required to extract .docx text via pandoc. "
                "Please install 'pypandoc' and ensure the pandoc binary is available."
            ) from e

        # Lets pypandoc's "No pandoc was found" OSError propagate so the /text
        # route can surface ERROR_MESSAGES.PANDOC_NOT_INSTALLED.
        text = pypandoc.convert_file(
            self.filepath,
            to=_pandoc_markdown_format(self.table_style, self.strip_heading_anchors),
            format="docx",
            extra_args=[f"--track-changes={self.track_changes}", "--wrap=none"],
        )

        if self.cleanup:
            raw_length = len(text)
            try:
                text = _clean_pandoc_markdown(text, drop_toc=self.drop_toc)
            except Exception as e:
                # Cleanup only removes noise, so a bug in it must not cost the
                # caller an extraction pandoc already completed successfully.
                logger.warning(
                    "docx text cleanup failed, returning uncleaned text: %s", e
                )
            else:
                # No filename: the upload path carries the client's own file name,
                # and in this deployment that names matters and parties. Every
                # other INFO line in this service logs an opaque id instead.
                logger.info(
                    "docx text extraction | Chars: %d -> %d after cleanup",
                    raw_length,
                    len(text),
                )

        if self.include_headers_footers:
            header_block = _extract_docx_headers_footers(self.filepath)
            text = _combine_headers_and_body(header_block, text)

        return [Document(page_content=text, metadata={"source": self.filepath})]

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()


class EmailLoader:
    """Load a ``.eml`` (RFC-822) message as a single Document.

    The body is extracted with :class:`UnstructuredEmailLoader` (handles plain
    and HTML parts); when ``include_headers`` is enabled, the standard headers
    (From/To/Cc/Subject/Date) parsed from the message are prepended.
    """

    def __init__(self, filepath: str, include_headers: bool = EMAIL_INCLUDE_HEADERS):
        self.filepath = filepath
        self.include_headers = include_headers
        self._temp_filepath = None  # For compatibility with cleanup function

    def _read_headers(self) -> str:
        from email import policy
        from email.parser import BytesParser

        # headersonly avoids re-parsing the body, which UnstructuredEmailLoader
        # already parsed for us.
        with open(self.filepath, "rb") as f:
            msg = BytesParser(policy=policy.default).parse(f, headersonly=True)
        return _format_email_headers(
            {
                "From": msg.get("From"),
                "To": msg.get("To"),
                "Cc": msg.get("Cc"),
                "Subject": msg.get("Subject"),
                "Date": msg.get("Date"),
            }
        )

    def load(self) -> List[Document]:
        body_docs = UnstructuredEmailLoader(self.filepath).load()
        body = "\n".join(d.page_content for d in body_docs).strip()

        content = body
        if self.include_headers:
            content = _combine_headers_and_body(self._read_headers(), body)

        return [Document(page_content=content, metadata={"source": self.filepath})]

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()


class OutlookMsgLoader:
    """Load a ``.msg`` (Outlook) message as a single Document via python-oxmsg.

    Extracts the plain-text body and, when ``include_headers`` is enabled,
    prepends From/To/Cc/Subject/Date.

    Header values come from the message's transport headers, which carry the
    real To/Cc split and — importantly — do **not** include Bcc. We deliberately
    avoid ``msg.recipients`` for this, because oxmsg exposes no recipient type,
    so using it would both collapse To/Cc and leak Bcc recipients (present in
    Sent-Items .msg files) into the extracted text. From/Subject/Date fall back
    to the structured attributes when a transport header is absent.
    """

    def __init__(self, filepath: str, include_headers: bool = EMAIL_INCLUDE_HEADERS):
        self.filepath = filepath
        self.include_headers = include_headers
        self._temp_filepath = None  # For compatibility with cleanup function

    def load(self) -> List[Document]:
        try:
            from oxmsg import Message
        except Exception as e:
            raise ReaderMisconfigured(
                "python-oxmsg is required to extract .msg files. "
                "Please install 'python-oxmsg'."
            ) from e

        msg = Message.load(self.filepath)
        body = (msg.body or "").strip()

        content = body
        if self.include_headers:
            raw_headers = getattr(msg, "message_headers", None) or {}
            headers = {str(k).lower(): v for k, v in raw_headers.items()}

            def hdr(name, fallback=None):
                # Transport-header values may be RFC 2047 encoded-words; decode
                # them. The structured-attribute fallbacks are already decoded.
                return _decode_mime_words(headers.get(name.lower())) or fallback

            sent_date = getattr(msg, "sent_date", None)
            header_block = _format_email_headers(
                {
                    "From": hdr("From", getattr(msg, "sender", None)),
                    "To": hdr("To"),
                    "Cc": hdr("Cc"),
                    "Subject": hdr("Subject", getattr(msg, "subject", None)),
                    "Date": hdr("Date", str(sent_date) if sent_date else None),
                }
            )
            content = _combine_headers_and_body(header_block, body)

        return [Document(page_content=content, metadata={"source": self.filepath})]

    def lazy_load(self) -> Iterator[Document]:
        yield from self.load()
