# app/utils/containers.py
"""Reading the files inside a file that contains files.

A container loader (today the data-box message, ``.zfo``; later e-mail
attachments and others) hands its attached files here. Each is read exactly
as a standalone upload of it would be, by the loader :func:`get_loader`
picks for its name and type, so OCR and pandoc behave the same, and the
resulting Documents are labelled with where they came from:

- ``source``: the container's own file name (never a temporary path),
- ``page``: as the attachment's loader gave it,
- ``attachment``: the attached file's name,
- ``part``: ``"attachment"`` (the container loader adds its ``"envelope"``).

An attachment is written to a private temporary directory under a random
name, never under a name taken from the container, and removed once read.

An attachment its loader rejects (unsupported, encrypted, damaged) is
returned as not read, with the reason, and reading continues; a failure
that is the service's (:class:`ReaderUnavailable`) or its configuration's
(:class:`ReaderMisconfigured`, pandoc missing) is raised, failing the
request, since no attachment could be read correctly until it is fixed.
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
from dataclasses import dataclass, field
from typing import Callable, List, Optional, Sequence

from langchain_core.documents import Document

from app.config import CONTAINER_MAX_ATTACHMENTS, CONTAINER_MAX_TOTAL_BYTES, logger
from app.utils.errors import ReaderMisconfigured, ReaderUnavailable

# Why an attachment was not read.
EMPTY = "empty"  # no bytes
UNSUPPORTED = "unsupported"  # a format no loader reads
NESTED = "nested"  # a container inside the container; not opened
TOO_MANY = "too_many"  # past CONTAINER_MAX_ATTACHMENTS
TOO_LARGE = "too_large"  # past CONTAINER_MAX_TOTAL_BYTES
UNREADABLE = "unreadable"  # its loader rejected it; `detail` says why

_SAFE_SUFFIX = re.compile(r"\.[A-Za-z0-9]{1,10}$")
_WHITESPACE = re.compile(r"\s+")


@dataclass(frozen=True)
class ContainedFile:
    """One attached file, as the container holds it."""

    name: str  # a bare file name, already free of any path
    media_type: Optional[str]
    data: bytes
    main: bool = False
    # Set by the container when it did not take the file (TOO_LARGE, ...);
    # the file is then listed as not read with this reason.
    skipped: Optional[str] = None


@dataclass
class ContainedResult:
    """What became of one attached file."""

    file: ContainedFile
    documents: List[Document] = field(default_factory=list)
    problem: Optional[str] = None  # one of the reasons above; None when read
    detail: str = ""  # the loader's message, for UNREADABLE

    @property
    def read(self) -> bool:
        return self.problem is None


class ContainerLoader:
    """Marks a loader whose file holds other files; such a file found inside
    another container is not opened (:data:`NESTED`)."""


def _is_fatal(exc: BaseException) -> bool:
    """Failures that are not the attachment's and must fail the request."""
    if isinstance(exc, (ReaderUnavailable, ReaderMisconfigured, MemoryError)):
        return True
    # pypandoc's OSError when the pandoc binary is missing; the routes turn it
    # into ERROR_MESSAGES.PANDOC_NOT_INSTALLED.
    return "No pandoc was found" in str(exc)


def _reason(exc: BaseException, name: str, paths: Sequence[str]) -> str:
    """The loader's message, fit for the envelope: one line, short, and with
    no temporary path or file name in it (replaced by the attachment's name).

    A service's error (it has an HTTP ``status_code``, e.g. Mistral's) is
    reduced to its status: its body is the service's text, not the file's,
    and the envelope is indexed.
    """
    status_code = getattr(exc, "status_code", None)
    if isinstance(status_code, int) and not isinstance(status_code, bool):
        return f"HTTP {status_code}"
    text = str(exc)
    for path in sorted((p for p in paths if p), key=len, reverse=True):
        pattern = re.escape(path)
        if os.sep in path:  # a directory or full path: whatever follows it too
            pattern += r"[^\s'\":,;()\[\]]*"
        text = re.sub(pattern, lambda _match: name, text)
    text = _WHITESPACE.sub(" ", text).strip() or type(exc).__name__
    return text if len(text) <= 300 else text[:299] + "…"


# Byte-order marks of text in UTF-16 / UTF-32 (NUL bytes there are text).
_TEXT_BOMS = (b"\xff\xfe", b"\xfe\xff", b"\x00\x00\xfe\xff")


def chunk_context_line(metadata: dict, page) -> Optional[str]:
    """The line /embed puts before each chunk of a file read out of a container.

    LibreChat's file search shows the model only the container's file name
    and the chunk text, so a chunk of an attached PDF would not say which
    message it came with; this line says it, and the embedding knows it too.
    Only for attachment chunks that carry ``container_context``; ``page`` is
    the loader's (1-based) number.
    """
    if metadata.get("part") != "attachment" or not metadata.get("container_context"):
        return None
    where = f"příloha {metadata.get('attachment') or ''}".rstrip()
    if isinstance(page, int) and not isinstance(page, bool) and page > 0:
        where += f", s. {page}"
    return f"[{metadata['container_context']} · {where}]"


def strip_chunk_context_line(text: str, metadata: dict) -> str:
    """``text`` without the line :func:`chunk_context_line` put before it."""
    context = (metadata or {}).get("container_context")
    if (
        context
        and (metadata or {}).get("part") == "attachment"
        and text.startswith(f"[{context} · ")
        and "\n" in text
    ):
        return text.split("\n", 1)[1]
    return text


def _looks_binary(data: bytes) -> bool:
    if data.startswith(_TEXT_BOMS):
        return False
    return b"\x00" in data[:8192]


def read_contained_files(
    files: Sequence[ContainedFile],
    container_name: str,
    *,
    raw_text: bool = False,
    max_files: Optional[int] = None,
    max_total_bytes: Optional[int] = None,
    loader_for: Optional[Callable] = None,
) -> List[ContainedResult]:
    """Read each attached file with the loader a standalone upload of it gets.

    Returns one result per file, in the given order. ``loader_for`` defaults
    to :func:`app.utils.document_loader.get_loader` (a parameter for tests).
    """
    if loader_for is None:
        from app.utils.document_loader import get_loader as loader_for
    max_files = CONTAINER_MAX_ATTACHMENTS if max_files is None else max_files
    max_total_bytes = (
        CONTAINER_MAX_TOTAL_BYTES if max_total_bytes is None else max_total_bytes
    )
    source = os.path.basename(container_name.replace("\\", "/")) or container_name

    results: List[ContainedResult] = []
    taken_bytes = 0
    attempted = 0
    workdir = tempfile.mkdtemp(prefix="rag_container_")  # mode 0700
    try:
        for contained in files:
            result = ContainedResult(file=contained)
            results.append(result)
            if contained.skipped:
                result.problem = contained.skipped
                continue
            if not contained.data:
                result.problem = EMPTY
                continue
            if max_files > 0 and attempted >= max_files:
                result.problem = TOO_MANY
                continue
            if (
                max_total_bytes > 0
                and taken_bytes + len(contained.data) > max_total_bytes
            ):
                result.problem = TOO_LARGE
                continue
            attempted += 1
            taken_bytes += len(contained.data)
            _read_one(result, source, workdir, raw_text, loader_for)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)

    logger.info(
        "Container read | attachments=%d | read=%d | not_read=%d",
        len(results),
        sum(1 for r in results if r.read),
        sum(1 for r in results if not r.read),
    )
    return results


def _read_one(
    result: ContainedResult,
    source: str,
    workdir: str,
    raw_text: bool,
    loader_for: Callable,
) -> None:
    contained = result.file
    match = _SAFE_SUFFIX.search(contained.name)
    suffix = match.group(0).lower() if match else ""
    fd, path = tempfile.mkstemp(suffix=suffix, dir=workdir)
    loader = None
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(contained.data)
        try:
            loader, known_type, _ext = loader_for(
                contained.name, contained.media_type or "", path, raw_text=raw_text
            )
            if isinstance(loader, ContainerLoader):
                result.problem = NESTED
                return
            if not known_type and _looks_binary(contained.data):
                # A standalone upload of an unknown type is read as text; bytes
                # that are not text would only put noise into the index.
                result.problem = UNSUPPORTED
                return
            documents = list(loader.lazy_load())
        except Exception as exc:
            if _is_fatal(exc):
                raise
            result.problem = UNREADABLE
            result.detail = _reason(
                exc,
                contained.name,
                (workdir, path, tempfile.gettempdir(), os.path.basename(path)),
            )
            return
        for document in documents:
            # Loaders may record the file's path under other keys too
            # (file_directory, filename, ...); none of it may leave here.
            temp_name = os.path.basename(path)
            metadata = {
                key: value
                for key, value in (document.metadata or {}).items()
                if not (
                    isinstance(value, str) and (workdir in value or temp_name in value)
                )
                and key != "last_modified"  # the temp file's, not the attachment's
            }
            metadata["source"] = source  # never the temporary path
            metadata["attachment"] = contained.name
            metadata["part"] = "attachment"
            document.metadata = metadata
        result.documents = documents
    finally:
        if loader is not None:
            from app.utils.document_loader import cleanup_temp_encoding_file

            cleanup_temp_encoding_file(loader)
        try:
            os.remove(path)
        except OSError:
            pass
