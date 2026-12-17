# app/utils/errors.py
"""Errors that are about the service, not about the file being read.

Routes answer :class:`ReaderUnavailable` with HTTP 503 so callers can retry
later; everything else a loader raises stays a 400, as before. Container
loaders (a data-box message and the files attached to it) use both classes
to tell "this attachment cannot be read" (noted, reading continues) from
"nothing can be read right now" (the whole request fails).
"""


class ReaderUnavailable(Exception):
    """A service the reader depends on failed: Mistral OCR answered 408, 425,
    429 or 5xx, timed out, or could not be reached, after the SDK's retries.

    The file itself may be fine; the same request can succeed later.
    """


class ReaderMisconfigured(RuntimeError):
    """The service is set up so that it cannot read this kind of file (an
    OCR key or package missing, pandoc not installed).

    A ``RuntimeError`` so callers that already caught that keep working; it
    stays a 400 on the routes, as before.
    """
