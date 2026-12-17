"""OCR failures that are the service's, not the file's, become ReaderUnavailable."""

from unittest.mock import MagicMock, patch

import httpx
import pytest

from app.utils import document_loader
from app.utils.errors import ReaderMisconfigured, ReaderUnavailable
from tests.utils.zfo_fixtures import HTTPStatusError

PAYLOAD = {"type": "image_url", "image_url": "data:image/png;base64,AA"}


def _fast_retries():
    from mistralai.client import utils

    return utils.RetryConfig(
        "backoff",
        utils.BackoffStrategy(
            initial_interval=1, max_interval=2, exponent=1.1, max_elapsed_time=30
        ),
        retry_connection_errors=True,
    )


def _client_raising(error):
    client = MagicMock()
    client.ocr.process.side_effect = error
    return client


@pytest.mark.parametrize(
    "error,cause",
    [
        (HTTPStatusError(429), "answered HTTP 429"),
        (HTTPStatusError(408), "answered HTTP 408"),
        (HTTPStatusError(500), "answered HTTP 500"),
        (HTTPStatusError(503), "answered HTTP 503"),
        (httpx.ReadTimeout("slow"), "timed out"),
        (httpx.ConnectError("refused"), "could not be reached"),
    ],
)
def test_outages_become_reader_unavailable(error, cause):
    with pytest.raises(ReaderUnavailable, match=f"Mistral OCR {cause}") as caught:
        document_loader._ocr_pages(_client_raising(error), PAYLOAD)
    assert caught.value.__cause__ is error


@pytest.mark.parametrize(
    "error", [HTTPStatusError(400), HTTPStatusError(422), ValueError("x")]
)
def test_failures_about_the_file_stay_as_they_are(error):
    with pytest.raises(type(error)) as caught:
        document_loader._ocr_pages(_client_raising(error), PAYLOAD)
    assert caught.value is error


def test_a_persistent_503_through_the_real_sdk_is_unavailable():
    from mistralai.client import Mistral

    requests = []

    def handler(request):
        requests.append(request)
        return httpx.Response(503, json={"message": "overloaded"})

    client = Mistral(
        api_key="k", client=httpx.Client(transport=httpx.MockTransport(handler))
    )
    with patch.object(document_loader, "_ocr_retries", _fast_retries), pytest.raises(
        ReaderUnavailable, match="HTTP 503"
    ):
        document_loader._ocr_pages(client, PAYLOAD)
    assert len(requests) > 1, "retried before giving up"


def test_a_400_through_the_real_sdk_is_not_unavailable():
    from mistralai.client import Mistral

    client = Mistral(
        api_key="k",
        client=httpx.Client(
            transport=httpx.MockTransport(
                lambda r: httpx.Response(400, json={"message": "bad"})
            )
        ),
    )
    with patch.object(document_loader, "_ocr_retries", _fast_retries), pytest.raises(
        Exception
    ) as caught:
        document_loader._ocr_pages(client, PAYLOAD)
    assert not isinstance(caught.value, ReaderUnavailable)


def test_an_embedded_image_outage_still_only_costs_its_placeholder():
    client = _client_raising(HTTPStatusError(503))
    assert (
        document_loader._ocr_embedded_image(client, "img-0.png", "AA", "doc.pdf") == ""
    )


def test_a_missing_key_is_a_misconfiguration_and_still_a_runtime_error():
    with patch.object(document_loader, "MISTRAL_API_KEY", None), pytest.raises(
        ReaderMisconfigured
    ) as caught:
        document_loader._mistral_ocr_client()
    assert isinstance(caught.value, RuntimeError)
