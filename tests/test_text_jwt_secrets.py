"""TEXT_JWT_SECRET_<SERVICE>: keys that open POST /text and nothing else."""

import base64
import hashlib
import hmac
import io
import json
import logging
import os
import time
from types import SimpleNamespace

import jwt
import pytest
from fastapi.testclient import TestClient

import main
from app.middleware import _is_text_route, validate_jwt_settings
from main import app
from tests.test_main import override_vector_store  # noqa: F401 (autouse fixture)

MAIN = "main-secret-" + "m" * 32
OUTLOOK = "outlook-secret-" + "o" * 32
KB = "kb-secret-" + "k" * 32

client = TestClient(app, follow_redirects=False)


@pytest.fixture(autouse=True)
def secrets(monkeypatch):
    for name in list(os.environ):  # e.g. from a developer's .env
        if name.startswith("TEXT_JWT_SECRET"):
            monkeypatch.delenv(name)
    monkeypatch.setenv("JWT_SECRET", MAIN)
    monkeypatch.setenv("TEXT_JWT_SECRET_OUTLOOK", OUTLOOK)
    monkeypatch.setenv("TEXT_JWT_SECRET_KB", KB)


def in_an_hour() -> int:
    return int(time.time()) + 3600


def bearer(key, algorithm="HS256", **claims):
    claims = {"id": "svc", "exp": in_an_hour(), **claims}
    claims = {name: value for name, value in claims.items() if value is not None}
    return {"Authorization": f"Bearer {jwt.encode(claims, key, algorithm=algorithm)}"}


def post_text(headers, path="/text"):
    return client.post(
        path,
        data={"file_id": "f1"},
        files={"file": ("a.txt", io.BytesIO(b"hello"), "text/plain")},
        headers=headers,
    )


# --- what the keys open -----------------------------------------------------------
@pytest.mark.parametrize("key", [OUTLOOK, KB])
def test_each_service_key_opens_text(key):
    response = post_text(bearer(key))
    assert response.status_code == 200
    assert response.json()["text"] == "hello"


def test_the_log_names_the_service_and_not_the_key(caplog):
    with caplog.at_level(logging.INFO):
        post_text(bearer(KB))
    assert "service=KB" in caplog.text
    assert "service=OUTLOOK" not in caplog.text
    assert KB not in caplog.text


@pytest.mark.parametrize("key", [OUTLOOK, KB])
def test_service_keys_are_refused_on_every_other_operation(key):
    """A guard for routes added later; the exact match is tested below."""
    operations = {
        (method.upper(), path)
        for path, item in app.openapi()["paths"].items()
        for method in item
    }
    assert {
        ("POST", "/embed"),
        ("POST", "/query"),
        ("GET", "/ids"),
        ("DELETE", "/documents"),
        ("POST", "/text"),
    } <= operations
    operations -= {("POST", "/text"), ("GET", "/health")}  # /health is public
    operations |= {
        ("GET", "/redoc"),
        ("GET", "/docs/oauth2-redirect"),
        ("GET", "/db/tables"),  # debug routes, mounted only in debug mode
        ("GET", "/records/all"),
    }
    for method, path in sorted(operations):
        response = client.request(method, path, headers=bearer(key))
        assert response.status_code == 401, (method, path)


@pytest.mark.parametrize(
    "path",
    ["/text/", "/text/x", "/textx", "/x/text", "/embed/text", "//text", "/TEXT"],
)
def test_paths_that_only_look_like_text_are_refused(path):
    url = f"http://testserver{path}"
    assert post_text(bearer(OUTLOOK), url).status_code == 401
    # The same path gets past authentication with the main key.
    assert post_text(bearer(MAIN), url).status_code in (307, 404)


@pytest.mark.parametrize("method", ["GET", "HEAD", "PUT", "DELETE", "OPTIONS"])
def test_other_methods_on_text_are_refused(method):
    assert client.request(method, "/text", headers=bearer(OUTLOOK)).status_code == 401


def test_the_route_is_judged_by_the_path_the_router_sees():
    def request(path, url_path="/text", method="POST"):
        return SimpleNamespace(
            method=method, scope={"path": path}, url=SimpleNamespace(path=url_path)
        )

    assert _is_text_route(request("/text", url_path="/ids"))
    assert not _is_text_route(request("/ids"))
    assert not _is_text_route(request("/api/text"))
    assert not _is_text_route(request("/text", method="GET"))


# --- what the token must carry ----------------------------------------------------
@pytest.mark.parametrize(
    "claims, reason",
    [
        ({"exp": None}, 'missing the "exp" claim'),
        ({"exp": 1}, "expired"),
        ({"exp": str(int(time.time()) + 86400)}, "must be a number"),
        ({"id": None}, "non-empty id"),
        ({"id": ""}, "non-empty id"),
        ({"id": "  "}, "non-empty id"),
        ({"id": 5}, "non-empty id"),
    ],
)
def test_incomplete_tokens_are_refused(claims, reason):
    response = post_text(bearer(OUTLOOK, **claims))
    assert response.status_code == 401
    assert reason in response.json()["detail"]


def test_unknown_keys_and_algorithms_are_refused():
    assert post_text(bearer("x" * 40)).status_code == 401
    assert post_text(bearer("", algorithm="none")).status_code == 401
    assert post_text(bearer(OUTLOOK + "o" * 40, algorithm="HS512")).status_code == 401


def test_an_exp_far_beyond_any_date_does_not_break_the_check():
    assert post_text(bearer(OUTLOOK, exp=10**400)).status_code == 200


# --- unset keys -------------------------------------------------------------------
def test_a_removed_key_stops_working(monkeypatch):
    monkeypatch.delenv("TEXT_JWT_SECRET_OUTLOOK")
    assert post_text(bearer(OUTLOOK)).status_code == 401
    assert post_text(bearer(KB)).status_code == 200


def test_an_empty_variable_is_not_an_empty_key(monkeypatch):
    monkeypatch.setenv("TEXT_JWT_SECRET_OUTLOOK", "")

    def b64(data: bytes) -> str:
        return base64.urlsafe_b64encode(data).rstrip(b"=").decode()

    # PyJWT refuses to sign with an empty key, so sign by hand.
    body = ".".join(
        b64(json.dumps(part).encode())
        for part in ({"alg": "HS256", "typ": "JWT"}, {"id": "u", "exp": in_an_hour()})
    )
    signature = b64(hmac.new(b"", body.encode(), hashlib.sha256).digest())
    headers = {"Authorization": f"Bearer {body}.{signature}"}
    assert post_text(headers).status_code == 401


# --- LibreChat's tokens -----------------------------------------------------------
@pytest.mark.parametrize("with_text_keys", [True, False])
def test_main_key_tokens_work_as_before(monkeypatch, with_text_keys):
    if not with_text_keys:
        monkeypatch.delenv("TEXT_JWT_SECRET_OUTLOOK")
        monkeypatch.delenv("TEXT_JWT_SECRET_KB")
    for claims in ({}, {"exp": None}):  # exp is not required of them
        assert post_text(bearer(MAIN, **claims)).status_code == 200
        assert client.get("/ids", headers=bearer(MAIN, **claims)).status_code == 200
    expired = post_text(bearer(MAIN, exp=1))
    assert expired.status_code == 401
    assert "expired" in expired.json()["detail"]


# --- startup ----------------------------------------------------------------------
def test_valid_settings_start(monkeypatch):
    validate_jwt_settings()
    monkeypatch.setenv("TEXT_JWT_SECRET_OUTLOOK", "")
    monkeypatch.delenv("TEXT_JWT_SECRET_KB")
    validate_jwt_settings()  # the main key alone
    monkeypatch.delenv("JWT_SECRET")
    validate_jwt_settings()  # no key at all


@pytest.mark.parametrize(
    "variables, message",
    [
        ({"JWT_SECRET": ""}, "JWT_SECRET is not"),
        (
            {"TEXT_JWT_SECRET_KB": MAIN},
            "TEXT_JWT_SECRET_KB must differ from JWT_SECRET",
        ),
        (
            {"TEXT_JWT_SECRET_KB": OUTLOOK},
            "TEXT_JWT_SECRET_OUTLOOK must differ from TEXT_JWT_SECRET_KB",
        ),
        ({"TEXT_JWT_SECRET_KB": "k" * 31}, "TEXT_JWT_SECRET_KB must be at least 32"),
        ({"TEXT_JWT_SECRET_KB": f'"{KB}"'}, "TEXT_JWT_SECRET_KB must not have quotes"),
        ({"TEXT_JWT_SECRET_KB": KB + " "}, "TEXT_JWT_SECRET_KB must not have quotes"),
        (
            {"TEXT_JWT_SECRET_KB": "\udcff" * 40},
            "TEXT_JWT_SECRET_KB must be valid UTF-8",
        ),
        ({"TEXT_JWT_SECRET_": "n" * 32}, "name of a service"),
        ({"TEXT_JWT_SECRET": "n" * 32}, "name the service"),
    ],
)
def test_bad_settings_refuse_to_start(monkeypatch, variables, message):
    for name, value in variables.items():
        monkeypatch.setenv(name, value)
    with pytest.raises(RuntimeError, match=message) as error:
        validate_jwt_settings()
    for value in variables.values():
        assert not value or value not in str(error.value)


async def test_the_service_checks_the_keys_before_anything_else(monkeypatch):
    async def get_pool():
        raise AssertionError("the database was reached")

    monkeypatch.setattr(main.PSQLDatabase, "get_pool", get_pool)
    monkeypatch.setenv("TEXT_JWT_SECRET_KB", MAIN)
    with pytest.raises(RuntimeError, match="must differ"):
        async with main.lifespan(app):
            pass
