# app/middleware.py
import os
from typing import Dict

import jwt
from jwt import InvalidSignatureError, InvalidTokenError, PyJWTError
from fastapi import Request
from datetime import datetime, timezone
from fastapi.responses import JSONResponse
from app.config import logger

# Keys for services that only need text extraction, one variable per service:
# TEXT_JWT_SECRET_<SERVICE>. They verify tokens for POST /text and nothing else.
TEXT_SECRET_PREFIX = "TEXT_JWT_SECRET_"
# HS256 needs a key at least as long as its hash (RFC 7518, 3.2).
_MIN_TEXT_SECRET_BYTES = 32


def _text_secrets() -> Dict[str, str]:
    """The text-only keys by service name; variables left empty count as unset."""
    return {
        name[len(TEXT_SECRET_PREFIX) :]: value
        for name, value in sorted(os.environ.items())
        if name.startswith(TEXT_SECRET_PREFIX) and value
    }


def validate_jwt_settings() -> None:
    """Refuse to start with text-only keys that would not protect anything.

    Messages name the variables, never their values.
    """
    if os.getenv("TEXT_JWT_SECRET"):
        raise RuntimeError(
            "TEXT_JWT_SECRET is not a setting: name the service the key is for, "
            f"e.g. {TEXT_SECRET_PREFIX}OUTLOOK."
        )
    secrets = _text_secrets()
    if not secrets:
        return
    jwt_secret = os.getenv("JWT_SECRET")
    if not jwt_secret:
        raise RuntimeError(
            f"{TEXT_SECRET_PREFIX}* is set but JWT_SECRET is not: without JWT_SECRET "
            "every request is let through, so the text-only keys would protect nothing."
        )
    owners = {jwt_secret: "JWT_SECRET"}
    for service, secret in secrets.items():
        variable = f"{TEXT_SECRET_PREFIX}{service}"
        if not service:
            raise RuntimeError(f"{variable} must end with the name of a service.")
        if secret in owners:
            raise RuntimeError(f"{variable} must differ from {owners[secret]}.")
        # docker's --env-file keeps quotes and trailing spaces, which would
        # silently become part of the key.
        if secret != secret.strip() or secret[0] == secret[-1] in "\"'":
            raise RuntimeError(f"{variable} must not have quotes or spaces around it.")
        try:
            length = len(secret.encode("utf-8"))
        except UnicodeEncodeError:
            raise RuntimeError(f"{variable} must be valid UTF-8.") from None
        if length < _MIN_TEXT_SECRET_BYTES:
            raise RuntimeError(
                f"{variable} must be at least {_MIN_TEXT_SECRET_BYTES} bytes long."
            )
        owners[secret] = variable
    logger.info("Text-only keys accepted on POST /text for: %s", ", ".join(secrets))


def _is_text_route(request: Request) -> bool:
    """Whether the router will hand this request to ``POST /text``.

    Reads the path the router matches, not ``request.url``, which is built
    from the Host header. Behind a path prefix this is False: a text-only key
    is then refused, never let through to another route.
    """
    return request.method == "POST" and request.scope["path"] == "/text"


def _verify_text_token(token: str) -> dict:
    """The claims of a token signed with one of the text-only keys.

    Stricter than for JWT_SECRET: ``exp`` and a non-empty ``id`` are required.
    Raises ``InvalidSignatureError`` when none of the keys signed it.
    """
    for service, secret in _text_secrets().items():
        try:
            payload = jwt.decode(
                token, secret, algorithms=["HS256"], options={"require": ["exp"]}
            )
        except InvalidSignatureError:
            continue
        # PyJWT also takes a numeric string for exp.
        if not isinstance(payload["exp"], (int, float)):
            raise InvalidTokenError("Expiration Time claim (exp) must be a number")
        user_id = payload.get("id")
        if not isinstance(user_id, str) or not user_id.strip():
            raise InvalidTokenError("Token must have a non-empty id claim")
        logger.info("Token accepted for text extraction | service=%s", service)
        return payload
    raise InvalidSignatureError("Signature verification failed")


async def security_middleware(request: Request, call_next):
    async def next_middleware_call():
        return await call_next(request)

    if request.url.path in {"/docs", "/openapi.json", "/health"}:
        return await next_middleware_call()

    jwt_secret = os.getenv("JWT_SECRET")
    if not jwt_secret:
        logger.warn("JWT_SECRET not found in environment variables")
        return await next_middleware_call()

    authorization = request.headers.get("Authorization")
    if not authorization or not authorization.startswith("Bearer "):
        logger.info(
            f"Unauthorized request with missing or invalid Authorization header to: {request.url.path}"
        )
        return JSONResponse(
            status_code=401,
            content={"detail": "Missing or invalid Authorization header"},
        )

    token = authorization.split(" ")[1]
    try:
        try:
            payload = jwt.decode(token, jwt_secret, algorithms=["HS256"])
        except InvalidSignatureError:
            if not _is_text_route(request):
                raise
            payload = _verify_text_token(token)
            exp_timestamp = None  # required and checked there
        else:
            exp_timestamp = payload.get("exp")
        if exp_timestamp and datetime.now(tz=timezone.utc) > datetime.fromtimestamp(
            exp_timestamp, tz=timezone.utc
        ):
            logger.info(
                f"Unauthorized request with expired token to: {request.url.path}"
            )
            return JSONResponse(
                status_code=401, content={"detail": "Token has expired"}
            )

        request.state.user = payload
        logger.debug(f"{request.url.path} - {payload}")
    except PyJWTError as e:
        logger.info(
            f"Unauthorized request with invalid token to: {request.url.path}, reason: {str(e)}"
        )
        return JSONResponse(
            status_code=401, content={"detail": f"Invalid token: {str(e)}"}
        )

    return await next_middleware_call()