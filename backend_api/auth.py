"""HMAC authentication shared with the Next.js server.

Signature = base64url(HMAC-SHA256(secret, timestamp + "." + rawBody))
The same scheme is already used for Paymegate webhooks in the web app.
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import time

from . import config


def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def sign(raw_body: bytes, timestamp: str, secret: str) -> str:
    material = timestamp.encode("ascii") + b"." + raw_body
    return _b64url(hmac.new(secret.encode("utf-8"), material, hashlib.sha256).digest())


def verify(raw_body: bytes, timestamp: str, signature: str, secret: str) -> bool:
    if not timestamp.isdigit() or len(timestamp) > 12:
        return False
    if abs(time.time() - int(timestamp)) > config.SIGNATURE_TTL_SECONDS:
        return False
    expected = sign(raw_body, timestamp, secret)
    return hmac.compare_digest(expected, signature)


def issue_file_token(job_id: str) -> str:
    expiry = str(int(time.time()) + config.FILE_TOKEN_TTL_SECONDS)
    material = f"{job_id}.{expiry}".encode("ascii")
    signature = _b64url(
        hmac.new(config.service_secret().encode("utf-8"), material, hashlib.sha256).digest()
    )
    return f"{job_id}.{expiry}.{signature}"


def verify_file_token(token: str) -> str | None:
    parts = token.split(".")
    if len(parts) != 3:
        return None
    job_id, expiry, signature = parts
    if not job_id or not expiry.isdigit() or int(expiry) < time.time():
        return None
    material = f"{job_id}.{expiry}".encode("ascii")
    expected = _b64url(
        hmac.new(config.service_secret().encode("utf-8"), material, hashlib.sha256).digest()
    )
    return job_id if hmac.compare_digest(expected, signature) else None
