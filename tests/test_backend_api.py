"""Security and queue behaviour for the private backend API."""
from __future__ import annotations

import time

from backend_api import auth, config, jobs


def test_hmac_signature_uses_timestamp_and_raw_body() -> None:
    secret = "unit-test-secret"
    body = b'{"orderId":"TEST-HMAC-1"}'
    timestamp = str(int(time.time()))

    signature = auth.sign(body, timestamp, secret)
    assert auth.verify(body, timestamp, signature, secret)
    assert not auth.verify(body + b" ", timestamp, signature, secret)
    assert not auth.verify(body, timestamp, signature, "wrong-secret")
    assert not auth.verify(body, "not-a-timestamp", signature, secret)
    assert not auth.verify(body, str(int(time.time()) - 400), signature, secret)


def test_file_tokens_are_signed_and_expiring() -> None:
    assert config.service_secret()
    token = auth.issue_file_token("job_unit_test")
    assert auth.verify_file_token(token) == "job_unit_test"
    assert auth.verify_file_token(token + "x") is None
    assert auth.verify_file_token("job_unit_test.1.invalid") is None


def test_job_queue_is_idempotent_and_retry_clears_failure() -> None:
    first = jobs.enqueue(
        "TEST-JOB-IDEMPOTENT",
        "absa-proof-of-address",
        {"name": "Test Customer"},
        [],
    )
    second = jobs.enqueue(
        "TEST-JOB-IDEMPOTENT",
        "absa-proof-of-address",
        {"name": "Different Customer"},
        [],
    )
    assert first["jobId"] == second["jobId"]
    assert first["status"] == jobs.QUEUED

    jobs.mark_running(first["jobId"])
    jobs.mark_failed(first["jobId"], "RuntimeError", "synthetic failure")
    failed = jobs.get(first["jobId"])
    assert failed is not None
    assert failed["status"] == jobs.FAILED
    assert failed["errorCode"] == "RuntimeError"

    retried = jobs.retry("TEST-JOB-IDEMPOTENT")
    assert retried is not None
    assert retried["status"] == jobs.QUEUED
    assert retried["errorCode"] is None
    assert retried["errorMessage"] is None
