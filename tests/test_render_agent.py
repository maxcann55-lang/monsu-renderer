"""Tests for the PC render agent using a fully mocked HTTP layer."""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import logging
import re
import threading
import time
from dataclasses import dataclass
from typing import Any, Callable
from urllib.parse import urlparse

import pytest

from backend_api import auth
from backend_api.render_agent import (
    DOWNLOAD_URL_PLACEHOLDER,
    EMAIL_INVALID,
    EMAIL_SEND_FAILED,
    AgentConfig,
    AgentError,
    HttpResponse,
    RenderAgent,
    _safe_code,
    _safe_message,
    issue_download_token,
    verify_download_token,
)


def settings(**overrides: Any) -> AgentConfig:
    values: dict[str, Any] = {
        "supabase_url": "https://example.supabase.co",
        "supabase_service_key": "service-role-key",
        "storage_bucket": "monsu-pdfs",
        "backend_url": "http://127.0.0.1:8000",
        "service_secret": "test-service-secret",
        "service_id": "monsu-web",
        "poll_seconds": 0.01,
        "lease_seconds": 900,
        "worker_id": "pc-test-worker",
        "email_outbox_enabled": True,
        "download_secret": "test-download-secret",
        "site_url": "https://monsu-docza.netlify.app",
    }
    values.update(overrides)
    return AgentConfig(**values)


def base_env(**overrides: str) -> dict[str, str]:
    env: dict[str, str] = {
        "SUPABASE_URL": "https://example.supabase.co",
        "SUPABASE_SERVICE_ROLE_KEY": "service-role-key",
        "MONSU_SERVICE_SECRET": "test-service-secret",
    }
    env.update(overrides)
    return env


def json_response(payload: Any, status: int = 200) -> HttpResponse:
    return HttpResponse(status, {}, json.dumps(payload).encode("utf-8"))


def download_signature(material: str, secret: str) -> str:
    """Independent HMAC-SHA256/base64url check matching src/lib/download.ts."""
    digest = hmac.new(secret.encode("utf-8"), material.encode("utf-8"), hashlib.sha256).digest()
    return base64.urlsafe_b64encode(digest).decode("ascii").rstrip("=")


def extract_sent_token(body: str) -> str:
    match = re.search(r"/api/orders/ORDER-2002/file\?token=([^\s]+)", body)
    assert match is not None
    return match.group(1)


@dataclass
class Call:
    method: str
    url: str
    headers: dict[str, str]
    body: bytes | None

    @property
    def json_body(self) -> Any:
        return json.loads(self.body or b"null")


Responder = Callable[[str, str, dict[str, str], bytes | None], HttpResponse]


class FakeTransport:
    def __init__(self, responder: Responder) -> None:
        self.responder = responder
        self.calls: list[Call] = []

    def __call__(
        self, method: str, url: str, headers: dict[str, str], body: bytes | None, timeout: float
    ) -> HttpResponse:
        # Copy headers so later mutations cannot invalidate assertions.
        self.calls.append(Call(method, url, dict(headers), body))
        return self.responder(method, url, dict(headers), body)


HOSTED_JOB = {
    "id": "job_hosted_1",
    "order_id": "ORDER-1001",
    "template_slug": "absa-proof-of-address",
    "fields": {"name": "Test Customer"},
    "line_items": [],
    "status": "QUEUED",
}

EMAIL_ROW = {
    "id": "email_claim_1",
    "order_id": "ORDER-2002",
    "to_email": "customer@example.invalid",
    "subject": "Your document is ready - ORDER-2002",
    "body": (
        "Hi Test Customer,\n\n"
        "The Proof of Address document for order ORDER-2002 is ready.\n\n"
        f"Download it here: {DOWNLOAD_URL_PLACEHOLDER}\n\n"
        "This link expires in 15 minutes.\n\n"
        "Monsu DELIVERY_BODY_MARKER"
    ),
    "status": "RUNNING",
    "attempts": 1,
}


def email_outbox_responder(
    method: str, url: str, headers: dict[str, str], body: bytes | None
) -> HttpResponse:
    """Minimal hosted responses for a claimed delivery email."""
    if method == "POST" and url.endswith("/rpc/claim_email_outbox"):
        assert headers["Authorization"] == "Bearer service-role-key"
        return json_response([EMAIL_ROW])
    if method == "GET" and "/orders?" in url:
        assert "id=eq.ORDER-2002" in url
        return json_response(
            [
                {
                    "id": "ORDER-2002",
                    "payload": {
                        "id": "ORDER-2002",
                        "status": "COMPLETED",
                        "customerEmail": EMAIL_ROW["to_email"],
                    },
                }
            ]
        )
    if method == "PATCH" and "/email_outbox?" in url:
        return json_response([{"id": EMAIL_ROW["id"]}])
    if method == "PATCH" and "/orders?" in url:
        return json_response([{"id": "ORDER-2002"}])
    raise AssertionError(f"unexpected request: {method} {url}")


def test_signed_headers_follow_existing_hmac_scheme() -> None:
    agent = RenderAgent(settings())
    get_headers = agent.signed_headers("GET", b"")
    timestamp = get_headers["X-Monsu-Timestamp"]
    assert get_headers["X-Monsu-Key"] == "monsu-web"
    assert get_headers["X-Monsu-Signature"] == auth.sign(b"", timestamp, "test-service-secret")

    body = b'{"orderId":"ORDER-1001"}'
    post_headers = agent.signed_headers("POST", body)
    post_timestamp = post_headers["X-Monsu-Timestamp"]
    assert post_headers["X-Monsu-Signature"] == auth.sign(
        body, post_timestamp, "test-service-secret"
    )
    assert auth.verify(body, post_timestamp, post_headers["X-Monsu-Signature"], "test-service-secret")


def test_claim_render_upload_success() -> None:
    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            assert headers["Authorization"] == "Bearer service-role-key"
            return json_response([HOSTED_JOB])
        if method == "POST" and url.endswith("/internal/jobs"):
            return json_response({"jobId": "job_local_1", "status": "QUEUED"})
        if method == "GET" and "/internal/jobs/job_local_1/file?" in url:
            assert "token=file-token-1" in url
            return HttpResponse(200, {}, b"%PDF-1.4 synthetic pdf")
        if method == "GET" and url.endswith("/internal/jobs/job_local_1"):
            return json_response(
                {"jobId": "job_local_1", "status": "SUCCEEDED", "fileToken": "file-token-1"}
            )
        if method == "POST" and "/storage/v1/object/" in url:
            assert body == b"%PDF-1.4 synthetic pdf"
            return json_response({"Key": "orders/ORDER-1001.pdf"}, status=201)
        if method == "PATCH" and "/render_jobs?" in url:
            return json_response([{"id": "job_hosted_1"}])
        if method == "PATCH" and "/orders?" in url:
            return json_response([{"id": "ORDER-1001"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    transport = FakeTransport(responder)
    agent = RenderAgent(settings(), transport=transport)
    assert agent.process_one() is True

    assert [call.method for call in transport.calls] == [
        "POST",  # claim
        "POST",  # local create
        "GET",   # local status
        "GET",   # signed file download
        "POST",  # storage upload
        "PATCH", # hosted job
        "PATCH", # hosted order
    ]
    create = transport.calls[1]
    assert create.json_body == {
        "orderId": "ORDER-1001",
        "templateSlug": "absa-proof-of-address",
        "fields": {"name": "Test Customer"},
        "lineItems": [],
    }
    assert auth.verify(
        create.body or b"",
        create.headers["X-Monsu-Timestamp"],
        create.headers["X-Monsu-Signature"],
        "test-service-secret",
    )
    status_call = transport.calls[2]
    assert auth.verify(
        b"",
        status_call.headers["X-Monsu-Timestamp"],
        status_call.headers["X-Monsu-Signature"],
        "test-service-secret",
    )
    upload = transport.calls[4]
    assert upload.url.endswith("/storage/v1/object/monsu-pdfs/orders/ORDER-1001.pdf")
    assert upload.headers["Content-Type"] == "application/pdf"
    assert upload.headers["x-upsert"] == "true"

    job_update = transport.calls[5].json_body
    assert job_update["status"] == "SUCCEEDED"
    assert job_update["pdf_object_path"] == "orders/ORDER-1001.pdf"
    assert job_update["error_code"] is None
    order_update = transport.calls[6].json_body
    assert order_update["render_status"] == "SUCCEEDED"
    assert order_update["pdf_object_path"] == "orders/ORDER-1001.pdf"


def test_local_failure_is_reported_without_renderer_pii() -> None:
    pii_message = "Jane Doe jane@example.com C:\\Private\\Templates\\secret.ods"

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            return json_response([HOSTED_JOB])
        if method == "POST" and url.endswith("/internal/jobs"):
            return json_response({"jobId": "job_local_2", "status": "QUEUED"})
        if method == "GET" and url.endswith("/internal/jobs/job_local_2"):
            return json_response(
                {
                    "jobId": "job_local_2",
                    "status": "FAILED",
                    "errorCode": "RuntimeError",
                    "errorMessage": pii_message,
                }
            )
        if method == "PATCH" and "/render_jobs?" in url:
            return json_response([{"id": "job_hosted_1"}])
        if method == "PATCH" and "/orders?" in url:
            return json_response([{"id": "ORDER-1001"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    transport = FakeTransport(responder)
    assert RenderAgent(settings(), transport=transport).process_one() is True

    updates = [call.json_body for call in transport.calls if call.method == "PATCH"]
    written = json.dumps(updates).lower()
    assert "jane" not in written
    assert "secret.ods" not in written
    assert r"c:\private" not in written
    assert "@example.com" not in written
    assert updates[0]["status"] == "FAILED"
    assert updates[0]["error_code"] == "LOCAL_RuntimeError"
    assert updates[0]["error_message"] == "The private renderer reported a failure."
    assert updates[1]["render_status"] == "FAILED"
    assert updates[1]["render_error"] == "LOCAL_RuntimeError"


def test_claim_falls_back_to_atomic_rest_update() -> None:
    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            return HttpResponse(404, {}, b"")
        if method == "GET" and "/render_jobs?" in url:
            return json_response([HOSTED_JOB])
        if method == "PATCH" and "/render_jobs?" in url:
            assert "status=eq.QUEUED" in url
            return json_response([{"id": "job_hosted_1", "status": "RUNNING"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    transport = FakeTransport(responder)
    claimed = RenderAgent(settings(), transport=transport).claim()
    assert claimed is not None
    assert claimed["status"] == "RUNNING"
    patch = next(call for call in transport.calls if call.method == "PATCH")
    assert patch.json_body["status"] == "RUNNING"
    assert patch.json_body["worker_id"] == "pc-test-worker"
    assert patch.json_body["lease_expires_at"].endswith("Z")


def test_no_queued_job_means_no_local_calls() -> None:
    transport = FakeTransport(lambda method, url, headers, body: json_response([]))
    agent = RenderAgent(settings(), transport=transport)
    assert agent.process_one() is False
    assert len(transport.calls) == 1
    assert transport.calls[0].url.endswith("/rpc/claim_render_job")


def test_email_claim_send_and_confirm_delivery(caplog: pytest.LogCaptureFixture) -> None:
    transport = FakeTransport(email_outbox_responder)
    sent: list[tuple[AgentConfig, str, str, str]] = []

    def sender(config: AgentConfig, to_email: str, subject: str, body: str) -> None:
        sent.append((config, to_email, subject, body))

    agent = RenderAgent(settings(), transport=transport, smtp_sender=sender)
    with caplog.at_level(logging.INFO, logger="monsu.render_agent"):
        assert agent.process_email_one() is True

    assert len(sent) == 1
    config, to_email, subject, body = sent[0]
    assert config is agent.settings
    assert (to_email, subject) == (EMAIL_ROW["to_email"], EMAIL_ROW["subject"])
    # The agent replaces the stable marker; the queued text is not sent as-is.
    assert body != EMAIL_ROW["body"]
    assert DOWNLOAD_URL_PLACEHOLDER not in body
    assert "The Proof of Address document for order ORDER-2002 is ready." in body
    assert "Monsu DELIVERY_BODY_MARKER" in body

    token = extract_sent_token(body)
    parts = token.split(".")
    assert len(parts) == 3
    order_id, expiry, supplied = parts
    assert order_id == EMAIL_ROW["order_id"]
    # Independent HMAC check, not just the helper under test.
    assert supplied == download_signature(f"{order_id}.{expiry}", "test-download-secret")
    assert verify_download_token(token, "test-download-secret") == order_id
    assert abs(int(expiry) - (int(time.time()) + 900)) <= 5

    fresh_url = f"https://monsu-docza.netlify.app/api/orders/{order_id}/file?token={token}"
    assert fresh_url in body
    assert body.count("token=") == 1
    assert urlparse(fresh_url).netloc == "monsu-docza.netlify.app"

    outbox_patch = next(
        call.json_body
        for call in transport.calls
        if call.method == "PATCH" and "/email_outbox?" in call.url
    )
    order_patch = next(
        call.json_body
        for call in transport.calls
        if call.method == "PATCH" and "/orders?" in call.url
    )
    assert outbox_patch["status"] == "SENT"
    assert outbox_patch["sent_at"].endswith("Z")
    assert outbox_patch["lease_expires_at"] is None
    assert outbox_patch["last_error_code"] is None
    assert order_patch["delivery_sent_at"] == outbox_patch["sent_at"]
    assert order_patch["payload"]["deliveryEmailSentAt"] == outbox_patch["sent_at"]
    assert order_patch["payload"]["customerEmail"] == EMAIL_ROW["to_email"]

    assert "sent (count=1)" in caplog.text
    assert EMAIL_ROW["to_email"] not in caplog.text
    assert EMAIL_ROW["subject"] not in caplog.text
    assert "DELIVERY_BODY_MARKER" not in caplog.text


def test_queued_link_is_never_reused() -> None:
    stale_expiry = str(int(time.time()) - 60)
    stale_material = f"{EMAIL_ROW['order_id']}.{stale_expiry}"
    stale_token = f"{stale_material}.{download_signature(stale_material, 'test-download-secret')}"
    stale_url = f"https://old.example/api/orders/ORDER-2002/file?token={stale_token}"
    row = dict(EMAIL_ROW)
    row["body"] = f"Download it here: {stale_url}\n\nMonsu DELIVERY_BODY_MARKER"

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_email_outbox"):
            return json_response([row])
        return email_outbox_responder(method, url, headers, body)

    sent: list[tuple[AgentConfig, str, str, str]] = []
    agent = RenderAgent(
        settings(),
        transport=FakeTransport(responder),
        smtp_sender=lambda *args: sent.append(args),
    )
    assert agent.process_email_one() is True
    assert len(sent) == 1

    body = sent[0][3]
    assert stale_token not in body
    assert stale_url not in body
    assert DOWNLOAD_URL_PLACEHOLDER not in body
    assert body.count("token=") == 1
    fresh_token = extract_sent_token(body)
    assert fresh_token != stale_token
    assert verify_download_token(fresh_token, "test-download-secret") == EMAIL_ROW["order_id"]
    assert verify_download_token(stale_token, "test-download-secret") is None


def test_email_send_failure_marks_failed_with_safe_code(
    caplog: pytest.LogCaptureFixture,
) -> None:
    pii = "jane@example.invalid /private/path/token-abc DELIVERY_BODY_MARKER"
    transport = FakeTransport(email_outbox_responder)
    sent: list[Any] = []

    def sender(config: AgentConfig, to_email: str, subject: str, body: str) -> None:
        sent.append((to_email, subject, body))
        raise RuntimeError(pii)

    agent = RenderAgent(settings(), transport=transport, smtp_sender=sender)
    with caplog.at_level(logging.INFO, logger="monsu.render_agent"):
        assert agent.process_email_one() is True

    assert len(sent) == 1
    patches = [
        call.json_body
        for call in transport.calls
        if call.method == "PATCH" and "/email_outbox?" in call.url
    ]
    assert len(patches) == 1
    assert patches[0]["status"] == "FAILED"
    assert patches[0]["last_error_code"] == EMAIL_SEND_FAILED
    assert not any(call.method == "PATCH" and "/orders?" in call.url for call in transport.calls)
    assert "RuntimeError" in caplog.text
    assert pii not in caplog.text
    assert "jane@example.invalid" not in caplog.text
    assert "DELIVERY_BODY_MARKER" not in caplog.text
    assert pii not in json.dumps(patches)


def test_invalid_claimed_email_is_failed_without_sending() -> None:
    invalid = {
        "id": "email_claim_2",
        "order_id": "bad",
        "to_email": EMAIL_ROW["to_email"],
        "subject": EMAIL_ROW["subject"],
        "body": EMAIL_ROW["body"],
    }

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_email_outbox"):
            return json_response([invalid])
        if method == "PATCH" and "/email_outbox?" in url:
            return json_response([{"id": invalid["id"]}])
        raise AssertionError(f"unexpected request: {method} {url}")

    sent: list[Any] = []
    transport = FakeTransport(responder)
    agent = RenderAgent(settings(), transport=transport, smtp_sender=lambda *args: sent.append(args))
    assert agent.process_email_one() is True
    assert sent == []
    patch = next(call.json_body for call in transport.calls if call.method == "PATCH")
    assert patch["status"] == "FAILED"
    assert patch["last_error_code"] == EMAIL_INVALID


def test_no_queued_email_does_not_call_smtp() -> None:
    transport = FakeTransport(lambda method, url, headers, body: json_response([]))
    sent: list[Any] = []
    agent = RenderAgent(settings(), transport=transport, smtp_sender=lambda *args: sent.append(args))
    assert agent.process_email_one() is False
    assert sent == []
    assert len(transport.calls) == 1
    assert transport.calls[0].url.endswith("/rpc/claim_email_outbox")


def test_idle_poll_cycle_sends_one_email_after_render_claim_is_empty() -> None:
    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            return json_response([])
        return email_outbox_responder(method, url, headers, body)

    sent: list[Any] = []
    transport = FakeTransport(responder)
    agent = RenderAgent(settings(), transport=transport, smtp_sender=lambda *args: sent.append(args))
    agent.run(once=True)

    assert len(sent) == 1
    urls = [call.url for call in transport.calls]
    assert urls[0].endswith("/rpc/claim_render_job")
    assert urls[1].endswith("/rpc/claim_email_outbox")


def test_shutdown_releases_claim_instead_of_failing_job() -> None:
    stop = threading.Event()

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            return json_response([HOSTED_JOB])
        if method == "POST" and url.endswith("/internal/jobs"):
            return json_response({"jobId": "job_local_3", "status": "QUEUED"})
        if method == "GET" and url.endswith("/internal/jobs/job_local_3"):
            stop.set()  # operator stops the agent while the renderer is running
            return json_response({"jobId": "job_local_3", "status": "RUNNING"})
        if method == "PATCH" and "/render_jobs?" in url:
            return json_response([{"id": "job_hosted_1"}])
        raise AssertionError(f"unexpected request: {method} {url}")

    transport = FakeTransport(responder)
    agent = RenderAgent(settings(), transport=transport, stop_event=stop)
    assert agent.process_one() is True

    patches = [call.json_body for call in transport.calls if call.method == "PATCH"]
    assert len(patches) == 1
    assert patches[0]["status"] == "QUEUED"
    assert all(call.method != "POST" or not call.url.endswith("/internal/jobs") for call in transport.calls[3:])


@pytest.mark.parametrize(
    ("overrides", "expected"),
    [
        ({"MONSU_BACKEND_URL": "https://renderer.example.com"}, "loopback"),
        ({"SUPABASE_SERVICE_ROLE_KEY": ""}, "SUPABASE_SERVICE_ROLE_KEY"),
        ({"MONSU_AGENT_POLL_SECONDS": "0"}, "too small"),
    ],
)
def test_configuration_rejects_unsafe_or_incomplete_environment(
    overrides: dict[str, str], expected: str
) -> None:
    env = base_env(
        MONSU_DOWNLOAD_SECRET="test-download-secret",
        NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app",
    )
    env.update(overrides)
    with pytest.raises(AgentError, match=expected):
        AgentConfig.from_env(env)


def test_configuration_defaults() -> None:
    config = AgentConfig.from_env(
        base_env(
            SUPABASE_URL="https://example.supabase.co/",
            MONSU_AGENT_POLL_SECONDS="2.5",
            MONSU_AGENT_LEASE_SECONDS="600",
            MONSU_DOWNLOAD_SECRET="test-download-secret",
            NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app",
        )
    )
    assert config.storage_bucket == "monsu-pdfs"
    assert config.backend_url == "http://127.0.0.1:8000"
    assert config.poll_seconds == 2.5
    assert config.lease_seconds == 600
    assert config.service_id == "monsu-web"
    assert config.smtp_host == "127.0.0.1"
    assert config.smtp_port == 1025
    assert config.smtp_user == ""
    assert config.smtp_pass == ""
    assert config.smtp_from == "docsamp3@proton.me"
    assert config.smtp_secure is False
    assert config.email_outbox_enabled is True
    assert config.download_secret == "test-download-secret"
    assert config.site_url == "https://monsu-docza.netlify.app"


def test_smtp_settings_are_read_from_environment_and_hidden_from_repr() -> None:
    config = AgentConfig.from_env(
        base_env(
            MONSU_DOWNLOAD_SECRET="test-download-secret",
            NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app",
            MONSU_SMTP_HOST="127.0.0.1",
            MONSU_SMTP_PORT="1025",
            MONSU_SMTP_USER="bridge-user",
            MONSU_SMTP_PASS="bridge-secret",
            MONSU_SMTP_FROM="sender@example.invalid",
            MONSU_SMTP_SECURE="1",
        )
    )
    assert config.smtp_host == "127.0.0.1"
    assert config.smtp_port == 1025
    assert config.smtp_user == "bridge-user"
    assert config.smtp_pass == "bridge-secret"
    assert config.smtp_from == "sender@example.invalid"
    assert config.smtp_secure is True
    description = repr(config)
    assert "bridge-secret" not in description
    assert "bridge-user" not in description
    assert "test-service-secret" not in description
    assert "service-role-key" not in description


def test_download_signing_settings_are_read_and_hidden_from_repr() -> None:
    config = AgentConfig.from_env(
        base_env(
            MONSU_DOWNLOAD_SECRET="download-secret",
            ADMIN_SESSION_SECRET="admin-secret",
            NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app/",
            PAYMEGATE_WEBHOOK_SECRET="webhook-secret",
        )
    )
    assert config.download_secret == "download-secret"
    assert config.site_url == "https://monsu-docza.netlify.app"
    description = repr(config)
    assert "download-secret" not in description
    assert "admin-secret" not in description
    assert "webhook-secret" not in description


def test_download_secret_falls_back_only_to_admin_session_secret() -> None:
    config = AgentConfig.from_env(
        base_env(
            ADMIN_SESSION_SECRET="admin-secret",
            NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app",
        )
    )
    assert config.download_secret == "admin-secret"
    assert config.site_url == "https://monsu-docza.netlify.app"


def test_email_processing_requires_download_secret_not_service_or_webhook_secret() -> None:
    with pytest.raises(AgentError, match="MONSU_DOWNLOAD_SECRET is not configured"):
        AgentConfig.from_env(
            base_env(
                NEXT_PUBLIC_SITE_URL="https://monsu-docza.netlify.app",
                PAYMEGATE_WEBHOOK_SECRET="webhook-secret",
            )
        )


def test_email_processing_requires_public_site_url() -> None:
    with pytest.raises(AgentError, match="NEXT_PUBLIC_SITE_URL is not configured"):
        AgentConfig.from_env(base_env(MONSU_DOWNLOAD_SECRET="download-secret"))


def test_email_processing_rejects_invalid_public_site_url() -> None:
    with pytest.raises(AgentError, match="NEXT_PUBLIC_SITE_URL is invalid"):
        AgentConfig.from_env(
            base_env(
                MONSU_DOWNLOAD_SECRET="download-secret",
                NEXT_PUBLIC_SITE_URL="not-a-url",
            )
        )


def test_disabled_email_outbox_skips_email_claim() -> None:
    config = AgentConfig.from_env(base_env(
        MONSU_EMAIL_OUTBOX_ENABLED="0",
        MONSU_GENERATION_ENABLED="0",
    ))
    urls: list[str] = []

    def responder(method: str, url: str, headers: dict[str, str], body: bytes | None) -> HttpResponse:
        urls.append(url)
        if method == "POST" and url.endswith("/rpc/claim_render_job"):
            return json_response([])
        raise AssertionError(f"unexpected request: {method} {url}")

    RenderAgent(config, transport=FakeTransport(responder)).run(once=True)
    assert len(urls) == 1
    assert urls[0].endswith("/rpc/claim_render_job")


def test_safe_error_codes_never_carry_exception_text() -> None:
    error = RuntimeError("customer jane@example.com at C:\\Private\\file.ods")
    code = _safe_code(error)
    assert code == "RuntimeError"
    assert "jane" not in _safe_message(code)
    assert "Private" not in _safe_message("LOCAL_RuntimeError")
