"""PC agent: pull hosted render and generation jobs onto the private machine.

Run with::

    python -m backend_api.render_agent

The agent is the *only* network client that initiates contact with Supabase. The
FastAPI service stays bound to 127.0.0.1:8000 and is called with the same HMAC
headers as the Next.js server. No port is opened and no tunnel is used.

Assumed hosted schema (Supabase REST, snake_case columns):
  render_jobs: id, order_id, payload, status, error_code, error_message,
               pdf_object_path, claimed_at, lease_expires_at, created_at
  orders:      id, payload, render_status, render_error, pdf_object_path,
               delivery_sent_at
  email_outbox: id, order_id, to_email, subject, body, status, attempts,
                created_at, sent_at, last_error_code, lease_expires_at
  generation_options: kind, key, label, available
  generation_jobs: id, status, data_key, template_key, pdf_key, summary,
                   manifest, lease_expires_at, completed_at
  generation_job_logs: job_id, level, message
  agent_status: worker_id, last_seen_at, options_published_at,
                generation_running_job_id
  RPC:         claim_render_job(p_worker_id text, p_lease_seconds int)
               -> one claimed row (or an empty list/object when nothing is
               available). It must atomically claim QUEUED jobs and expired
               leases, setting status = 'RUNNING' and the lease columns.
               claim_email_outbox(p_worker_id text, p_lease_seconds int)
               mirrors that contract for one delivery email.
               claim_generation_job(p_worker_id text, p_lease_seconds int)
               mirrors it for one hosted generation job.

The hosted site never sends SMTP. Approval queues an outbox row containing only
stable order data and text (no token or URL). On an idle poll cycle this agent
claims one row, mints a fresh 15-minute download token, sends it through local
Proton Bridge SMTP and only then records delivery on the order.

Both camelCase and snake_case response keys are accepted. If the RPC is not
deployed, a conditional REST PATCH is used as a documented fallback (it is
atomic on `status=eq.QUEUED`, but cannot reclaim stale leases). Status updates
try a small list of likely column spellings so a hosted schema that uses
camelCase or `pdf_path`/`object_path` also works. Every error written back to
Supabase is a fixed code plus a generic message; renderer exceptions, file
paths, PDF contents and customer fields are never logged or stored here.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import hmac
import json
import logging
import os
import re
import signal
import smtplib
import ssl
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Callable, Mapping

from . import auth

LOGGER = logging.getLogger("monsu.render_agent")

QUEUED = "QUEUED"
RUNNING = "RUNNING"
SUCCEEDED = "SUCCEEDED"
FAILED = "FAILED"

ORDER_ID_PATTERN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]{3,63}$")
CODE_PATTERN = re.compile(r"^[A-Za-z][A-Za-z0-9_]{0,63}$")

CONTROL_TIMEOUT_SECONDS = 15.0
FILE_TIMEOUT_SECONDS = 60.0
LOCAL_POLL_SECONDS = 1.0
RENDER_MARGIN_SECONDS = 30.0
MAX_PDF_BYTES = 50 * 1024 * 1024
SMTP_TIMEOUT_SECONDS = 15.0
LOOPBACK_HOSTS = {"127.0.0.1", "localhost", "::1"}

# Mirrors src/lib/download.ts. The token is minted at send time, never queued.
DOWNLOAD_TOKEN_TTL_SECONDS = 15 * 60
DOWNLOAD_URL_PLACEHOLDER = "{{DOWNLOAD_URL}}"
TOKENIZED_URL_PATTERN = re.compile(r"https?://[^\s]+[?&]token=[^\s]+")

EMAIL_INVALID = "EMAIL_INVALID"
EMAIL_SEND_FAILED = "EMAIL_SEND_FAILED"
EMAIL_REPORT_FAILED = "EMAIL_REPORT_FAILED"

GENERATION_INVALID = "GENERATION_INVALID_INPUT"
GENERATION_FAILED = "GENERATION_FAILED"
GENERATION_UPLOAD_FAILED = "GENERATION_UPLOAD_FAILED"
GENERATION_REPORT_FAILED = "GENERATION_REPORT_FAILED"
GENERATION_PUBLISH_FAILED = "GENERATION_PUBLISH_FAILED"
MAX_GENERATION_FILE_BYTES = 40 * 1024 * 1024
GENERATION_JOB_PATTERN = re.compile(r"^GEN-[A-Za-z0-9-]{10,80}$")

SAFE_MESSAGES: dict[str, str] = {
    "INVALID_JOB": "The hosted render job was missing required fields.",
    "INVALID_RESPONSE": "A render service returned an unexpected response.",
    "RENDER_TIMEOUT": "The private renderer did not finish in time.",
    "INVALID_PDF": "The private renderer did not return a valid PDF.",
    "PDF_TOO_LARGE": "The rendered PDF exceeded the allowed size.",
    "NETWORK_ERROR": "A dependent service could not be reached.",
    "TIMEOUT": "A dependent service did not answer in time.",
    "LOCAL_RENDER_FAILED": "The private renderer reported a failure.",
    EMAIL_INVALID: "The queued delivery email was missing required fields.",
    EMAIL_SEND_FAILED: "The queued delivery email could not be sent.",
    EMAIL_REPORT_FAILED: "The delivery confirmation could not be saved.",
    GENERATION_INVALID: "The generation job selected an invalid local option.",
    GENERATION_FAILED: "The private generation pipeline could not finish.",
    GENERATION_UPLOAD_FAILED: "Generated outputs could not be uploaded.",
    GENERATION_REPORT_FAILED: "The generation status could not be saved.",
    GENERATION_PUBLISH_FAILED: "PC generation options could not be published.",
}


class AgentError(Exception):
    """An agent-side problem with a safe, fixed error code."""


class HttpError(AgentError):
    """A non-2xx answer from a dependency. Only the status code is retained."""

    def __init__(self, status: int) -> None:
        super().__init__(f"HTTP {status}")
        self.status = status


class _Shutdown(Exception):
    """Internal signal used to release a claimed job when stopping."""


@dataclass(frozen=True)
class AgentConfig:
    supabase_url: str
    supabase_service_key: str = field(repr=False)
    storage_bucket: str
    backend_url: str
    service_secret: str = field(repr=False)
    service_id: str
    poll_seconds: float
    lease_seconds: int
    worker_id: str
    generation_enabled: bool = False
    generation_lease_seconds: int = 1800
    stop_file: str = ""
    smtp_host: str = "127.0.0.1"
    smtp_port: int = 1025
    smtp_user: str = field(default="", repr=False)
    smtp_pass: str = field(default="", repr=False)
    smtp_from: str = "docsamp3@proton.me"
    smtp_secure: bool = False
    email_outbox_enabled: bool = True
    download_secret: str = field(default="", repr=False)
    site_url: str = ""

    @property
    def rest_url(self) -> str:
        return f"{self.supabase_url}/rest/v1"

    @property
    def storage_url(self) -> str:
        return f"{self.supabase_url}/storage/v1"

    @classmethod
    def from_env(cls, environ: Mapping[str, str] | None = None) -> "AgentConfig":
        env = os.environ if environ is None else environ

        def required(name: str) -> str:
            value = str(env.get(name, "")).strip()
            if not value:
                raise AgentError(f"{name} is not configured")
            return value

        supabase_url = required("SUPABASE_URL").rstrip("/")
        parsed = urllib.parse.urlparse(supabase_url)
        if parsed.scheme not in {"http", "https"} or not parsed.netloc:
            raise AgentError("SUPABASE_URL is invalid")

        backend_url = str(env.get("MONSU_BACKEND_URL", "http://127.0.0.1:8000")).strip().rstrip("/")
        local = urllib.parse.urlparse(backend_url)
        if (
            local.scheme != "http"
            or local.hostname not in {"127.0.0.1", "localhost", "::1"}
            or local.username
            or local.password
        ):
            # Refuse to create a path to a public or non-loopback renderer.
            raise AgentError("MONSU_BACKEND_URL must be a loopback http URL")

        poll_seconds = _positive_float(env.get("MONSU_AGENT_POLL_SECONDS"), 5.0, 0.5)
        lease_seconds = int(_positive_float(env.get("MONSU_AGENT_LEASE_SECONDS"), 900.0, 60.0))
        generation_lease_seconds = int(
            _positive_float(env.get("MONSU_GENERATION_LEASE_SECONDS"), 1800.0, 300.0)
        )
        generation_enabled = (
            str(env.get("MONSU_GENERATION_ENABLED", "1")).strip().lower()
            not in {"0", "false", "no", "off"}
        )
        worker_id = str(env.get("MONSU_AGENT_WORKER_ID", "")).strip()
        if not worker_id:
            worker_id = f"pc-{os.getpid()}-{uuid.uuid4().hex[:8]}"

        supabase_key = required("SUPABASE_SERVICE_ROLE_KEY")
        service_secret = required("MONSU_SERVICE_SECRET")

        smtp_host = str(env.get("MONSU_SMTP_HOST", "127.0.0.1")).strip() or "127.0.0.1"
        smtp_port = int(_positive_float(env.get("MONSU_SMTP_PORT"), 1025.0, 1.0))
        smtp_user = str(env.get("MONSU_SMTP_USER", "")).strip()
        smtp_pass = str(env.get("MONSU_SMTP_PASS", "")).strip()
        smtp_from = str(env.get("MONSU_SMTP_FROM", "")).strip() or "docsamp3@proton.me"
        smtp_secure = str(env.get("MONSU_SMTP_SECURE", "")).strip().lower() in {"1", "true", "yes"}

        email_outbox_enabled = (
            str(env.get("MONSU_EMAIL_OUTBOX_ENABLED", "1")).strip().lower()
            not in {"0", "false", "no", "off"}
        )
        # Never fall back to MONSU_SERVICE_SECRET or the webhook secret: this
        # key must be the same one the web app uses to verify download links.
        download_secret = (
            str(env.get("MONSU_DOWNLOAD_SECRET", "")).strip()
            or str(env.get("ADMIN_SESSION_SECRET", "")).strip()
        )
        site_url = str(env.get("NEXT_PUBLIC_SITE_URL", "")).strip().rstrip("/")
        # Required only while outbox processing is enabled; a render-only agent
        # configured with MONSU_EMAIL_OUTBOX_ENABLED=0 needs neither value.
        if email_outbox_enabled:
            if not download_secret:
                raise AgentError("MONSU_DOWNLOAD_SECRET is not configured")
            if not site_url:
                raise AgentError("NEXT_PUBLIC_SITE_URL is not configured")
            public = urllib.parse.urlparse(site_url)
            if public.scheme not in {"http", "https"} or not public.netloc:
                raise AgentError("NEXT_PUBLIC_SITE_URL is invalid")
        return cls(
            supabase_url=supabase_url,
            supabase_service_key=supabase_key,
            storage_bucket=str(env.get("SUPABASE_STORAGE_BUCKET", "monsu-pdfs")).strip() or "monsu-pdfs",
            backend_url=backend_url,
            service_secret=service_secret,
            service_id=str(env.get("MONSU_SERVICE_ID", "monsu-web")).strip() or "monsu-web",
            poll_seconds=poll_seconds,
            lease_seconds=lease_seconds,
            worker_id=worker_id,
            generation_enabled=generation_enabled,
            generation_lease_seconds=generation_lease_seconds,
            stop_file=str(env.get("MONSU_AGENT_STOP_FILE", "")).strip(),
            smtp_host=smtp_host,
            smtp_port=smtp_port,
            smtp_user=smtp_user,
            smtp_pass=smtp_pass,
            smtp_from=smtp_from,
            smtp_secure=smtp_secure,
            email_outbox_enabled=email_outbox_enabled,
            download_secret=download_secret,
            site_url=site_url,
        )


def _positive_float(raw: Any, default: float, minimum: float) -> float:
    if raw is None or str(raw).strip() == "":
        return default
    try:
        value = float(str(raw))
    except ValueError as exc:
        raise AgentError("agent timing setting is not a number") from exc
    if value < minimum:
        raise AgentError("agent timing setting is too small")
    return value


@dataclass(frozen=True)
class HttpResponse:
    status: int
    headers: dict[str, str]
    body: bytes


Transport = Callable[[str, str, dict[str, str], bytes | None, float], HttpResponse]
SmtpSender = Callable[[AgentConfig, str, str, str], None]


def urllib_transport(
    method: str, url: str, headers: dict[str, str], body: bytes | None, timeout: float
) -> HttpResponse:
    """Default transport. HTTP error bodies are discarded, never logged."""
    request = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            return HttpResponse(
                int(response.status), dict(response.headers.items()), response.read()
            )
    except urllib.error.HTTPError as exc:
        exc.close()
        return HttpResponse(int(exc.code), {}, b"")


def _json_bytes(value: Any) -> bytes:
    return json.dumps(value, separators=(",", ":"), ensure_ascii=False).encode("utf-8")


def _first(row: Mapping[str, Any], *keys: str) -> Any:
    for key in keys:
        if key in row and row[key] is not None:
            return row[key]
    return None


def _first_row(payload: Any) -> dict[str, Any] | None:
    if isinstance(payload, list):
        return next((item for item in payload if isinstance(item, dict)), None)
    if not isinstance(payload, dict):
        return None
    for key in ("data", "job", "result"):
        nested = payload.get(key)
        if isinstance(nested, (list, dict)):
            found = _first_row(nested)
            if found is not None:
                return found
    if any(key in payload for key in ("id", "job_id", "jobId", "order_id", "orderId")):
        return payload
    return None


def _safe_code(exc: BaseException) -> str:
    if isinstance(exc, HttpError):
        return f"HTTP_{exc.status}"
    if isinstance(exc, AgentError):
        # AgentError messages are already fixed, safe codes (e.g. LOCAL_RuntimeError).
        text = str(exc)
        if CODE_PATTERN.fullmatch(text):
            return text
    if isinstance(exc, TimeoutError):
        return "TIMEOUT"
    if isinstance(exc, urllib.error.URLError):
        return "NETWORK_ERROR"
    name = type(exc).__name__
    return name[:64] if CODE_PATTERN.fullmatch(name) else "AGENT_ERROR"


def _safe_message(code: str) -> str:
    if code.startswith("HTTP_"):
        return "A dependent service returned an error status."
    if code.startswith("LOCAL_"):
        return SAFE_MESSAGES["LOCAL_RENDER_FAILED"]
    if code.startswith("GENERATION_"):
        return SAFE_MESSAGES.get(code, "The generation job could not be completed.")
    return SAFE_MESSAGES.get(code, "The render could not be completed.")


def _local_failure_code(local_job: Mapping[str, Any]) -> str:
    raw = str(_first(local_job, "errorCode", "error_code") or "")
    if CODE_PATTERN.fullmatch(raw):
        return "LOCAL_" + raw[:58]
    return "LOCAL_RENDER_FAILED"


def _utc_stamp(offset_seconds: int = 0) -> str:
    moment = datetime.now(timezone.utc) + timedelta(seconds=offset_seconds)
    return moment.strftime("%Y-%m-%dT%H:%M:%SZ")


def _base64url_digest(data: bytes) -> str:
    """Node's digest('base64url'): URL-safe alphabet, no padding."""
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def _sign_download(material: str, secret: str) -> str:
    digest = hmac.new(secret.encode("utf-8"), material.encode("utf-8"), hashlib.sha256).digest()
    return _base64url_digest(digest)


def issue_download_token(order_id: str, secret: str) -> str:
    """Mint the same token as src/lib/download.ts, at actual send time."""
    if not secret:
        raise AgentError("MONSU_DOWNLOAD_SECRET is not configured")
    if not ORDER_ID_PATTERN.fullmatch(order_id):
        raise AgentError(EMAIL_INVALID)
    expiry = str(int(time.time()) + DOWNLOAD_TOKEN_TTL_SECONDS)
    material = f"{order_id}.{expiry}"
    return f"{material}.{_sign_download(material, secret)}"


def verify_download_token(token: str, secret: str, now: int | None = None) -> str | None:
    """Mirror of download.ts verification, used by tests and local checks."""
    if not secret:
        return None
    parts = token.split(".")
    if len(parts) != 3:
        return None
    order_id, expiry, supplied = parts
    if not order_id or not expiry.isdigit():
        return None
    current = int(time.time()) if now is None else now
    if int(expiry) < current:
        return None
    material = f"{order_id}.{expiry}"
    if not hmac.compare_digest(supplied, _sign_download(material, secret)):
        return None
    return order_id


def download_url(order_id: str, settings: AgentConfig) -> str:
    token = issue_download_token(order_id, settings.download_secret)
    quoted = urllib.parse.quote(order_id, safe="")
    return f"{settings.site_url.rstrip('/')}/api/orders/{quoted}/file?token={token}"


def render_delivery_body(body: str, fresh_url: str) -> str:
    """Replace the marker and any stale tokenized URL with one fresh link."""
    rendered = body.replace(DOWNLOAD_URL_PLACEHOLDER, fresh_url)
    rendered = TOKENIZED_URL_PATTERN.sub(fresh_url, rendered)
    if fresh_url not in rendered:
        rendered = f"{rendered.rstrip()}\n\nDownload it here: {fresh_url}\n"
    return rendered


def _unverified_ssl_context() -> ssl.SSLContext:
    """Proton Bridge uses a self-signed certificate on loopback only."""
    context = ssl.create_default_context()
    context.check_hostname = False
    context.verify_mode = ssl.CERT_NONE
    return context


def smtp_send(settings: AgentConfig, to_email: str, subject: str, body: str) -> None:
    """Default SMTP client. Callers log only safe codes, never these values."""
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = settings.smtp_from
    message["To"] = to_email
    message.set_content(body)

    loopback = settings.smtp_host in LOOPBACK_HOSTS
    if settings.smtp_secure:
        context = _unverified_ssl_context() if loopback else ssl.create_default_context()
        with smtplib.SMTP_SSL(
            settings.smtp_host,
            settings.smtp_port,
            timeout=SMTP_TIMEOUT_SECONDS,
            context=context,
        ) as client:
            if settings.smtp_user and settings.smtp_pass:
                client.login(settings.smtp_user, settings.smtp_pass)
            client.send_message(message)
        return

    with smtplib.SMTP(settings.smtp_host, settings.smtp_port, timeout=SMTP_TIMEOUT_SECONDS) as client:
        if loopback:
            try:
                client.starttls(context=_unverified_ssl_context())
            except smtplib.SMTPNotSupportedError:
                # A local test relay may not offer STARTTLS; it is loopback-only.
                pass
        else:
            client.starttls(context=ssl.create_default_context())
        if settings.smtp_user and settings.smtp_pass:
            client.login(settings.smtp_user, settings.smtp_pass)
        client.send_message(message)


@dataclass(frozen=True)
class _JobInput:
    hosted_id: str
    order_id: str
    create_body: dict[str, Any]


@dataclass(frozen=True)
class _EmailInput:
    hosted_id: str
    order_id: str
    to_email: str
    subject: str
    body: str


@dataclass(frozen=True)
class _GenerationInput:
    hosted_id: str
    data_key: str
    template_key: str
    pdf_key: str | None
    prompt: str | None = None


class RenderAgent:
    """Claim, render, upload and report exactly one job at a time."""

    def __init__(
        self,
        settings: AgentConfig,
        transport: Transport | None = None,
        stop_event: threading.Event | None = None,
        smtp_sender: SmtpSender | None = None,
    ) -> None:
        self.settings = settings
        self._transport = transport or urllib_transport
        self._stop = stop_event or threading.Event()
        self._smtp_sender = smtp_sender or smtp_send
        self._generation_active = threading.Event()
        self._generation_thread: threading.Thread | None = None

    # -------------------------------------------------------------- transport
    def _request(
        self,
        method: str,
        url: str,
        headers: dict[str, str],
        body: bytes | None,
        *,
        timeout: float = CONTROL_TIMEOUT_SECONDS,
        expect_json: bool = True,
    ) -> Any:
        response = self._transport(method, url, dict(headers), body, timeout)
        if not 200 <= response.status < 300:
            raise HttpError(response.status)
        if not expect_json:
            return response.body
        if not response.body.strip():
            return None
        try:
            return json.loads(response.body)
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise AgentError("INVALID_RESPONSE") from exc

    def _supabase_headers(self, method: str, body: bytes | None) -> dict[str, str]:
        key = self.settings.supabase_service_key
        headers = {
            "apikey": key,
            "Authorization": f"Bearer {key}",
            "Accept": "application/json",
        }
        if body is not None:
            headers["Content-Type"] = "application/json"
        if method == "PATCH":
            headers["Prefer"] = "return=representation"
        return headers

    def signed_headers(self, method: str, raw_body: bytes) -> dict[str, str]:
        """Build the loopback API headers using the existing HMAC scheme."""
        timestamp = str(int(time.time()))
        return {
            "Content-Type": "application/json",
            "X-Monsu-Key": self.settings.service_id,
            "X-Monsu-Timestamp": timestamp,
            "X-Monsu-Signature": auth.sign(
                raw_body, timestamp, self.settings.service_secret
            ),
        }

    def _raise_if_stopped(self) -> None:
        if self._stop.is_set() or (
            self.settings.stop_file and Path(self.settings.stop_file).is_file()
        ):
            self._stop.set()
            raise _Shutdown()

    # ------------------------------------------------------------------- claim
    def claim(self) -> dict[str, Any] | None:
        body = _json_bytes(
            {
                "p_worker_id": self.settings.worker_id,
                "p_lease_seconds": self.settings.lease_seconds,
            }
        )
        url = f"{self.settings.rest_url}/rpc/claim_render_job"
        try:
            payload = self._request(
                "POST", url, self._supabase_headers("POST", body), body
            )
        except HttpError as exc:
            if exc.status in {400, 404, 405, 501}:
                LOGGER.info("claim RPC unavailable (HTTP %s); using REST fallback", exc.status)
                return self._claim_via_rest()
            raise
        return _first_row(payload)

    def _claim_via_rest(self) -> dict[str, Any] | None:
        """Atomic conditional update when the claim RPC is not deployed."""
        params = urllib.parse.urlencode(
            {"select": "*", "status": f"eq.{QUEUED}", "order": "created_at.asc", "limit": "1"}
        )
        rows = self._request(
            "GET",
            f"{self.settings.rest_url}/render_jobs?{params}",
            self._supabase_headers("GET", None),
            None,
        )
        row = _first_row(rows)
        if row is None:
            return None
        hosted_id = str(_first(row, "id", "job_id", "jobId") or "")
        if not hosted_id:
            raise AgentError("INVALID_JOB")

        now = _utc_stamp()
        until = _utc_stamp(self.settings.lease_seconds)
        candidates: list[dict[str, Any]] = [
            {
                "status": RUNNING,
                "claimed_at": now,
                "lease_expires_at": until,
                "worker_id": self.settings.worker_id,
            },
            {"status": RUNNING, "claimed_at": now, "lease_expires_at": until},
            {"status": RUNNING},
        ]
        base = f"{self.settings.rest_url}/render_jobs?id=eq.{urllib.parse.quote(hosted_id, safe='')}&status=eq.{QUEUED}"
        for candidate in candidates:
            body = _json_bytes(candidate)
            try:
                updated = self._request(
                    "PATCH", base, self._supabase_headers("PATCH", body), body
                )
            except HttpError as exc:
                if exc.status in {400, 404}:
                    continue
                raise
            claimed = _first_row(updated)
            if claimed is not None:
                return {**row, **claimed}
        return None

    # ------------------------------------------------------------------ render
    def _job_input(self, row: Mapping[str, Any]) -> _JobInput:
        hosted_id = str(_first(row, "id", "job_id", "jobId") or "")
        raw_payload = _first(row, "payload", "render_payload")
        if isinstance(raw_payload, str):
            try:
                raw_payload = json.loads(raw_payload)
            except json.JSONDecodeError as exc:
                raise AgentError("INVALID_JOB") from exc
        nested = raw_payload if isinstance(raw_payload, dict) else {}

        order_id = str(
            _first(row, "order_id", "orderId")
            or _first(nested, "orderId", "order_id")
            or ""
        ).strip()
        template_slug = str(
            _first(row, "template_slug", "templateSlug")
            or _first(nested, "templateSlug", "template_slug")
            or ""
        ).strip()
        fields = _first(row, "fields", "values", "form_values")
        if fields is None:
            fields = _first(nested, "fields", "values", "form_values") or {}
        line_items = _first(row, "line_items", "lineItems", "rows")
        if line_items is None:
            line_items = _first(nested, "lineItems", "line_items", "rows") or []

        if (
            not hosted_id
            or not ORDER_ID_PATTERN.fullmatch(order_id)
            or not template_slug
            or not isinstance(fields, dict)
            or not isinstance(line_items, list)
        ):
            raise AgentError("INVALID_JOB")

        return _JobInput(
            hosted_id=hosted_id,
            order_id=order_id,
            create_body={
                "orderId": order_id,
                "templateSlug": template_slug,
                "fields": fields,
                "lineItems": line_items,
            },
        )

    def _render_and_upload(self, job: _JobInput) -> str:
        self._raise_if_stopped()
        create_body = _json_bytes(job.create_body)
        created = self._request(
            "POST",
            f"{self.settings.backend_url}/internal/jobs",
            self.signed_headers("POST", create_body),
            create_body,
        )
        if not isinstance(created, dict):
            raise AgentError("INVALID_RESPONSE")
        local_id = str(created.get("jobId") or "")
        if not local_id:
            raise AgentError("INVALID_RESPONSE")

        path = f"/internal/jobs/{urllib.parse.quote(local_id, safe='')}"
        deadline = time.monotonic() + max(30.0, self.settings.lease_seconds - RENDER_MARGIN_SECONDS)
        while True:
            self._raise_if_stopped()
            status_job = self._request(
                "GET",
                f"{self.settings.backend_url}{path}",
                self.signed_headers("GET", b""),
                None,
            )
            if not isinstance(status_job, dict):
                raise AgentError("INVALID_RESPONSE")
            status = str(status_job.get("status") or "")
            if status == SUCCEEDED:
                token = str(status_job.get("fileToken") or "")
                if not token:
                    raise AgentError("INVALID_RESPONSE")
                pdf = self._download_pdf(local_id, token)
                return self._upload_pdf(job.order_id, pdf)
            if status == FAILED:
                raise AgentError(_local_failure_code(status_job))

            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise AgentError("RENDER_TIMEOUT")
            self._stop.wait(min(LOCAL_POLL_SECONDS, remaining))

    def _download_pdf(self, local_id: str, token: str) -> bytes:
        self._raise_if_stopped()
        query = urllib.parse.urlencode({"token": token})
        url = f"{self.settings.backend_url}/internal/jobs/{urllib.parse.quote(local_id, safe='')}/file?{query}"
        pdf = self._request("GET", url, {}, None, timeout=FILE_TIMEOUT_SECONDS, expect_json=False)
        if not isinstance(pdf, bytes) or not pdf.startswith(b"%PDF"):
            raise AgentError("INVALID_PDF")
        if len(pdf) > MAX_PDF_BYTES:
            raise AgentError("PDF_TOO_LARGE")
        return pdf

    def _upload_pdf(self, order_id: str, pdf: bytes) -> str:
        self._raise_if_stopped()
        object_path = f"orders/{order_id}.pdf"
        url = (
            f"{self.settings.storage_url}/object/"
            f"{urllib.parse.quote(self.settings.storage_bucket, safe='')}/"
            f"{urllib.parse.quote(object_path, safe='/')}"
        )
        headers = self._supabase_headers("POST", b"")
        headers.update({"Content-Type": "application/pdf", "x-upsert": "true"})
        self._request("POST", url, headers, pdf, timeout=FILE_TIMEOUT_SECONDS)
        return object_path

    # ----------------------------------------------------------------- updates
    def _patch_first_ok(
        self,
        table: str,
        row_id: str,
        candidates: list[dict[str, Any]],
        extra_filter: str = "",
        column: str = "id",
    ) -> bool:
        target = (
            f"{self.settings.rest_url}/{table}"
            f"?{column}=eq.{urllib.parse.quote(row_id, safe='')}{extra_filter}"
        )
        last_status = 0
        for candidate in candidates:
            body = _json_bytes(candidate)
            try:
                updated = self._request(
                    "PATCH", target, self._supabase_headers("PATCH", body), body
                )
            except HttpError as exc:
                last_status = exc.status
                if exc.status in {400, 404}:
                    continue
                raise
            if _first_row(updated) is not None:
                return True
        if last_status:
            raise HttpError(last_status)
        return False

    def _clear_claim(self, row_id: str) -> bool:
        return self._patch_first_ok(
            "render_jobs",
            row_id,
            [
                {
                    "status": QUEUED,
                    "claimed_at": None,
                    "lease_expires_at": None,
                    "worker_id": None,
                },
                {"status": QUEUED, "lease_expires_at": None},
                {"status": QUEUED},
            ],
        )

    def _report_success(self, job: _JobInput, storage_path: str) -> None:
        now = _utc_stamp()
        if not self._patch_first_ok(
            "render_jobs",
            job.hosted_id,
            [
                {
                    "status": SUCCEEDED,
                    "error_code": None,
                    "error_message": None,
                    "pdf_object_path": storage_path,
                    "completed_at": now,
                    "updated_at": now,
                },
                {
                    "status": SUCCEEDED,
                    "error_code": None,
                    "error_message": None,
                    "pdf_object_path": storage_path,
                },
                {"status": SUCCEEDED, "error_code": None, "error_message": None},
            ],
        ):
            raise AgentError("INVALID_RESPONSE")
        try:
            self._patch_first_ok(
                "orders",
                job.order_id,
                [
                    {
                        "render_status": SUCCEEDED,
                        "render_error": None,
                        "pdf_object_path": storage_path,
                        "pdf_uploaded_at": now,
                        "updated_at": now,
                    },
                    {
                        "render_status": SUCCEEDED,
                        "render_error": None,
                        "pdf_object_path": storage_path,
                    },
                    {"renderStatus": SUCCEEDED, "renderError": None, "pdfPath": storage_path},
                    {"render_status": SUCCEEDED, "render_error": None},
                    {"renderStatus": SUCCEEDED},
                ],
            )
        except Exception as exc:  # noqa: BLE001 - the PDF is already uploaded
            LOGGER.warning("order status update failed for order %s: %s", job.order_id, _safe_code(exc))

    def _report_failure(self, job: _JobInput, code: str) -> None:
        message = _safe_message(code)
        if not self._patch_first_ok(
            "render_jobs",
            job.hosted_id,
            [
                {"status": FAILED, "error_code": code, "error_message": message},
                {"status": FAILED, "errorCode": code, "errorMessage": message},
                {"status": FAILED, "error_code": code},
                {"status": FAILED},
            ],
        ):
            raise AgentError("INVALID_RESPONSE")
        try:
            self._patch_first_ok(
                "orders",
                job.order_id,
                [
                    {"render_status": FAILED, "render_error": code},
                    {"renderStatus": FAILED, "renderError": code},
                ],
            )
        except Exception as exc:  # noqa: BLE001 - the hosted job is already failed
            LOGGER.warning("order status update failed for order %s: %s", job.order_id, _safe_code(exc))

    # ------------------------------------------------------------ email outbox
    def _require_email_settings(self) -> None:
        # Only called for email outbox processing. A render-only agent never
        # needs the download signing secret or the public site origin.
        if not self.settings.download_secret:
            raise AgentError("MONSU_DOWNLOAD_SECRET is not configured")
        if not self.settings.site_url:
            raise AgentError("NEXT_PUBLIC_SITE_URL is not configured")
        public = urllib.parse.urlparse(self.settings.site_url)
        if public.scheme not in {"http", "https"} or not public.netloc:
            raise AgentError("NEXT_PUBLIC_SITE_URL is invalid")

    def claim_email(self) -> dict[str, Any] | None:
        body = _json_bytes(
            {
                "p_worker_id": self.settings.worker_id,
                "p_lease_seconds": self.settings.lease_seconds,
            }
        )
        url = f"{self.settings.rest_url}/rpc/claim_email_outbox"
        payload = self._request("POST", url, self._supabase_headers("POST", body), body)
        return _first_row(payload)

    def _email_input(self, row: Mapping[str, Any]) -> _EmailInput:
        hosted_id = str(_first(row, "id") or "")
        order_id = str(_first(row, "order_id", "orderId") or "")
        to_email = str(_first(row, "to_email", "toEmail") or "")
        subject = str(_first(row, "subject") or "")
        body = str(_first(row, "body") or "")
        if (
            not hosted_id
            or not ORDER_ID_PATTERN.fullmatch(order_id)
            or not to_email
            or not subject
            or not body
        ):
            raise AgentError(EMAIL_INVALID)
        return _EmailInput(hosted_id, order_id, to_email, subject, body)

    def _mark_email_sent(self, hosted_id: str, now: str) -> None:
        if not self._patch_first_ok(
            "email_outbox",
            hosted_id,
            [
                {
                    "status": "SENT",
                    "sent_at": now,
                    "lease_expires_at": None,
                    "last_error_code": None,
                },
                {"status": "SENT", "sent_at": now},
                {"status": "SENT"},
            ],
        ):
            raise AgentError(EMAIL_REPORT_FAILED)

    def _mark_email_failed(self, hosted_id: str, code: str) -> None:
        safe = code if CODE_PATTERN.fullmatch(code) else EMAIL_SEND_FAILED
        if not self._patch_first_ok(
            "email_outbox",
            hosted_id,
            [
                {"status": FAILED, "last_error_code": safe, "lease_expires_at": None},
                {"status": FAILED, "last_error_code": safe},
                {"status": FAILED},
            ],
        ):
            raise AgentError(EMAIL_REPORT_FAILED)

    def _mark_order_delivery_sent(self, order_id: str, now: str) -> None:
        # rowToOrder() in the web app reads `payload`, so both the JSON copy and
        # the indexed column must be updated before the download link appears.
        params = urllib.parse.urlencode(
            {"select": "id,payload", "id": f"eq.{order_id}", "limit": "1"}
        )
        rows = self._request(
            "GET",
            f"{self.settings.rest_url}/orders?{params}",
            self._supabase_headers("GET", None),
            None,
        )
        row = _first_row(rows) or {}
        raw_payload = _first(row, "payload")
        if isinstance(raw_payload, str):
            try:
                payload = json.loads(raw_payload)
            except json.JSONDecodeError:
                payload = {}
        else:
            payload = raw_payload if isinstance(raw_payload, dict) else {}
        merged = dict(payload)
        merged["id"] = order_id
        merged["deliveryEmailSentAt"] = now
        if not self._patch_first_ok(
            "orders",
            order_id,
            [
                {
                    "delivery_sent_at": now,
                    "deliveryEmailSentAt": now,
                    "payload": merged,
                    "updated_at": now,
                },
                {"delivery_sent_at": now, "payload": merged},
                {"delivery_sent_at": now},
                {"deliveryEmailSentAt": now},
            ],
        ):
            raise AgentError(EMAIL_REPORT_FAILED)

    def process_email_one(self) -> bool:
        """Claim and deliver at most one queued email. True means one was claimed."""
        self._raise_if_stopped()
        self._require_email_settings()
        row = self.claim_email()
        if row is None:
            return False
        hosted_id = str(_first(row, "id") or "")
        try:
            email = self._email_input(row)
        except AgentError as exc:
            code = _safe_code(exc)
            LOGGER.warning("claimed email was invalid: %s", code)
            if hosted_id:
                try:
                    self._mark_email_failed(hosted_id, code)
                except Exception as report_exc:  # noqa: BLE001
                    LOGGER.warning("email failure report failed: %s", _safe_code(report_exc))
            return True

        now = _utc_stamp()
        try:
            fresh_url = download_url(email.order_id, self.settings)
            sent_body = render_delivery_body(email.body, fresh_url)
            self._smtp_sender(self.settings, email.to_email, email.subject, sent_body)
            self._mark_order_delivery_sent(email.order_id, now)
            self._mark_email_sent(email.hosted_id, now)
            LOGGER.info("delivery email sent (count=1)")
        except _Shutdown:
            LOGGER.info("delivery email interrupted; releasing claim")
            try:
                self._patch_first_ok(
                    "email_outbox",
                    email.hosted_id,
                    [
                        {"status": QUEUED, "lease_expires_at": None, "last_error_code": None},
                        {"status": QUEUED, "lease_expires_at": None},
                        {"status": QUEUED},
                    ],
                )
            except Exception as exc:  # noqa: BLE001
                LOGGER.warning("email claim release failed: %s", _safe_code(exc))
        except Exception as exc:  # noqa: BLE001 - never log the exception text
            LOGGER.warning("delivery email failed: %s", _safe_code(exc))
            try:
                self._mark_email_failed(email.hosted_id, EMAIL_SEND_FAILED)
            except Exception as report_exc:  # noqa: BLE001
                LOGGER.warning("email failure report failed: %s", _safe_code(report_exc))
        return True

    # --------------------------------------------------------- generation queue
    def _upsert_rows(self, table: str, rows: list[dict[str, Any]]) -> None:
        if not rows:
            return
        body = _json_bytes(rows)
        headers = self._supabase_headers("POST", body)
        headers["Prefer"] = "resolution=merge-duplicates,return=minimal"
        self._request("POST", f"{self.settings.rest_url}/{table}", headers, body)

    def _safe_generation_log(self, message: Any) -> str:
        value = str(message or "").strip()
        value = re.sub(r"[A-Za-z]:\\[^\s]+", "[redacted]", value)
        value = re.sub(r"(?:/[^\s]+){2,}", "[redacted]", value)
        value = value.replace("\r", " ").replace("\n", " ").strip()
        return value[:800]

    def publish_generation_state(self) -> None:
        """Publish path-free options and a heartbeat on every PC sync."""
        if not self.settings.generation_enabled:
            return
        from backend_api import generation_runner

        now = _utc_stamp()
        option_rows: list[dict[str, Any]] = []
        for option in generation_runner.option_catalog():
            kind = str(option.get("kind") or "")
            key = str(option.get("key") or "")
            if kind not in {"data", "template", "pdf"} or not key:
                continue
            option_rows.append({
                "kind": kind,
                "key": key[:300],
                "label": str(option.get("label") or key)[:300],
                "available": bool(option.get("available", True)),
                "updated_at": now,
            })
        self._upsert_rows("generation_options", option_rows)
        self._upsert_rows("agent_status", [{
            "worker_id": self.settings.worker_id,
            "last_seen_at": now,
            "updated_at": now,
        }])
        self._upsert_rows("agent_status", [{
            "worker_id": self.settings.worker_id,
            "options_published_at": now,
            "updated_at": now,
        }])

    def claim_generation_job(self) -> dict[str, Any] | None:
        body = _json_bytes({
            "p_worker_id": self.settings.worker_id,
            "p_lease_seconds": self.settings.generation_lease_seconds,
        })
        url = f"{self.settings.rest_url}/rpc/claim_generation_job"
        payload = self._request("POST", url, self._supabase_headers("POST", body), body)
        return _first_row(payload)

    def _generation_input(self, row: Mapping[str, Any]) -> _GenerationInput:
        hosted_id = str(_first(row, "id", "job_id", "jobId") or "")
        data_key = str(_first(row, "data_key", "dataKey") or "")
        template_key = str(_first(row, "template_key", "templateKey") or "")
        raw_pdf = _first(row, "pdf_key", "pdfKey")
        pdf_key = str(raw_pdf).strip() if raw_pdf not in (None, "") else None
        if (
            not GENERATION_JOB_PATTERN.fullmatch(hosted_id)
            or not data_key
            or not template_key
        ):
            raise AgentError(GENERATION_INVALID)
        summary = _first(row, "summary")
        prompt = None
        if isinstance(summary, Mapping):
            raw = summary.get("naturalLanguagePrompt")
            if isinstance(raw, str) and raw.strip():
                prompt = raw.strip()[:2000]
        return _GenerationInput(hosted_id, data_key, template_key, pdf_key, prompt)

    def _generation_log(self, job_id: str, level: str, message: Any) -> None:
        body = _json_bytes({
            "job_id": job_id,
            "created_at": _utc_stamp(),
            "level": level if level in {"info", "warn", "error"} else "info",
            "message": self._safe_generation_log(message),
        })
        try:
            self._request(
                "POST",
                f"{self.settings.rest_url}/generation_job_logs",
                self._supabase_headers("POST", body),
                body,
            )
        except Exception as exc:  # noqa: BLE001 - logging must not abort a run
            LOGGER.warning("generation log write failed: %s", _safe_code(exc))

    def _set_generation_running(self, job_id: str, running: bool) -> None:
        try:
            self._patch_first_ok(
                "agent_status",
                self.settings.worker_id,
                [{
                    "generation_running_job_id": job_id if running else None,
                    "updated_at": _utc_stamp(),
                }],
                column="worker_id",
            )
        except Exception as exc:  # noqa: BLE001 - heartbeat is best effort
            LOGGER.warning("agent status update failed: %s", _safe_code(exc))

    def _renew_generation_lease(self, job_id: str, stop: threading.Event) -> None:
        interval = max(30.0, self.settings.generation_lease_seconds / 3)
        while not stop.wait(interval):
            if self._stop.is_set():
                return
            body = _json_bytes({
                "lease_expires_at": _utc_stamp(self.settings.generation_lease_seconds),
                "updated_at": _utc_stamp(),
            })
            try:
                self._request(
                    "PATCH",
                    f"{self.settings.rest_url}/generation_jobs?id=eq.{urllib.parse.quote(job_id, safe='')}",
                    self._supabase_headers("PATCH", body),
                    body,
                )
            except Exception as exc:  # noqa: BLE001 - the next renewal can recover
                LOGGER.warning("generation lease renewal failed: %s", _safe_code(exc))

    @staticmethod
    def _data_object_prefix(key: str) -> str:
        """Mirror the browser upload prefix in src/lib/generation.ts."""
        slug = re.sub(r"[^a-z0-9]+", "-", key.lower()).strip("-")[:60] or "file"
        digest = hashlib.sha256(key.encode("utf-8")).hexdigest()[:8]
        return f"generation-data/{slug}-{digest}"

    def _stage_uploaded_data(self, key: str | None) -> bool:
        """Replace a bundled guiding file with an admin upload, when one exists."""
        if not key:
            return False
        from backend_api import generation_runner

        prefix = self._data_object_prefix(key)
        body = _json_bytes({"prefix": prefix, "search": "", "limit": 20, "offset": 0})
        list_url = (
            f"{self.settings.storage_url}/object/list/"
            f"{urllib.parse.quote(self.settings.storage_bucket, safe='')}"
        )
        payload = self._request(
            "POST", list_url, self._supabase_headers("POST", body), body
        )
        if not isinstance(payload, list):
            return False
        expected = f"data{Path(key).suffix.lower()}"
        entries = [
            item
            for item in payload
            if isinstance(item, dict)
            and str(item.get("name") or "").startswith("data")
        ]
        entry = next(
            (item for item in entries if str(item.get("name") or "") == expected),
            entries[0] if entries else None,
        )
        if entry is None:
            return False

        name = str(entry.get("name") or "")
        object_path = f"{prefix}/{name}"
        download_url = (
            f"{self.settings.storage_url}/object/"
            f"{urllib.parse.quote(self.settings.storage_bucket, safe='')}/"
            f"{urllib.parse.quote(object_path, safe='/')}"
        )
        data = self._request(
            "GET",
            download_url,
            self._supabase_headers("GET", None),
            None,
            timeout=FILE_TIMEOUT_SECONDS,
            expect_json=False,
        )
        if not data:
            return False
        if len(data) > MAX_GENERATION_FILE_BYTES:
            raise AgentError(GENERATION_UPLOAD_FAILED)

        destination = Path(generation_runner.DATA) / key
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_bytes(data)
        return True

    def _stage_pdf_layouts(self) -> bool:
        """Download admin-managed PDF page ranges, when present."""
        object_path = "generation-config/pdf_layouts.json"
        download_url = (
            f"{self.settings.storage_url}/object/"
            f"{urllib.parse.quote(self.settings.storage_bucket, safe='')}/"
            f"{urllib.parse.quote(object_path, safe='/')}"
        )
        try:
            data = self._request(
                "GET",
                download_url,
                self._supabase_headers("GET", None),
                None,
                timeout=FILE_TIMEOUT_SECONDS,
                expect_json=False,
            )
        except HttpError as exc:
            if exc.status in {400, 404}:
                return False
            raise
        if not data or len(data) > 2_000_000:
            return False
        try:
            parsed = json.loads(data.decode("utf-8"))
        except Exception:
            return False
        plans = parsed.get("plans") if isinstance(parsed, dict) else None
        if not isinstance(plans, dict) or not plans:
            return False
        destination = Path(__file__).resolve().parent.parent / "pdf_layouts.json"
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_bytes(
            (json.dumps({"version": 1, "plans": plans}, indent=2, ensure_ascii=False) + "\n").encode("utf-8")
        )
        return True

    def _upload_generation_outputs(
        self, job_id: str, outputs: list[Mapping[str, Any]]
    ) -> list[dict[str, Any]]:
        from backend_api import generation_runner

        root = Path(generation_runner.OUT)
        manifest: list[dict[str, Any]] = []
        for entry in outputs:
            relative = str(entry.get("relativePath") or "")
            name = str(entry.get("name") or "")
            kind = "pdf" if entry.get("kind") == "pdf" else "ods"
            if not relative or not name:
                continue
            local = Path(relative)
            if local.is_absolute() or local.drive or ".." in local.parts:
                continue
            candidate = root / local
            if not candidate.is_file():
                continue
            payload = candidate.read_bytes()
            if not payload or len(payload) > MAX_GENERATION_FILE_BYTES:
                raise AgentError(GENERATION_UPLOAD_FAILED)

            safe = re.sub(r'[\\/:*?"<>|\r\n]+', "-", name).lstrip(". ").strip()[:150]
            if not safe:
                safe = f"output.{'pdf' if kind == 'pdf' else 'ods'}"
            if not Path(safe).suffix:
                safe += ".pdf" if kind == "pdf" else ".ods"
            object_id = f"out-{uuid.uuid4().hex[:16]}"
            object_path = f"generation/{job_id}/{object_id}/{safe}"
            url = (
                f"{self.settings.storage_url}/object/"
                f"{urllib.parse.quote(self.settings.storage_bucket, safe='')}/"
                f"{urllib.parse.quote(object_path, safe='/')}"
            )
            headers = self._supabase_headers("POST", b"")
            headers.update({
                "Content-Type": "application/pdf" if kind == "pdf"
                else "application/vnd.oasis.opendocument.spreadsheet",
                "x-upsert": "true",
            })
            self._request("POST", url, headers, payload, timeout=FILE_TIMEOUT_SECONDS)
            manifest.append({
                "id": object_id,
                "name": safe,
                "kind": kind,
                "objectPath": object_path,
                "size": len(payload),
            })
        return manifest

    def _report_generation_success(
        self,
        job_id: str,
        summary: dict[str, Any],
        manifest: list[dict[str, Any]],
        resolved_keys: Mapping[str, Any] | None = None,
    ) -> None:
        body: dict[str, Any] = {
            "status": SUCCEEDED,
            "error_code": None,
            "summary": summary,
            "manifest": manifest,
            "lease_expires_at": None,
            "completed_at": _utc_stamp(),
            "updated_at": _utc_stamp(),
        }
        if resolved_keys:
            body["data_key"] = resolved_keys.get("data_key")
            body["template_key"] = resolved_keys.get("template_key")
            body["pdf_key"] = resolved_keys.get("pdf_key")
        encoded = _json_bytes(body)
        updated = self._request(
            "PATCH",
            f"{self.settings.rest_url}/generation_jobs?id=eq.{urllib.parse.quote(job_id, safe='')}",
            self._supabase_headers("PATCH", encoded),
            encoded,
        )
        if _first_row(updated) is None:
            raise AgentError(GENERATION_REPORT_FAILED)

    def _report_generation_failure(self, job_id: str, code: str) -> None:
        safe = code if CODE_PATTERN.fullmatch(code) else GENERATION_FAILED
        body = _json_bytes({
            "status": FAILED,
            "error_code": safe,
            "lease_expires_at": None,
            "completed_at": _utc_stamp(),
            "updated_at": _utc_stamp(),
        })
        self._request(
            "PATCH",
            f"{self.settings.rest_url}/generation_jobs?id=eq.{urllib.parse.quote(job_id, safe='')}",
            self._supabase_headers("PATCH", body),
            body,
        )

    def _clear_generation_claim(self, job_id: str) -> None:
        body = _json_bytes({
            "status": QUEUED,
            "claimed_at": None,
            "lease_expires_at": None,
            "worker_id": None,
        })
        self._request(
            "PATCH",
            f"{self.settings.rest_url}/generation_jobs?id=eq.{urllib.parse.quote(job_id, safe='')}&status=eq.{RUNNING}",
            self._supabase_headers("PATCH", body),
            body,
        )

    def _run_generation_worker(self, job: _GenerationInput) -> None:
        lease_stop = threading.Event()
        renewer = threading.Thread(
            target=self._renew_generation_lease,
            args=(job.hosted_id, lease_stop),
            daemon=True,
            name="monsu-generation-lease",
        )
        renewer.start()
        terminal = False
        try:
            from backend_api import generation_runner

            data_key, template_key, pdf_key = job.data_key, job.template_key, job.pdf_key
            prompt_notes: list[str] = []
            if job.prompt:
                try:
                    data_key, template_key, pdf_key, prompt_notes = generation_runner.apply_prompt(
                        job.prompt, data_key, template_key, pdf_key
                    )
                except Exception as exc:  # noqa: BLE001 - keep the original request
                    LOGGER.warning("prompt interpretation failed: %s", _safe_code(exc))
                if prompt_notes:
                    for note in prompt_notes:
                        self._generation_log(job.hosted_id, "info", f"Prompt applied: {note}")
                else:
                    self._generation_log(
                        job.hosted_id,
                        "info",
                        "Prompt stored; no recognised runner change was requested.",
                    )

            try:
                # Admin uploads win over the files baked into the image.
                if self._stage_uploaded_data(data_key):
                    self._generation_log(
                        job.hosted_id, "info", "Using admin-uploaded guiding data file"
                    )
                if self._stage_uploaded_data(pdf_key):
                    self._generation_log(
                        job.hosted_id, "info", "Using admin-uploaded optional PDF"
                    )
                if self._stage_pdf_layouts():
                    self._generation_log(
                        job.hosted_id, "info", "Using admin-saved PDF page ranges"
                    )
            except Exception as exc:  # noqa: BLE001 - fall back to bundled files
                LOGGER.warning("guiding data staging failed: %s", _safe_code(exc))

            result = generation_runner.run_generation(
                data_key=data_key,
                template_key=template_key,
                pdf_key=pdf_key,
                log=lambda message: self._generation_log(job.hosted_id, "info", message),
                export_pdfs=True,
            )
            manifest = self._upload_generation_outputs(job.hosted_id, result.outputs)
            summary = dict(result.summary)
            if job.prompt:
                summary["naturalLanguagePrompt"] = job.prompt
                summary["promptApplied"] = prompt_notes
            self._report_generation_success(
                job.hosted_id,
                summary,
                manifest,
                {
                    "data_key": data_key,
                    "template_key": template_key,
                    "pdf_key": pdf_key,
                },
            )
            terminal = True
            LOGGER.info("generation job %s succeeded", job.hosted_id)
        except _Shutdown:
            LOGGER.info("generation job %s interrupted", job.hosted_id)
        except Exception as exc:  # noqa: BLE001 - only a fixed code crosses the boundary
            code = (
                GENERATION_INVALID
                if type(exc).__name__ == "GenerationInputError"
                else GENERATION_FAILED
            )
            LOGGER.warning("generation job %s failed: %s", job.hosted_id, code)
            self._generation_log(job.hosted_id, "error", _safe_message(code))
            try:
                self._report_generation_failure(job.hosted_id, code)
                terminal = True
            except Exception as report_exc:  # noqa: BLE001
                LOGGER.warning("generation failure report failed: %s", _safe_code(report_exc))
        finally:
            lease_stop.set()
            try:
                if not terminal:
                    self._clear_generation_claim(job.hosted_id)
            except Exception as exc:  # noqa: BLE001
                LOGGER.warning("generation claim release failed: %s", _safe_code(exc))
            self._set_generation_running(job.hosted_id, False)
            self._generation_active.clear()

    def process_generation_one(self) -> bool:
        """Claim at most one generation job and run it off the poll thread."""
        if not self.settings.generation_enabled or self._generation_active.is_set():
            return False
        self._raise_if_stopped()
        row = self.claim_generation_job()
        if row is None:
            return False
        try:
            job = self._generation_input(row)
        except AgentError as exc:
            code = _safe_code(exc)
            hosted_id = str(_first(row, "id") or "")
            LOGGER.warning("invalid claimed generation job: %s", code)
            if GENERATION_JOB_PATTERN.fullmatch(hosted_id):
                try:
                    self._report_generation_failure(hosted_id, code)
                except Exception as report_exc:  # noqa: BLE001
                    LOGGER.warning("generation failure report failed: %s", _safe_code(report_exc))
            return True

        self._generation_active.set()
        self._set_generation_running(job.hosted_id, True)
        thread = threading.Thread(
            target=self._run_generation_worker,
            args=(job,),
            daemon=True,
            name="monsu-generation-worker",
        )
        self._generation_thread = thread
        thread.start()
        return True

    # -------------------------------------------------------------------- loop
    def process_one(self) -> bool:
        """Claim and finish at most one job. True means a job was claimed."""
        self._raise_if_stopped()
        row = self.claim()
        if row is None:
            return False
        try:
            job = self._job_input(row)
        except AgentError as exc:
            LOGGER.warning("invalid claimed job: %s", _safe_code(exc))
            return True

        terminal_reported = False
        try:
            storage_path = self._render_and_upload(job)
            self._report_success(job, storage_path)
            terminal_reported = True
            LOGGER.info("job %s for order %s succeeded", job.hosted_id, job.order_id)
        except _Shutdown:
            LOGGER.info("job %s interrupted; releasing claim", job.hosted_id)
        except Exception as exc:  # noqa: BLE001 - report a safe code, never the exception text
            code = _safe_code(exc)
            LOGGER.warning(
                "job %s for order %s failed: %s", job.hosted_id, job.order_id, code
            )
            try:
                self._report_failure(job, code)
                terminal_reported = True
            except Exception as report_exc:  # noqa: BLE001
                LOGGER.warning(
                    "could not report failure for job %s: %s",
                    job.hosted_id,
                    _safe_code(report_exc),
                )
        finally:
            if not terminal_reported:
                try:
                    self._clear_claim(job.hosted_id)
                except Exception as exc:  # noqa: BLE001
                    LOGGER.warning(
                        "could not release job %s: %s", job.hosted_id, _safe_code(exc)
                    )
        return True

    def run(self, once: bool = False) -> None:
        LOGGER.info("render agent started (worker %s)", self.settings.worker_id)
        while not self._stop.is_set():
            if self.settings.generation_enabled:
                try:
                    self.publish_generation_state()
                except Exception as exc:  # noqa: BLE001 - never block render/email work
                    LOGGER.warning("generation publish failed: %s", _safe_code(exc))
            try:
                worked = self.process_one()
                if not worked and self.settings.email_outbox_enabled:
                    # Renders take priority; an idle cycle delivers one email.
                    worked = self.process_email_one()
                generation_claimed = self.process_generation_one()
            except _Shutdown:
                break
            except Exception as exc:  # noqa: BLE001 - keep polling after transient errors
                LOGGER.warning("poll cycle failed: %s", _safe_code(exc))
                worked = False
                generation_claimed = False
            if once:
                if generation_claimed and self._generation_thread is not None:
                    self._generation_thread.join()
                break
            if not worked and not generation_claimed:
                self._stop.wait(self.settings.poll_seconds)
            elif self._generation_active.is_set():
                # Keep polling render/email work without claiming a second
                # generation job while the long-running worker is active.
                self._stop.wait(min(self.settings.poll_seconds, 30.0))
        # A stop request must never cut a generation run in half: keep the
        # process alive until its worker has released the job and reported.
        thread = self._generation_thread
        if (
            thread is not None
            and thread.is_alive()
            and thread is not threading.current_thread()
        ):
            LOGGER.info("waiting for the active generation job to finish")
            thread.join()
        LOGGER.info("render agent stopped")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Poll hosted render jobs on this PC")
    parser.add_argument("--once", action="store_true", help="process at most one job and exit")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
    )
    stop = threading.Event()

    def request_stop(_signum: int, _frame: Any) -> None:
        stop.set()

    for signal_name in ("SIGINT", "SIGTERM"):
        try:
            signal.signal(getattr(signal, signal_name), request_stop)
        except (AttributeError, ValueError, OSError):
            pass

    try:
        settings = AgentConfig.from_env()
    except AgentError as exc:
        # Configuration messages contain variable names, never secret values.
        LOGGER.error("render agent configuration error: %s", exc)
        return 2

    RenderAgent(settings, stop_event=stop).run(once=args.once)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
