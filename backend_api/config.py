"""Configuration for the private backend API.

Reuses the existing backend ``paths`` module so environment overrides
(``MONSU_ROOT``, ``MONSU_DATA``, ``MONSU_OUT``, ``MONSU_TEMPLATES``) keep working.
All secrets come from the environment; nothing is hard-coded.
"""
from __future__ import annotations

import os
from pathlib import Path

import paths


def _load_local_env() -> None:
    """Read the ignored backend .env without adding a dependency.

    Real environment variables always win, so Windows Task Scheduler or a
    service manager can override the file when needed.
    """
    env_path = Path(paths.ROOT) / ".env"
    if not env_path.is_file():
        return
    for line in env_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


_load_local_env()

ROOT = Path(paths.ROOT)
DATA_DIR = Path(paths.DATA)
OUT_DIR = Path(paths.OUT)
TEMPLATES_DIR = Path(paths.TEMPLATES)

WEB_OUT_DIR = OUT_DIR / "WebOrders"
JOBS_DB = WEB_OUT_DIR / "jobs.sqlite3"

SIGNATURE_TTL_SECONDS = 300
FILE_TOKEN_TTL_SECONDS = 15 * 60
POLL_INTERVAL_SECONDS = 1.0


def service_secret() -> str:
    secret = os.environ.get("MONSU_SERVICE_SECRET", "").strip()
    if not secret:
        raise RuntimeError("MONSU_SERVICE_SECRET is not configured")
    return secret


# Email is sent from the web app (see src/lib/mail.ts). These values are here
# only so the backend can send a minimal operator alert when a render fails.
SMTP_HOST = os.environ.get("MONSU_SMTP_HOST", "127.0.0.1")
SMTP_PORT = int(os.environ.get("MONSU_SMTP_PORT", "1025"))
SMTP_USER = os.environ.get("MONSU_SMTP_USER", "").strip()
SMTP_PASS = os.environ.get("MONSU_SMTP_PASS", "").strip()
SMTP_FROM = os.environ.get("MONSU_SMTP_FROM", "").strip() or SMTP_USER or "noreply@localhost"
OPERATOR_EMAIL = os.environ.get("MONSU_OPERATOR_EMAIL", "").strip() or SMTP_FROM
SMTP_USE_TLS = os.environ.get("MONSU_SMTP_TLS", "0").strip().lower() in {"1", "true", "yes"}
