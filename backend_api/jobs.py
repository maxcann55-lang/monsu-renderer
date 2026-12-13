"""Persistent, single-worker render queue.

SQLite is used so jobs survive a service restart. One worker thread drains the
queue because pdf_export already serialises LibreOffice with its own lock.
"""
from __future__ import annotations

import json
import sqlite3
import threading
import time
import uuid
from pathlib import Path
from typing import Any

from . import adapter, config, notify

QUEUED = "QUEUED"
RUNNING = "RUNNING"
SUCCEEDED = "SUCCEEDED"
FAILED = "FAILED"
ACTIVE = (QUEUED, RUNNING)


def _connection() -> sqlite3.Connection:
    connection = sqlite3.connect(str(config.JOBS_DB), timeout=30)
    connection.row_factory = sqlite3.Row
    return connection


def init_db() -> None:
    config.WEB_OUT_DIR.mkdir(parents=True, exist_ok=True)
    with _connection() as connection:
        connection.execute("PRAGMA journal_mode=WAL")
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS jobs (
                id            TEXT PRIMARY KEY,
                order_id      TEXT NOT NULL UNIQUE,
                template_slug TEXT NOT NULL,
                payload       TEXT NOT NULL,
                status        TEXT NOT NULL,
                error_code    TEXT,
                error_message TEXT,
                file_path     TEXT,
                created_at    TEXT NOT NULL,
                updated_at    TEXT NOT NULL
            )
            """
        )
        connection.execute(
            "CREATE INDEX IF NOT EXISTS idx_jobs_status ON jobs(status, created_at)"
        )


def _now() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())


def _row_to_dict(row: sqlite3.Row) -> dict[str, Any]:
    return {
        "jobId": row["id"],
        "orderId": row["order_id"],
        "templateSlug": row["template_slug"],
        "status": row["status"],
        "errorCode": row["error_code"],
        "errorMessage": row["error_message"],
        "createdAt": row["created_at"],
        "updatedAt": row["updated_at"],
        "hasFile": bool(row["file_path"]),
    }


def enqueue(
    order_id: str, template_slug: str, fields: dict[str, Any], line_items: list[dict[str, Any]]
) -> dict[str, Any]:
    """Idempotent by order ID: repeat calls return the existing job."""
    init_db()
    existing = get_by_order(order_id)
    if existing:
        return existing

    job_id = "job_" + uuid.uuid4().hex[:16]
    payload = json.dumps(
        {
            "orderId": order_id,
            "templateSlug": template_slug,
            "fields": fields,
            "lineItems": line_items,
        },
        ensure_ascii=False,
    )
    now = _now()
    with _connection() as connection:
        connection.execute(
            """
            INSERT INTO jobs (id, order_id, template_slug, payload, status, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (job_id, order_id, template_slug, payload, QUEUED, now, now),
        )
    return get(job_id) or {"jobId": job_id, "orderId": order_id, "status": QUEUED}


def get(job_id: str) -> dict[str, Any] | None:
    init_db()
    with _connection() as connection:
        row = connection.execute("SELECT * FROM jobs WHERE id = ?", (job_id,)).fetchone()
    return _row_to_dict(row) if row else None


def get_by_order(order_id: str) -> dict[str, Any] | None:
    init_db()
    with _connection() as connection:
        row = connection.execute("SELECT * FROM jobs WHERE order_id = ?", (order_id,)).fetchone()
    return _row_to_dict(row) if row else None


def list_active() -> list[dict[str, Any]]:
    init_db()
    with _connection() as connection:
        rows = connection.execute(
            "SELECT * FROM jobs WHERE status IN (?, ?) ORDER BY created_at", ACTIVE
        ).fetchall()
    return [_row_to_dict(row) for row in rows]


def _payload(job_id: str) -> dict[str, Any]:
    with _connection() as connection:
        row = connection.execute("SELECT payload FROM jobs WHERE id = ?", (job_id,)).fetchone()
    return json.loads(row["payload"]) if row else {}


def _set(job_id: str, **values: Any) -> None:
    if not values:
        return
    values["updated_at"] = _now()
    assignments = ", ".join(f"{key} = ?" for key in values)
    with _connection() as connection:
        connection.execute(
            f"UPDATE jobs SET {assignments} WHERE id = ?", (*values.values(), job_id)
        )


def mark_running(job_id: str) -> None:
    _set(job_id, status=RUNNING)


def mark_succeeded(job_id: str, file_path: Path) -> None:
    _set(job_id, status=SUCCEEDED, file_path=str(file_path), error_code=None, error_message=None)


def mark_failed(job_id: str, code: str, message: str) -> None:
    _set(job_id, status=FAILED, error_code=code, error_message=message[:500])


def file_path(job_id: str) -> Path | None:
    with _connection() as connection:
        row = connection.execute("SELECT file_path FROM jobs WHERE id = ?", (job_id,)).fetchone()
    return Path(row["file_path"]) if row and row["file_path"] else None


def retry(order_id: str) -> dict[str, Any] | None:
    """Clear a failed job so the worker picks it up again."""
    init_db()
    with _connection() as connection:
        connection.execute(
            "UPDATE jobs SET status = ?, error_code = NULL, error_message = NULL, "
            "file_path = NULL, updated_at = ? WHERE order_id = ? AND status = ?",
            (QUEUED, _now(), order_id, FAILED),
        )
    return get_by_order(order_id)


def _process(job: dict[str, Any]) -> None:
    job_id = job["jobId"]
    mark_running(job_id)
    try:
        output = adapter.render(_payload(job_id))
        mark_succeeded(job_id, output)
    except Exception as exc:  # noqa: BLE001 - operator needs the error code
        code = type(exc).__name__
        message = str(exc)
        mark_failed(job_id, code, message)
        notify.operator_failure(job["orderId"], code)


def _loop() -> None:
    while True:
        try:
            with _connection() as connection:
                row = connection.execute(
                    "SELECT id, order_id FROM jobs WHERE status = ? ORDER BY created_at LIMIT 1",
                    (QUEUED,),
                ).fetchone()
            if row:
                _process({"jobId": row["id"], "orderId": row["order_id"]})
            else:
                time.sleep(config.POLL_INTERVAL_SECONDS)
        except Exception:  # noqa: BLE001 - keep the worker alive
            time.sleep(config.POLL_INTERVAL_SECONDS)


_worker_started = False
_worker_lock = threading.Lock()


def start_worker() -> None:
    global _worker_started
    with _worker_lock:
        if _worker_started:
            return
        init_db()
        threading.Thread(target=_loop, name="monsu-render-worker", daemon=True).start()
        _worker_started = True
