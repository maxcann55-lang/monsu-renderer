"""Private FastAPI service. Run with:

    uvicorn backend_api.app:app --host 127.0.0.1 --port 8000

It must never be bound to a public interface.
"""
from __future__ import annotations

import os
import re
from contextlib import asynccontextmanager
from typing import Any

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse

from . import auth, config, generation_worker, jobs, registry


@asynccontextmanager
async def lifespan(_: FastAPI):
    jobs.start_worker()
    generation_worker.start()
    yield
    generation_worker.stop()


app = FastAPI(
    title="Monsu private document API",
    docs_url=None,
    redoc_url=None,
    openapi_url=None,
    lifespan=lifespan,
)

ORDER_ID_PATTERN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]{3,63}$")


def _secret() -> str:
    try:
        return config.service_secret()
    except RuntimeError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


async def _authenticate(request: Request) -> None:
    secret = _secret()
    expected_key = os.environ.get("MONSU_SERVICE_ID", "monsu-web").strip() or "monsu-web"
    key = request.headers.get("x-monsu-key", "")
    timestamp = request.headers.get("x-monsu-timestamp", "")
    signature = request.headers.get("x-monsu-signature", "")
    raw_body = await request.body()
    if key != expected_key or not auth.verify(raw_body, timestamp, signature, secret):
        raise HTTPException(status_code=401, detail="Unauthorized")


@app.get("/health")
async def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/internal/generation/wake")
async def wake_generation(request: Request) -> dict[str, str]:
    """Wake the free container so its background generation worker can poll.

    The worker itself lives in ``generation_worker``; this route only exists so
    the admin UI (on Vercel) can generate inbound traffic after a cold start.
    """
    await _authenticate(request)
    return {"status": "ok", "worker": "awake" if generation_worker.enabled() else "disabled"}


@app.post("/internal/jobs")
async def create_job(request: Request) -> dict[str, Any]:
    await _authenticate(request)
    body: dict[str, Any] = await request.json()
    order_id = str(body.get("orderId", "")).strip()
    slug = str(body.get("templateSlug", "")).strip()
    fields = body.get("fields")
    line_items = body.get("lineItems", [])

    if not ORDER_ID_PATTERN.fullmatch(order_id):
        raise HTTPException(status_code=400, detail="Invalid order ID")
    if not registry.is_allowed(slug):
        raise HTTPException(status_code=400, detail="Unknown template")
    if not isinstance(fields, dict):
        raise HTTPException(status_code=400, detail="fields must be an object")
    if not isinstance(line_items, list) or len(line_items) > 500:
        raise HTTPException(status_code=400, detail="lineItems must be an array of at most 500 rows")

    return jobs.enqueue(order_id, slug, fields, line_items)


@app.get("/internal/jobs/{job_id}")
async def job_status(job_id: str, request: Request) -> dict[str, Any]:
    await _authenticate(request)
    job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job not found")
    if job["status"] == jobs.SUCCEEDED:
        job["fileToken"] = auth.issue_file_token(job_id)
    return job


@app.get("/internal/jobs/{job_id}/file")
async def job_file(job_id: str, token: str = "") -> FileResponse:
    resolved = auth.verify_file_token(token)
    if not resolved or resolved != job_id:
        raise HTTPException(status_code=401, detail="Invalid or expired token")
    path = jobs.file_path(job_id)
    if not path or not path.is_file():
        raise HTTPException(status_code=404, detail="File not ready")
    return FileResponse(path, media_type="application/pdf", filename=f"{job_id}.pdf")


@app.post("/internal/jobs/reconcile")
async def reconcile(request: Request) -> dict[str, Any]:
    await _authenticate(request)
    active = jobs.list_active()
    return {"checked": len(active), "jobs": active}


@app.post("/internal/jobs/{order_id}/retry")
async def retry_job(order_id: str, request: Request) -> JSONResponse:
    await _authenticate(request)
    job = jobs.retry(order_id)
    if not job:
        raise HTTPException(status_code=404, detail="No job for that order")
    return JSONResponse(job)
