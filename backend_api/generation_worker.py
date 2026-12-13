"""Cloud generation worker.

Drains the hosted ``generation_jobs`` queue from inside the renderer
container, so the admin "Statement generator" works with no PC online.

The worker reuses the proven PC-agent queue code in :mod:`backend_api.render_agent`
(claim RPC, lease renewal, private uploads, safe logs). It is opt-in: it only
starts when a Supabase URL and service-role key are present, and
``MONSU_GENERATION_ENABLED`` is not explicitly disabled.

Environment:
    SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY, SUPABASE_STORAGE_BUCKET
    MONSU_GENERATION_ENABLED=1
    MONSU_GENERATION_POLL_SECONDS=10
    MONSU_GENERATION_LEASE_SECONDS=3600
    MONSU_AGENT_WORKER_ID=renderer-cloud

The container has no inbound route for the queue itself; the Next.js admin
wakes it with ``POST /internal/generation/wake`` (or any ``/health`` hit).
"""
from __future__ import annotations

import logging
import os
import threading
import time

from .render_agent import AgentConfig, RenderAgent, _safe_code

LOGGER = logging.getLogger("monsu.generation_worker")

_START_LOCK = threading.Lock()
_STARTED = False
_STOP = threading.Event()
_THREAD: threading.Thread | None = None

DEFAULT_POLL_SECONDS = 10.0
PUBLISH_INTERVAL_SECONDS = 300.0


def _truthy(raw: str | None, default: bool = True) -> bool:
    if raw is None or raw.strip() == "":
        return default
    return raw.strip().lower() not in {"0", "false", "no", "off"}


def _poll_seconds() -> float:
    try:
        value = float(os.environ.get("MONSU_GENERATION_POLL_SECONDS", "") or DEFAULT_POLL_SECONDS)
    except ValueError:
        return DEFAULT_POLL_SECONDS
    return max(3.0, min(value, 120.0))


def enabled() -> bool:
    """True when this container is allowed and able to drain the queue."""
    if not _truthy(os.environ.get("MONSU_GENERATION_ENABLED"), True):
        return False
    return bool(os.environ.get("SUPABASE_URL", "").strip()) and bool(
        os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "").strip()
    )


def _build_agent() -> RenderAgent | None:
    if not enabled():
        return None
    # The queue worker never sends email and never calls a loopback renderer,
    # so neutralise the PC-agent-only requirements before parsing the config.
    overrides = {
        "MONSU_EMAIL_OUTBOX_ENABLED": "0",
        "MONSU_BACKEND_URL": os.environ.get("MONSU_BACKEND_URL", "http://127.0.0.1:8080"),
        "MONSU_AGENT_WORKER_ID": os.environ.get("MONSU_AGENT_WORKER_ID", "renderer-cloud"),
    }
    env = dict(os.environ)
    for key, value in overrides.items():
        env.setdefault(key, value)
    try:
        return RenderAgent(AgentConfig.from_env(env))
    except Exception as exc:  # noqa: BLE001 - a bad config must not kill the API
        LOGGER.warning("cloud generation worker disabled: %s", _safe_code(exc))
        return None


def _loop() -> None:
    agent = _build_agent()
    if agent is None:
        LOGGER.info("cloud generation worker not configured; queue left to the PC agent")
        return

    poll = _poll_seconds()
    last_publish = 0.0
    LOGGER.info("cloud generation worker started")
    while not _STOP.is_set():
        now = time.monotonic()
        if now - last_publish >= PUBLISH_INTERVAL_SECONDS:
            try:
                agent.publish_generation_state()
                last_publish = now
            except Exception as exc:  # noqa: BLE001 - heartbeat is best effort
                LOGGER.warning("generation state publish failed: %s", _safe_code(exc))
        try:
            # Claims at most one job and runs it on the agent's own thread.
            agent.process_generation_one()
        except Exception as exc:  # noqa: BLE001 - keep polling
            LOGGER.warning("generation poll failed: %s", _safe_code(exc))
        _STOP.wait(poll)
    LOGGER.info("cloud generation worker stopped")


def start() -> None:
    """Start the worker once per process. Safe to call from FastAPI lifespan."""
    global _STARTED, _THREAD
    with _START_LOCK:
        if _STARTED:
            return
        _STARTED = True
        _STOP.clear()
        _THREAD = threading.Thread(
            target=_loop,
            name="monsu-cloud-generation",
            daemon=True,
        )
        _THREAD.start()


def stop() -> None:
    """Signal the worker to stop (used by tests and graceful shutdowns)."""
    _STOP.set()
