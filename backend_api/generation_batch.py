"""One-shot cloud queue drainer for GitHub Actions.

GitHub's hosted runner is used instead of the free Render instance for bulk
generation: it has more memory, a longer time limit, and no cold-start or
spin-down behaviour. It drains every QUEUED ``generation_jobs`` row and exits.

The workflow is triggered by the admin UI (``workflow_dispatch``) and by a
low-frequency schedule as a safety net. Queue claims, leases, uploads and safe
logs are all reused from :mod:`backend_api.render_agent`.
"""
from __future__ import annotations

import os
import sys
import time

from .generation_worker import _build_agent


def _max_seconds() -> float:
    try:
        value = float(os.environ.get("MONSU_GENERATION_MAX_SECONDS", "") or 21_000)
    except ValueError:
        return 21_000.0
    return max(60.0, value)


def main() -> int:
    agent = _build_agent()
    if agent is None:
        print("Generation runner is not configured (Supabase credentials missing).")
        return 2

    deadline = time.monotonic() + _max_seconds()
    processed = 0
    try:
        agent.publish_generation_state()
    except Exception as exc:  # noqa: BLE001 - the run can still process jobs
        print(f"Could not publish generator state: {type(exc).__name__}")

    while time.monotonic() < deadline:
        try:
            claimed = agent.process_generation_one()
        except Exception as exc:  # noqa: BLE001 - transient network errors
            print(f"Queue poll failed: {type(exc).__name__}")
            time.sleep(10)
            continue
        if not claimed:
            break
        processed += 1
        # process_generation_one() starts the job on a worker thread; wait for
        # it before claiming the next row so one runner never runs two jobs.
        while agent._generation_active.is_set():  # noqa: SLF001 - same package
            if time.monotonic() >= deadline:
                print("Time limit reached while a job was still running.")
                return 0
            time.sleep(2)

    print(f"Generation runner finished: {processed} job(s) processed.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
