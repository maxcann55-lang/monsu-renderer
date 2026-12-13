"""Pytest bootstrap for the private backend tests."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

# Isolate every test run from real customer output and from the live manifest.
OUT = Path(tempfile.mkdtemp(prefix="monsu-backend-tests-"))
os.environ["MONSU_OUT"] = str(OUT)
os.environ.setdefault("MONSU_SERVICE_SECRET", "test-service-secret")

soffice = shutil.which("soffice") or shutil.which("soffice.com")
if not soffice:
    for candidate in (
        Path(r"C:\Program Files\LibreOffice\program\soffice.com"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.com"),
    ):
        if candidate.exists():
            soffice = str(candidate)
            break
if soffice:
    os.environ.setdefault("MONSU_SOFFICE", soffice)
