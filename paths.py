"""Canonical project paths, overridable with environment variables.

Every module reads its directories from here instead of hard-coding the
developer's home directory.  This keeps the app portable and lets the test
suite run the pipeline against a temporary data/output tree.

Environment variables
---------------------
MONSU_ROOT       project root            (default: this file's folder)
MONSU_DATA       input sample spreadsheets (default: <root>/Data)
MONSU_OUT        rendered documents      (default: <root>/Statements)
MONSU_TEMPLATES  document templates      (default: <root>/Templates)
MONSU_SOFFICE    LibreOffice binary used for PDF export
"""
from __future__ import annotations

import os
from pathlib import Path


def _env_path(name, default):
    """Read a path from *name*, falling back to *default* when unset/blank."""
    value = os.environ.get(name)
    return Path(value).expanduser().resolve() if value else Path(default).resolve()


ROOT = _env_path('MONSU_ROOT', Path(__file__).resolve().parent)
DATA = _env_path('MONSU_DATA', ROOT / 'Data')
OUT = _env_path('MONSU_OUT', ROOT / 'Statements')
TEMPLATES = _env_path('MONSU_TEMPLATES', ROOT / 'Templates')

PDF_DIR = OUT / 'PDF'

#: Environment variable that points at LibreOffice's soffice(.com) binary.
SOFFICE_ENV = 'MONSU_SOFFICE'
