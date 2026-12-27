"""Locate optional cross-language test fixtures.

The Python package is intentionally self-contained.  Tests that compare against
the Go repository's binary fixtures are skipped automatically when those
fixtures are unavailable, or can be pointed at explicitly via
``SHEETCORE_FIXTURES``.
"""

from __future__ import annotations

import os
from typing import Optional

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.dirname(_THIS_DIR)
_CODE_ROOT = os.path.dirname(os.path.dirname(_ROOT))


def _find_fixture_dir() -> Optional[str]:
    candidates = [
        os.environ.get("SHEETCORE_FIXTURES", ""),
        os.path.join(_ROOT, "testfixtures"),
        os.path.join(_ROOT, "..", "testfixtures"),
        os.path.join(_ROOT, "..", "excelgo", "testfixtures"),
        os.path.join(_ROOT, "..", "sheetcore", "testfixtures"),
        os.path.join(_CODE_ROOT, "Go", "src", "excelgo", "testfixtures"),
        os.path.join(_CODE_ROOT, "Go", "src", "sheetcore", "testfixtures"),
    ]
    for cand in candidates:
        if cand and os.path.isdir(cand):
            return os.path.abspath(cand)
    return None


FIXTURE_DIR = _find_fixture_dir()
FIXTURE_PNG = os.path.join(FIXTURE_DIR, "ph_blue.png") if FIXTURE_DIR else None
