#!/usr/bin/env python3
"""PyInstaller entry point for OfficeAutoPilot v2.0.0.

Delegates to ``office_autopilot.launcher.main`` (CLI passthrough + local desktop server).
"""
from __future__ import annotations

import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent.parent
_SRC = _ROOT / "src"
if _SRC.is_dir() and str(_SRC) not in sys.path:
    sys.path.insert(0, str(_SRC))

from office_autopilot.launcher import main  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(main())
