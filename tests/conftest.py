from __future__ import annotations

import shutil
from pathlib import Path

import pytest


@pytest.fixture(scope="session")
def samples(tmp_path_factory) -> Path:
    """A writable copy of the bundled sample_data directory (示例合同.pdf / 月度销售数据.xlsx ...)."""
    from office_autopilot import runtime

    src = runtime.get_sample_data_dir()
    dst = tmp_path_factory.mktemp("samples")
    if src.is_dir():
        for p in src.iterdir():
            if p.is_file():
                shutil.copy2(p, dst / p.name)
    return dst
