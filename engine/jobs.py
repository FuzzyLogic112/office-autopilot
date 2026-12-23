"""本地任务日志（JSON 文件，最多保留最近 100 条）。"""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List

from .util import now_iso

MAX_JOBS = 100


def load_jobs(path: "str | Path", limit: int = 30) -> List[Dict[str, Any]]:
    p = Path(path)
    if not p.exists():
        return []
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        jobs = data.get("jobs", []) if isinstance(data, dict) else []
        if not isinstance(jobs, list):
            return []
        return jobs[:limit]
    except Exception:
        return []


def log_job(path: "str | Path", kind: str, title: str, summary: str,
            status: str = "ok", downloads: List[Dict[str, Any]] | None = None,
            job_id: str | None = None) -> Dict[str, Any]:
    p = Path(path)
    jobs = load_jobs(p, limit=MAX_JOBS)
    entry = {
        "id": f"log_{len(jobs) + 1}",
        "time": now_iso(),
        "kind": kind,
        "title": title,
        "summary": summary,
        "status": status,
        "downloads": downloads or [],
        "job_id": job_id,
    }
    jobs.insert(0, entry)
    jobs = jobs[:MAX_JOBS]
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps({"jobs": jobs}, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, p)
    return entry
