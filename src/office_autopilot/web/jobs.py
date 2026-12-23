from __future__ import annotations

import os
import shutil
import threading
import uuid
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Callable

from fastapi import HTTPException, UploadFile

from office_autopilot.config import ALLOWED_EXTENSIONS, IMAGE_EXTENSIONS, AppConfig
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import RunReport, WarningItem, utc_now_iso


class JobManager:
    """ThreadPool-backed async job runner with disk-persisted RunReport history."""

    def __init__(self, config: AppConfig, max_workers: int = 2) -> None:
        self.config = config
        self.config.runs_dir.mkdir(parents=True, exist_ok=True)
        self._executor = ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="officeautopilot-job")
        self._lock = threading.Lock()
        self._reports: dict[str, RunReport] = {}
        self._load_existing_runs()

    def _load_existing_runs(self) -> None:
        if not self.config.runs_dir.exists():
            return
        loaded: list[RunReport] = []
        for report_file in sorted(self.config.runs_dir.glob("*/run_report.json")):
            try:
                loaded.append(RunReport.model_validate_json(report_file.read_text(encoding="utf-8")))
            except Exception:
                continue
        with self._lock:
            for rep in loaded:
                # Never overwrite live in-memory state (queued/running/finished) with stale disk snapshot
                if rep.run_id not in self._reports:
                    self._reports[rep.run_id] = rep

    def create_sandbox(self, action: str) -> RunSandbox:
        return RunSandbox.create(self.config.runs_dir, action)

    def submit(
        self,
        sandbox: RunSandbox,
        action: str,
        fn: Callable[[], RunReport],
        *,
        pre_warnings: list[WarningItem] | None = None,
    ) -> RunReport:
        initial = RunReport(
            run_id=sandbox.run_id,
            action=action,
            status="queued",
            warnings=list(pre_warnings or []),
        )
        with self._lock:
            self._reports[sandbox.run_id] = initial
        sandbox.save_report(initial)

        def _worker() -> None:
            with self._lock:
                running = initial.model_copy(update={"status": "running"})
                self._reports[sandbox.run_id] = running
            sandbox.save_report(running)
            try:
                rep = fn()
                if pre_warnings:
                    merged_warnings = list(pre_warnings) + list(rep.warnings)
                    rep = rep.model_copy(update={"warnings": merged_warnings})
                    sandbox.save_report(rep)
            except Exception as exc:
                rep = RunReport(
                    run_id=sandbox.run_id,
                    action=action,
                    status="failed",
                    finished_at=utc_now_iso(),
                    warnings=list(pre_warnings or []),
                    error=f"任务执行发生未捕获异常：{exc}",
                )
                sandbox.save_report(rep)
            with self._lock:
                self._reports[sandbox.run_id] = rep

        self._executor.submit(_worker)
        return initial

    def get(self, run_id: str) -> RunReport | None:
        with self._lock:
            rep = self._reports.get(run_id)
        if rep is not None:
            return rep
        safe_id = RunSandbox.sanitize_filename(run_id)
        candidate = (self.config.runs_dir / safe_id / "run_report.json").resolve()
        if candidate.is_relative_to(self.config.runs_dir.resolve()) and candidate.is_file():
            loaded = RunReport.model_validate_json(candidate.read_text(encoding="utf-8"))
            with self._lock:
                self._reports[loaded.run_id] = loaded
            return loaded
        return None

    def list_all(self, limit: int = 100) -> list[RunReport]:
        self._load_existing_runs()
        with self._lock:
            items = list(self._reports.values())
        items.sort(key=lambda r: r.created_at, reverse=True)
        return items[:limit]

    def resolve_output_file(self, run_id: str, filename: str) -> Path:
        if "/" in filename or "\\" in filename or ".." in filename:
            raise HTTPException(status_code=400, detail="非法文件名路径")
        safe_run = RunSandbox.sanitize_filename(run_id)
        outputs_dir = (self.config.runs_dir / safe_run / "outputs").resolve()
        if not outputs_dir.is_relative_to(self.config.runs_dir.resolve()) or not outputs_dir.is_dir():
            raise HTTPException(status_code=404, detail="未找到对应的运行记录")
        target = (outputs_dir / filename).resolve()
        if not target.is_relative_to(outputs_dir) or not target.is_file():
            raise HTTPException(status_code=404, detail=f"未找到产物文件：{filename}")
        return target

    def build_bundle_zip(self, run_id: str) -> Path:
        rep = self.get(run_id)
        if rep is None:
            raise HTTPException(status_code=404, detail="未找到运行记录")
        safe_run = RunSandbox.sanitize_filename(run_id)
        run_dir = (self.config.runs_dir / safe_run).resolve()
        if not run_dir.is_relative_to(self.config.runs_dir.resolve()) or not run_dir.is_dir():
            raise HTTPException(status_code=404, detail="运行目录不存在")
        outputs_dir = run_dir / "outputs"
        # Reuse existing zip if single bundle exists, otherwise pack all non-zip outputs
        non_zip = [p for p in sorted(outputs_dir.glob("*")) if p.is_file() and p.suffix.lower() != ".zip"]
        if not non_zip:
            zips = [p for p in sorted(outputs_dir.glob("*.zip")) if p.is_file()]
            if zips:
                return zips[0]
            raise HTTPException(status_code=404, detail="该任务暂无可打包产物")
        bundle_path = run_dir / "tmp" / f"{safe_run}_bundle.zip"
        bundle_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_zip = bundle_path.parent / f".bundle_{uuid.uuid4().hex[:8]}.zip.tmp"
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for p in non_zip:
                zf.write(p, arcname=p.name)
        os.replace(tmp_zip, bundle_path)
        return bundle_path

    def delete(self, run_id: str) -> bool:
        if "/" in run_id or "\\" in run_id or ".." in run_id:
            raise HTTPException(status_code=400, detail="非法任务 ID")
        safe_run = RunSandbox.sanitize_filename(run_id)
        run_dir = (self.config.runs_dir / safe_run).resolve()
        if not run_dir.is_relative_to(self.config.runs_dir.resolve()):
            raise HTTPException(status_code=400, detail="非法路径")
        with self._lock:
            self._reports.pop(run_id, None)
        if run_dir.is_dir():
            shutil.rmtree(run_dir, ignore_errors=True)
            return True
        return False


async def stage_upload_file(
    upload: UploadFile,
    sandbox: RunSandbox,
    config: AppConfig,
    *,
    allowed_extensions: frozenset[str] = ALLOWED_EXTENSIONS,
    subdir: str = "",
) -> Path:
    filename = upload.filename or "upload.bin"
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await upload.read(65536)
        if not chunk:
            break
        total += len(chunk)
        if total > config.max_upload_bytes:
            raise HTTPException(
                status_code=400,
                detail=f"文件 {filename} 超出大小限制（最大 {config.max_upload_bytes // (1024 * 1024)} MB）",
            )
        chunks.append(chunk)
    data = b"".join(chunks)
    try:
        return sandbox.stage_upload(
            filename,
            data,
            subdir=subdir,
            max_bytes=config.max_upload_bytes,
            allowed_extensions=allowed_extensions,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


async def stage_asset_uploads(
    uploads: list[UploadFile] | None,
    sandbox: RunSandbox,
    config: AppConfig,
) -> list[WarningItem]:
    warnings: list[WarningItem] = []
    if not uploads:
        return warnings
    allowed_assets = IMAGE_EXTENSIONS | {".zip"}
    for up in uploads:
        if not up or not up.filename:
            continue
        staged = await stage_upload_file(up, sandbox, config, allowed_extensions=allowed_assets, subdir="assets_raw")
        if staged.suffix.lower() == ".zip":
            _, z_warns = sandbox.extract_assets_zip(
                staged,
                max_files=config.max_zip_files,
                max_unpacked_bytes=config.max_zip_unpacked_bytes,
            )
            warnings.extend(z_warns)
        else:
            dest = sandbox.assets_dir / RunSandbox.sanitize_filename(staged.name)
            shutil.copy2(staged, dest)
    return warnings
