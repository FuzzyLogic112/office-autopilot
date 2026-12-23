from __future__ import annotations

import json
import tempfile
from pathlib import Path
from typing import Any

from fastapi import APIRouter, Body, File, Form, HTTPException, Request, UploadFile

from office_autopilot.core.chart_ppt import preview_chart_source
from office_autopilot.core.ported_actions import (
    run_ppt_blueprint,
    run_ppt_chart_from_excel,
    run_ppt_extract_outline,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.util import EngineError
from office_autopilot.samples import default_blueprint
from office_autopilot.web.jobs import JobManager, stage_upload_file

router = APIRouter(prefix="/api/ppt", tags=["ppt"])
_PPTX_ONLY = frozenset({".pptx"})
_TABLE_EXTS = frozenset({".xlsx", ".xlsm", ".csv"})


def _parse_json(raw: str) -> dict:
    try:
        return json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"参数 JSON 格式错误：{exc}") from exc


@router.get("/blueprint/sample")
def api_blueprint_sample():
    from office_autopilot.core.blueprint import THEMES

    bp = default_blueprint()
    return {
        "blueprint": bp,
        "text": json.dumps(bp, ensure_ascii=False, indent=2),
        "themes": {k: v["label"] for k, v in THEMES.items()},
    }


@router.post("/blueprint")
def api_ppt_blueprint(request: Request, payload: dict[str, Any] = Body(default={})):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("ppt.blueprint")
    params = {
        "blueprint": payload.get("blueprint"),
        "blueprint_text": payload.get("blueprint_text") or "",
        "theme": payload.get("theme") or "",
        "output_name": payload.get("output_name") or "presentation.pptx",
    }
    return jm.submit(sb, "ppt.blueprint", lambda: run_ppt_blueprint(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/chart/preview")
async def api_ppt_chart_preview(
    request: Request,
    file: UploadFile = File(...),
    sheet_name: str = Form(default=""),
):
    jm: JobManager = request.app.state.jobs
    with tempfile.TemporaryDirectory(prefix="officeautopilot_chart_") as tmp_dir:
        sb = RunSandbox(Path(tmp_dir), run_id="chart_preview", action="ppt.chart_preview")
        staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_TABLE_EXTS)
        try:
            prof = preview_chart_source(staged, sheet=sheet_name or None)
        except EngineError as exc:
            raise HTTPException(status_code=400, detail=exc.message) from exc
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(status_code=400, detail=f"图表数据源预览失败：{exc}") from exc
        return prof


@router.post("/chart")
async def api_ppt_chart(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("ppt.chart_from_excel")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_TABLE_EXTS)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    return jm.submit(sb, "ppt.chart_from_excel", lambda: run_ppt_chart_from_excel(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/extract-outline")
async def api_ppt_extract_outline(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("ppt.extract_outline")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_PPTX_ONLY) for f in files]
    params = _parse_json(params_json)
    params["files"] = [str(p) for p in staged]
    return jm.submit(sb, "ppt.extract_outline", lambda: run_ppt_extract_outline(params, sb, None, False, sb.inputs_dir)).model_dump()
