from __future__ import annotations

import json
import tempfile
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile

from office_autopilot.core.excel_ops import (
    aggregate_excel,
    clean_excel,
    diff_excels,
    merge_excels,
    preview_excel,
    split_excel,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.excel import (
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)
from office_autopilot.web.jobs import JobManager, stage_upload_file

router = APIRouter(prefix="/api/excel", tags=["excel"])
_XLSX_ONLY = frozenset({".xlsx", ".xlsm", ".csv"})


def _parse_json(raw: str) -> dict:
    try:
        return json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"参数 JSON 格式错误：{exc}") from exc


@router.post("/preview")
async def api_excel_preview(
    request: Request,
    file: UploadFile = File(...),
    sheet_name: str | None = Form(default=None),
    header_row: int = Form(default=1),
):
    jm: JobManager = request.app.state.jobs
    with tempfile.TemporaryDirectory(prefix="officeautopilot_prev_") as tmp_dir:
        sb = RunSandbox(Path(tmp_dir), run_id="preview", action="excel.preview")
        staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_XLSX_ONLY)
        try:
            return preview_excel(staged, sheet_name=sheet_name or None, header_row=header_row)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=f"预览 Excel 失败：{exc}") from exc


@router.post("/merge")
async def api_excel_merge(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("excel.merge")
    staged: list[Path] = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_XLSX_ONLY) for f in files]
    try:
        params = ExcelMergeParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "excel.merge", lambda: merge_excels(staged, params, sb)).model_dump()


@router.post("/split")
async def api_excel_split(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(...),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("excel.split")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_XLSX_ONLY)
    try:
        params = ExcelSplitParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "excel.split", lambda: split_excel(staged, params, sb)).model_dump()


@router.post("/clean")
async def api_excel_clean(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("excel.clean")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_XLSX_ONLY)
    try:
        params = ExcelCleanParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "excel.clean", lambda: clean_excel(staged, params, sb)).model_dump()


@router.post("/diff")
async def api_excel_diff(
    request: Request,
    old_file: UploadFile = File(...),
    new_file: UploadFile = File(...),
    params_json: str = Form(...),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("excel.diff")
    old_p = await stage_upload_file(old_file, sb, jm.config, allowed_extensions=_XLSX_ONLY, subdir="old")
    new_p = await stage_upload_file(new_file, sb, jm.config, allowed_extensions=_XLSX_ONLY, subdir="new")
    try:
        params = ExcelDiffParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "excel.diff", lambda: diff_excels(old_p, new_p, params, sb)).model_dump()


@router.post("/aggregate")
async def api_excel_aggregate(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(...),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("excel.aggregate")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_XLSX_ONLY)
    try:
        params = ExcelAggregateParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "excel.aggregate", lambda: aggregate_excel(staged, params, sb)).model_dump()
