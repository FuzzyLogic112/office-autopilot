from __future__ import annotations

import json
import tempfile
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile

from office_autopilot.core.pdf_tools import inspect_pdf
from office_autopilot.core.ported_actions import (
    run_pdf_decrypt,
    run_pdf_encrypt,
    run_pdf_extract_tables,
    run_pdf_extract_text,
    run_pdf_inspect,
    run_pdf_merge,
    run_pdf_split,
    run_pdf_watermark,
)
from office_autopilot.core.util import EngineError
from office_autopilot.models.pdf import (
    PdfDecryptParams,
    PdfEncryptParams,
    PdfExtractTablesParams,
    PdfExtractTextParams,
    PdfInspectParams,
    PdfMergeParams,
    PdfSplitParams,
    PdfWatermarkParams,
)
from pydantic import ValidationError as PydanticValidationError
from office_autopilot.web.jobs import JobManager, stage_upload_file

router = APIRouter(prefix="/api/pdf", tags=["pdf"])
_PDF_ONLY = frozenset({".pdf"})


def _parse_json(raw: str) -> dict:
    try:
        return json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"参数 JSON 格式错误：{exc}") from exc


def _validate(model_cls, params: dict) -> dict:
    clean = {k: v for k, v in params.items() if k != "file" and k != "files"}
    try:
        model_cls(**clean)
    except PydanticValidationError as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc.errors()[0].get('msg', str(exc))}") from exc
    return params


@router.post("/merge")
async def api_pdf_merge(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.merge")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_PDF_ONLY) for f in files]
    params = _parse_json(params_json)
    params["files"] = [str(p) for p in staged]
    _validate(PdfMergeParams, params)
    return jm.submit(sb, "pdf.merge", lambda: run_pdf_merge(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/split")
async def api_pdf_split(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.split")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfSplitParams, params)
    return jm.submit(sb, "pdf.split", lambda: run_pdf_split(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/watermark")
async def api_pdf_watermark(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.watermark")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfWatermarkParams, params)
    return jm.submit(sb, "pdf.watermark", lambda: run_pdf_watermark(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/encrypt")
async def api_pdf_encrypt(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.encrypt")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfEncryptParams, params)
    return jm.submit(sb, "pdf.encrypt", lambda: run_pdf_encrypt(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/decrypt")
async def api_pdf_decrypt(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.decrypt")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfDecryptParams, params)
    return jm.submit(sb, "pdf.decrypt", lambda: run_pdf_decrypt(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/extract-text")
async def api_pdf_extract_text(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.extract_text")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfExtractTextParams, params)
    return jm.submit(sb, "pdf.extract_text", lambda: run_pdf_extract_text(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/extract-tables")
async def api_pdf_extract_tables(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.extract_tables")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfExtractTablesParams, params)
    return jm.submit(sb, "pdf.extract_tables", lambda: run_pdf_extract_tables(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/inspect")
async def api_pdf_inspect(
    request: Request,
    file: UploadFile = File(...),
    password: str = Form(default=""),
):
    jm: JobManager = request.app.state.jobs
    with tempfile.TemporaryDirectory(prefix="officeautopilot_pdf_") as tmp_dir:
        from office_autopilot.core.sandbox import RunSandbox

        sb = RunSandbox(Path(tmp_dir), run_id="pdf_inspect", action="pdf.inspect")
        staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
        try:
            info = inspect_pdf(staged, password=password or None)
        except EngineError as exc:
            raise HTTPException(status_code=400, detail=exc.message) from exc
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(status_code=400, detail=f"PDF 检查失败：{exc}") from exc
        info["name"] = staged.name
        return info


@router.post("/inspect-job")
async def api_pdf_inspect_job(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("pdf.inspect")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_PDF_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    _validate(PdfInspectParams, params)
    return jm.submit(sb, "pdf.inspect", lambda: run_pdf_inspect(params, sb, None, False, sb.inputs_dir)).model_dump()
