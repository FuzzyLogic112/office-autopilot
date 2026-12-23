from __future__ import annotations

import json

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile

from office_autopilot.core.converter import convert_documents
from office_autopilot.core.inspect_tools import inspect_file
from office_autopilot.core.ported_actions import run_docs_extract_images
from office_autopilot.core.doc_tools import (
    batch_replace_docs,
    extract_word_tables,
    merge_ppt_decks,
    merge_word_docs,
)
from office_autopilot.models.docs import (
    BatchReplaceParams,
    ConvertParams,
    MergePptParams,
    MergeWordParams,
    WordExtractTablesParams,
)
from office_autopilot.web.jobs import JobManager, stage_upload_file
from office_autopilot.core.util import EngineError
from office_autopilot.core.sandbox import RunSandbox
import tempfile
from pathlib import Path

router = APIRouter(prefix="/api/docs", tags=["docs"])
_DOCX_ONLY = frozenset({".docx"})
_PPTX_ONLY = frozenset({".pptx"})
_DOCX_PPTX = frozenset({".docx", ".pptx"})
_CONVERTIBLE = frozenset({".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".pdf"})


def _parse_json(raw: str) -> dict:
    try:
        return json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"参数 JSON 格式错误：{exc}") from exc


@router.post("/extract-tables")
async def api_extract_tables(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.extract_word_tables")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_DOCX_ONLY) for f in files]
    try:
        params = WordExtractTablesParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "docs.extract_word_tables", lambda: extract_word_tables(staged, params, sb)).model_dump()


@router.post("/replace")
async def api_batch_replace(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(...),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.batch_replace")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_DOCX_PPTX) for f in files]
    try:
        params = BatchReplaceParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "docs.batch_replace", lambda: batch_replace_docs(staged, params, sb)).model_dump()


@router.post("/merge-word")
async def api_merge_word(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.merge_word")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_DOCX_ONLY) for f in files]
    try:
        params = MergeWordParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "docs.merge_word", lambda: merge_word_docs(staged, params, sb)).model_dump()


@router.post("/merge-ppt")
async def api_merge_ppt(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.merge_ppt")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_PPTX_ONLY) for f in files]
    try:
        params = MergePptParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "docs.merge_ppt", lambda: merge_ppt_decks(staged, params, sb)).model_dump()


@router.post("/convert")
async def api_convert(
    request: Request,
    files: list[UploadFile] = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.convert")
    staged = [await stage_upload_file(f, sb, jm.config, allowed_extensions=_CONVERTIBLE) for f in files]
    try:
        params = ConvertParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc
    return jm.submit(sb, "docs.convert", lambda: convert_documents(staged, params, sb)).model_dump()

@router.post("/extract-images")
async def api_docs_extract_images(
    request: Request,
    file: UploadFile = File(...),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("docs.extract_images")
    staged = await stage_upload_file(file, sb, jm.config, allowed_extensions=_DOCX_ONLY)
    params = _parse_json(params_json)
    params["file"] = str(staged)
    return jm.submit(sb, "docs.extract_images", lambda: run_docs_extract_images(params, sb, None, False, sb.inputs_dir)).model_dump()


@router.post("/inspect")
async def api_docs_inspect(
    request: Request,
    file: UploadFile = File(...),
    strict: bool = Form(default=False),
):
    jm: JobManager = request.app.state.jobs
    with tempfile.TemporaryDirectory(prefix="officeautopilot_inspect_") as tmp_dir:
        sb = RunSandbox(Path(tmp_dir), run_id="inspect", action="docs.inspect")
        staged = await stage_upload_file(
            file, sb, jm.config, allowed_extensions=frozenset({".docx", ".xlsx", ".xlsm", ".pptx", ".csv", ".pdf", ".json"})
        )
        try:
            info = inspect_file(staged, strict=strict)
        except EngineError as exc:
            raise HTTPException(status_code=400, detail=exc.message) from exc
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(status_code=400, detail=f"文档检查失败：{exc}") from exc
        info["name"] = staged.name
        info.pop("file", None)
        return info

