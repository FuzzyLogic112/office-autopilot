from __future__ import annotations

import json
import tempfile
from pathlib import Path

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile

from office_autopilot.core.ppt_template import inspect_ppt_template, render_ppt_batch
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import inspect_word_template, render_word_batch
from office_autopilot.models.template import PptRenderParams, WordRenderParams
from office_autopilot.web.jobs import JobManager, stage_asset_uploads, stage_upload_file

router = APIRouter(prefix="/api/template", tags=["template"])
_TPL_EXTS = frozenset({".docx", ".pptx"})
_XLSX_EXTS = frozenset({".xlsx", ".xlsm", ".csv"})


def _parse_json(raw: str) -> dict:
    try:
        return json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"参数 JSON 格式错误：{exc}") from exc


@router.post("/inspect")
async def api_template_inspect(
    request: Request,
    template: UploadFile = File(...),
    excel: UploadFile = File(...),
    sheet_name: str | None = Form(default=None),
    header_row: int = Form(default=1),
    filename_pattern: str = Form(default="{_row_index}"),
    column_mapping_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    mapping = _parse_json(column_mapping_json)
    with tempfile.TemporaryDirectory(prefix="officeautopilot_insp_") as tmp_dir:
        sb = RunSandbox(Path(tmp_dir), run_id="inspect", action="template.inspect")
        tpl_p = await stage_upload_file(template, sb, jm.config, allowed_extensions=_TPL_EXTS)
        xls_p = await stage_upload_file(excel, sb, jm.config, allowed_extensions=_XLSX_EXTS)
        try:
            if tpl_p.suffix.lower() == ".docx":
                pf = inspect_word_template(
                    tpl_p,
                    xls_p,
                    sheet_name=sheet_name or None,
                    header_row=header_row,
                    column_mapping=mapping,
                    filename_pattern=filename_pattern,
                )
            else:
                pf = inspect_ppt_template(
                    tpl_p,
                    xls_p,
                    sheet_name=sheet_name or None,
                    header_row=header_row,
                    column_mapping=mapping,
                    filename_pattern=filename_pattern,
                )
            return pf.model_dump()
        except Exception as exc:
            raise HTTPException(status_code=400, detail=f"模板预检失败：{exc}") from exc


@router.post("/render-word")
async def api_render_word(
    request: Request,
    template: UploadFile = File(...),
    excel: UploadFile = File(...),
    assets: list[UploadFile] | None = File(default=None),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("template.render_word")
    tpl_p = await stage_upload_file(template, sb, jm.config, allowed_extensions=frozenset({".docx"}))
    xls_p = await stage_upload_file(excel, sb, jm.config, allowed_extensions=_XLSX_EXTS)
    pre_warnings = await stage_asset_uploads(assets, sb, jm.config)
    try:
        params = WordRenderParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc

    return jm.submit(
        sb,
        "template.render_word",
        lambda: render_word_batch(tpl_p, xls_p, params, sb, allow_local_image_paths=False),
        pre_warnings=pre_warnings,
    ).model_dump()


@router.post("/render-ppt")
async def api_render_ppt(
    request: Request,
    template: UploadFile = File(...),
    excel: UploadFile = File(...),
    assets: list[UploadFile] | None = File(default=None),
    params_json: str = Form(default="{}"),
):
    jm: JobManager = request.app.state.jobs
    sb = jm.create_sandbox("template.render_ppt")
    tpl_p = await stage_upload_file(template, sb, jm.config, allowed_extensions=frozenset({".pptx"}))
    xls_p = await stage_upload_file(excel, sb, jm.config, allowed_extensions=_XLSX_EXTS)
    pre_warnings = await stage_asset_uploads(assets, sb, jm.config)
    try:
        params = PptRenderParams(**_parse_json(params_json))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"参数校验失败：{exc}") from exc

    return jm.submit(
        sb,
        "template.render_ppt",
        lambda: render_ppt_batch(tpl_p, xls_p, params, sb, allow_local_image_paths=False),
        pre_warnings=pre_warnings,
    ).model_dump()
