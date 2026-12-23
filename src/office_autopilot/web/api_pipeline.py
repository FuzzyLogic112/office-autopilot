from __future__ import annotations

import json
from typing import Any

from fastapi import APIRouter, Body, HTTPException, Request

from office_autopilot.core.pipeline_engine import (
    delete_user_recipe,
    dump_recipe_yaml,
    get_recipe_by_id,
    list_recipes,
    parse_recipe_text,
    run_pipeline,
    save_user_recipe,
    validate_recipe,
)
from office_autopilot.models.pipeline import RecipeSpec
from office_autopilot.web.jobs import JobManager, stage_asset_uploads, stage_upload_file

router = APIRouter(prefix="/api/pipelines", tags=["pipelines"])


@router.get("")
def api_list_pipelines(request: Request):
    jm: JobManager = request.app.state.jobs
    return {"recipes": list_recipes(jm.config)}


@router.get("/{recipe_id}")
def api_get_pipeline(request: Request, recipe_id: str):
    jm: JobManager = request.app.state.jobs
    found = get_recipe_by_id(recipe_id, jm.config)
    if found is None:
        raise HTTPException(status_code=404, detail=f"未找到配方：{recipe_id}")
    spec, is_builtin = found
    return {"spec": spec.model_dump(), "builtin": is_builtin, "yaml": dump_recipe_yaml(spec)}


@router.post("/validate")
def api_validate_pipeline(payload: dict[str, Any] = Body(...)):
    try:
        if "yaml" in payload and isinstance(payload["yaml"], str):
            spec = parse_recipe_text(payload["yaml"])
        else:
            spec = RecipeSpec.model_validate(payload)
    except Exception as exc:
        return {"valid": False, "errors": [f"配方结构解析失败：{exc}"]}
    errs = validate_recipe(spec)
    return {"valid": len(errs) == 0, "errors": errs, "spec": spec.model_dump(), "yaml": dump_recipe_yaml(spec)}


@router.post("")
def api_create_pipeline(request: Request, payload: dict[str, Any] = Body(...)):
    jm: JobManager = request.app.state.jobs
    try:
        spec = parse_recipe_text(payload["yaml"]) if "yaml" in payload else RecipeSpec.model_validate(payload)
        saved = save_user_recipe(spec, jm.config)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"保存配方失败：{exc}") from exc
    return {"id": spec.id, "path": str(saved), "spec": spec.model_dump(), "yaml": dump_recipe_yaml(spec)}


@router.put("/{recipe_id}")
def api_update_pipeline(request: Request, recipe_id: str, payload: dict[str, Any] = Body(...)):
    jm: JobManager = request.app.state.jobs
    try:
        spec = parse_recipe_text(payload["yaml"]) if "yaml" in payload else RecipeSpec.model_validate(payload)
        spec = spec.model_copy(update={"id": recipe_id})
        saved = save_user_recipe(spec, jm.config)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"更新配方失败：{exc}") from exc
    return {"id": spec.id, "path": str(saved), "spec": spec.model_dump(), "yaml": dump_recipe_yaml(spec)}


@router.delete("/{recipe_id}")
def api_delete_pipeline(request: Request, recipe_id: str):
    jm: JobManager = request.app.state.jobs
    deleted = delete_user_recipe(recipe_id, jm.config)
    if not deleted:
        raise HTTPException(status_code=404, detail="未找到可删除的自定义配方（内置配方受保护不可删除）")
    return {"deleted": True, "id": recipe_id}


@router.post("/{recipe_id}/run")
async def api_run_pipeline(request: Request, recipe_id: str):
    jm: JobManager = request.app.state.jobs
    found = get_recipe_by_id(recipe_id, jm.config)
    if found is None:
        raise HTTPException(status_code=404, detail=f"未找到配方：{recipe_id}")
    spec, _ = found

    sb = jm.create_sandbox(f"pipeline.{spec.id}")
    form = await request.form()

    inputs_payload: dict[str, Any] = {}
    if "string_inputs_json" in form:
        try:
            str_map = json.loads(str(form["string_inputs_json"]) or "{}")
            if isinstance(str_map, dict):
                for k, v in str_map.items():
                    in_spec = spec.inputs.get(k)
                    if in_spec is None or in_spec.type != "string":
                        raise HTTPException(
                            status_code=400,
                            detail=f"输入项「{k}」要求上传文件或未声明为文本参数，禁止通过字符串传入宿主机路径",
                        )
                    inputs_payload[k] = str(v)
        except json.JSONDecodeError as exc:
            raise HTTPException(status_code=400, detail=f"字符串输入 JSON 无效：{exc}") from exc

    asset_uploads = []
    for key, val in form.multi_items():
        if key == "string_inputs_json":
            continue
        if key == "assets" and hasattr(val, "read"):
            asset_uploads.append(val)
            continue
        in_spec = spec.inputs.get(key)
        if hasattr(val, "read") and hasattr(val, "filename"):
            staged = await stage_upload_file(val, sb, jm.config, subdir=key)
            if in_spec and in_spec.type == "file_list":
                inputs_payload.setdefault(key, []).append(str(staged))
            else:
                inputs_payload[key] = str(staged)
        else:
            if in_spec is None or in_spec.type != "string":
                raise HTTPException(
                    status_code=400,
                    detail=f"输入项「{key}」要求上传文件，禁止传入本地路径字符串",
                )
            inputs_payload[key] = str(val)

    pre_warnings = await stage_asset_uploads(asset_uploads, sb, jm.config)
    return jm.submit(
        sb,
        f"pipeline.{spec.id}",
        lambda: run_pipeline(
            spec,
            inputs_payload,
            sb,
            allow_local_image_paths=False,
            restrict_paths_to_sandbox=True,
        ),
        pre_warnings=pre_warnings,
    ).model_dump()
