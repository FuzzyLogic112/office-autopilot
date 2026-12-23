from __future__ import annotations

import json
import re
import shutil
import time
from pathlib import Path
from typing import Any

import yaml

from office_autopilot.config import AppConfig, get_config
from office_autopilot.core import converter
from office_autopilot.core.action_registry import ACTION_REGISTRY
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, RunReport, WarningItem, utc_now_iso
from office_autopilot.models.pipeline import RecipeSpec

_REF_EXACT_RE = re.compile(r"^\$\{(inputs|steps)\.([A-Za-z0-9_\-]+)(?:\.(primary_output|outputs))?\}$")
_REF_EMBED_RE = re.compile(r"\$\{(inputs|steps)\.([A-Za-z0-9_\-]+)(?:\.(primary_output|outputs))?\}")
_REF_VALIDATE_RE = re.compile(r"\$\{(inputs|steps)\.([^.}\s]+)(?:\.([^}\s]+))?\}")


def load_recipe(path: Path) -> RecipeSpec:
    path = Path(path)
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        data = json.loads(text)
    else:
        data = yaml.safe_load(text) or {}
    return RecipeSpec.model_validate(data)


def parse_recipe_text(raw_text: str) -> RecipeSpec:
    data = yaml.safe_load(raw_text) or {}
    return RecipeSpec.model_validate(data)


def dump_recipe_yaml(spec: RecipeSpec) -> str:
    return yaml.safe_dump(spec.model_dump(exclude_none=True), allow_unicode=True, sort_keys=False)


def _walk_refs(value: Any):
    if isinstance(value, str):
        for m in _REF_VALIDATE_RE.finditer(value):
            yield m.group(1), m.group(2), m.group(3)
    elif isinstance(value, list):
        for item in value:
            yield from _walk_refs(item)
    elif isinstance(value, dict):
        for v in value.values():
            yield from _walk_refs(v)


def validate_recipe(spec: RecipeSpec) -> list[str]:
    errors: list[str] = []
    seen_step_ids: set[str] = set()

    for idx, step in enumerate(spec.steps, start=1):
        if step.id in seen_step_ids:
            errors.append(f"第 {idx} 步存在重复步骤 ID：{step.id}")
        if step.action not in ACTION_REGISTRY:
            errors.append(f"步骤「{step.id}」引用了未注册或不支持的动作：{step.action}")

        for scope, target, prop in _walk_refs(step.params):
            if scope == "inputs":
                if target not in spec.inputs:
                    errors.append(f"步骤「{step.id}」引用了未定义的输入项：inputs.{target}")
            elif scope == "steps":
                if target not in seen_step_ids:
                    errors.append(f"步骤「{step.id}」引用了尚未执行或不存在的步骤：steps.{target}")
                if prop not in {"primary_output", "outputs"}:
                    errors.append(f"步骤「{step.id}」引用 steps.{target} 必须指定 .primary_output 或 .outputs")

        seen_step_ids.add(step.id)

    return errors


def _resolve_value(
    value: Any,
    inputs: dict[str, Any],
    step_results: dict[str, RunReport],
) -> Any:
    if isinstance(value, str):
        exact = _REF_EXACT_RE.match(value)
        if exact:
            scope, target, prop = exact.group(1), exact.group(2), exact.group(3)
            if scope == "inputs":
                return inputs.get(target)
            rep = step_results[target]
            return rep.primary_output if prop == "primary_output" else rep.outputs

        def _sub(m: re.Match[str]) -> str:
            scope, target, prop = m.group(1), m.group(2), m.group(3)
            if scope == "inputs":
                v = inputs.get(target, "")
            else:
                rep = step_results[target]
                v = rep.primary_output if prop == "primary_output" else rep.outputs
            return "" if v is None else str(v)

        return _REF_EMBED_RE.sub(_sub, value)

    if isinstance(value, list):
        resolved_list: list[Any] = []
        for item in value:
            r = _resolve_value(item, inputs, step_results)
            if r is not None:
                resolved_list.append(r)
        return resolved_list

    if isinstance(value, dict):
        return {k: _resolve_value(v, inputs, step_results) for k, v in value.items()}

    return value


def _coerce_numeric_strings(params: dict[str, Any]) -> dict[str, Any]:
    out = dict(params)
    for k in ("header_row", "dpi", "table_index", "template_slide_index", "max_rows"):
        if k in out and isinstance(out[k], str) and out[k].strip().isdigit():
            out[k] = int(out[k].strip())
    return out


def run_pipeline(
    spec: RecipeSpec,
    inputs: dict[str, Any],
    sandbox: RunSandbox,
    *,
    assets_dir: Path | None = None,
    allow_local_image_paths: bool = False,
    restrict_paths_to_sandbox: bool = False,
) -> RunReport:
    t0 = time.perf_counter()
    errors = validate_recipe(spec)
    if errors:
        report = RunReport(
            run_id=sandbox.run_id,
            action=f"pipeline.{spec.id}",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params={"recipe_id": spec.id},
            error="配方校验失败：" + "；".join(errors),
        )
        sandbox.save_report(report)
        return report

    # Fill input defaults & verify required inputs
    resolved_inputs = dict(inputs)
    for key, in_spec in spec.inputs.items():
        if key not in resolved_inputs or resolved_inputs[key] in (None, "", []):
            if in_spec.default is not None:
                resolved_inputs[key] = in_spec.default
            elif in_spec.required:
                report = RunReport(
                    run_id=sandbox.run_id,
                    action=f"pipeline.{spec.id}",
                    status="failed",
                    finished_at=utc_now_iso(),
                    duration_ms=int((time.perf_counter() - t0) * 1000),
                    params={"recipe_id": spec.id},
                    error=f"缺少必填输入项：{in_spec.label or key} ({key})",
                )
                sandbox.save_report(report)
                return report

    step_results: dict[str, RunReport] = {}
    step_summaries: list[dict[str, Any]] = []
    all_outputs: list[Path] = []
    all_warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    final_status = "success"
    final_error: str | None = None

    for idx, step in enumerate(spec.steps, start=1):
        if step.optional_if_no_libreoffice and step.action == "docs.convert" and converter.detect_libreoffice() is None:
            warn = WarningItem(
                code="OPTIONAL_STEP_SKIPPED",
                message=f"步骤「{step.id}」因未检测到 LibreOffice 已按配方约定跳过",
            )
            all_warnings.append(warn)
            skipped_rep = RunReport(
                run_id=f"{sandbox.run_id}_{step.id}",
                action=step.action,
                status="success",
                finished_at=utc_now_iso(),
                warnings=[warn],
                metrics={"skipped": True},
            )
            step_results[step.id] = skipped_rep
            step_summaries.append({"step_id": step.id, "action": step.action, "status": "skipped", "outputs": []})
            continue

        step_sandbox_dir = sandbox.run_dir / "steps" / f"{idx:02d}_{RunSandbox.sanitize_filename(step.id)}"
        step_sb = RunSandbox(step_sandbox_dir, run_id=f"{sandbox.run_id}_{step.id}", action=step.action)
        # Share parent run assets dir if any staged images exist
        effective_assets = assets_dir or (sandbox.assets_dir if sandbox.assets_dir.exists() else None)

        resolved_params = _coerce_numeric_strings(_resolve_value(step.params, resolved_inputs, step_results))
        desc = ACTION_REGISTRY[step.action]
        allowed_root = sandbox.run_dir if restrict_paths_to_sandbox else None
        try:
            step_rep = desc.handler(resolved_params, step_sb, effective_assets, allow_local_image_paths, allowed_root)
        except Exception as exc:
            step_rep = RunReport(
                run_id=step_sb.run_id,
                action=step.action,
                status="failed",
                finished_at=utc_now_iso(),
                error=f"步骤执行异常：{exc}",
            )

        # Mirror step outputs into top-level sandbox outputs directory for easy download
        mirrored_outputs: list[str] = []
        mirrored_primary: str | None = None
        for raw_out in step_rep.outputs:
            src_p = Path(raw_out)
            if not src_p.is_file():
                continue
            dest_p = sandbox.unique_output_path(src_p.name)
            shutil.copy2(src_p, dest_p)
            all_outputs.append(dest_p)
            mirrored_outputs.append(str(dest_p))
            if step_rep.primary_output and Path(step_rep.primary_output).resolve() == src_p.resolve():
                mirrored_primary = str(dest_p)
        if mirrored_primary is None and mirrored_outputs:
            mirrored_primary = mirrored_outputs[0]

        step_rep_mirrored = step_rep.model_copy(
            update={"primary_output": mirrored_primary, "outputs": mirrored_outputs}
        )
        step_results[step.id] = step_rep_mirrored
        all_warnings.extend(step_rep.warnings)
        file_results.append(
            FileResult(
                input_name=f"{step.id} ({step.action})",
                status="success" if step_rep.status == "success" else ("failed" if step_rep.status == "failed" else "success"),
                output_path=mirrored_primary,
                error=step_rep.error,
                meta={"step_status": step_rep.status, "metrics": step_rep.metrics},
            )
        )
        step_summaries.append(
            {
                "step_id": step.id,
                "label": step.label or desc.label,
                "action": step.action,
                "status": step_rep.status,
                "primary_output": mirrored_primary,
                "outputs": mirrored_outputs,
                "metrics": step_rep.metrics,
                "error": step_rep.error,
            }
        )

        if step_rep.status == "failed":
            final_status = "failed"
            final_error = f"步骤「{step.id}」执行失败：{step_rep.error}"
            break

        if step_rep.status == "partial_success":
            if step.on_partial_success == "stop":
                final_status = "partial_success"
                final_error = f"步骤「{step.id}」出现部分文件失败，按安全策略已终止后续步骤"
                break
            final_status = "partial_success"

        anomaly_cnt = int(step_rep.metrics.get("anomaly_count", 0) or 0)
        if step.fail_on_anomalies and anomaly_cnt > 0:
            final_status = "blocked_by_validation"
            final_error = f"步骤「{step.id}」检测到 {anomaly_cnt} 处校验异常，已触发门禁阻断后续步骤"
            break

    primary_out = str(all_outputs[-1]) if all_outputs else None
    if len(all_outputs) > 1:
        bundle = sandbox.create_zip_bundle(all_outputs, zip_name=f"{RunSandbox.sanitize_filename(spec.id)}_bundle.zip")
        all_outputs.append(bundle)
        if primary_out is None:
            primary_out = str(bundle)

    report = RunReport(
        run_id=sandbox.run_id,
        action=f"pipeline.{spec.id}",
        status=final_status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params={"recipe_id": spec.id, "recipe_name": spec.name},
        primary_output=primary_out,
        outputs=[str(p) for p in all_outputs],
        files=file_results,
        warnings=all_warnings,
        metrics={
            "total_steps": len(spec.steps),
            "executed_steps": len(step_summaries),
            "output_files": len(all_outputs),
        },
        step_reports=step_summaries,
        error=final_error,
    )
    sandbox.save_report(report)
    return report


def list_recipes(config: AppConfig | None = None) -> list[dict[str, Any]]:
    cfg = config or get_config()
    items: list[dict[str, Any]] = []
    seen_ids: set[str] = set()

    for is_builtin, folder in ((True, cfg.recipes_dir), (False, cfg.user_recipes_dir)):
        if folder is None or not folder.exists():
            continue
        for p in sorted(folder.glob("*.y*ml")) + sorted(folder.glob("*.json")):
            try:
                spec = load_recipe(p)
                if spec.id in seen_ids and is_builtin:
                    continue
                seen_ids.add(spec.id)
                items.append(
                    {
                        "id": spec.id,
                        "name": spec.name,
                        "description": spec.description,
                        "builtin": is_builtin,
                        "path": str(p),
                        "step_count": len(spec.steps),
                        "spec": spec.model_dump(),
                        "yaml": dump_recipe_yaml(spec),
                    }
                )
            except Exception:
                continue
    return items


def get_recipe_by_id(recipe_id: str, config: AppConfig | None = None) -> tuple[RecipeSpec, bool] | None:
    cfg = config or get_config()
    for is_builtin, folder in ((False, cfg.user_recipes_dir), (True, cfg.recipes_dir)):
        if folder is None or not folder.exists():
            continue
        for p in sorted(folder.glob("*.y*ml")) + sorted(folder.glob("*.json")):
            try:
                spec = load_recipe(p)
                if spec.id == recipe_id:
                    return spec, is_builtin
            except Exception:
                continue
    return None


def _builtin_recipe_ids(config: AppConfig) -> set[str]:
    ids: set[str] = set()
    if config.recipes_dir and config.recipes_dir.exists():
        for p in sorted(config.recipes_dir.glob("*.y*ml")) + sorted(config.recipes_dir.glob("*.json")):
            try:
                ids.add(load_recipe(p).id)
            except Exception:
                continue
    return ids


def load_builtin_recipe(recipe_id: str, config: AppConfig | None = None) -> RecipeSpec | None:
    cfg = config or get_config()
    if not cfg.recipes_dir or not cfg.recipes_dir.exists():
        return None
    for p in sorted(cfg.recipes_dir.glob("*.y*ml")) + sorted(cfg.recipes_dir.glob("*.json")):
        try:
            spec = load_recipe(p)
            if spec.id == recipe_id:
                return spec
        except Exception:
            continue
    return None


def save_user_recipe(spec: RecipeSpec, config: AppConfig | None = None) -> Path:
    cfg = config or get_config()
    if spec.id in _builtin_recipe_ids(cfg):
        raise ValueError(f"配方 ID「{spec.id}」与内置配方重名，请修改 ID 后再保存自定义配方")
    errs = validate_recipe(spec)
    if errs:
        raise ValueError("；".join(errs))
    cfg.user_recipes_dir.mkdir(parents=True, exist_ok=True)
    safe_id = RunSandbox.sanitize_filename(spec.id, default="custom_recipe")
    dest = (cfg.user_recipes_dir / f"{safe_id}.yaml").resolve()
    if not dest.is_relative_to(cfg.user_recipes_dir.resolve()):
        raise ValueError("非法配方 ID")
    dest.write_text(dump_recipe_yaml(spec), encoding="utf-8")
    return dest


def delete_user_recipe(recipe_id: str, config: AppConfig | None = None) -> bool:
    cfg = config or get_config()
    if not cfg.user_recipes_dir.exists():
        return False
    safe_id = RunSandbox.sanitize_filename(recipe_id)
    for ext in (".yaml", ".yml", ".json"):
        p = (cfg.user_recipes_dir / f"{safe_id}{ext}").resolve()
        if p.is_relative_to(cfg.user_recipes_dir.resolve()) and p.is_file():
            p.unlink()
            return True
    return False
