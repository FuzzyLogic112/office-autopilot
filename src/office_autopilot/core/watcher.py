"""监控文件夹自动跑（Folder Watcher Autopilot，零外部守护进程）。

纯 Python ``threading`` 实现，复用动作注册表（ACTION_REGISTRY）里的处理器：
- 规则持久化在数据目录的 ``watchers.json``；
- 按「路径 + SHA-256 + mtime」记录已处理指纹（``watch_state.json``），同一文件不会被处理两次；
- 最近 100 条事件日志（``watch_history.json``）：时间、文件名、状态 ok/error/skipped、输出路径、错误详情；
- 每个动作在独立 RunSandbox 中执行，成功后才把产物移动到输出目录；失败文件可隔离到 error_dir；
- 可选 archive_dir：处理成功后把源文件移走，避免重复堆积。
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

from office_autopilot import runtime
from office_autopilot.config import AppConfig, get_config
from office_autopilot.core.action_registry import ACTION_REGISTRY
from office_autopilot.core.pipeline_engine import get_recipe_by_id, run_pipeline
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.util import (
    EngineError,
    ValidationError,
    human_size,
    new_id,
    now_iso,
    read_json,
    safe_stem,
    unique_name,
    write_json,
)

WATCH_ACTIONS: dict[str, dict[str, Any]] = {
    "excel.clean": {"label": "Excel 清洗", "ext": ".xlsx", "suffix": "清洗", "accept": ".xlsx,.csv", "field": "file"},
    "excel.aggregate": {"label": "Excel 分组汇总", "ext": ".xlsx", "suffix": "汇总", "accept": ".xlsx,.csv", "field": "file"},
    "docs.batch_replace": {"label": "Word / PPT 批量替换", "ext": ".docx", "suffix": "替换", "accept": ".docx,.pptx", "field": "files"},
    "pdf.watermark": {"label": "PDF 加水印", "ext": ".pdf", "suffix": "水印", "accept": ".pdf", "field": "file"},
    "ppt.chart_from_excel": {"label": "Excel → 图表 PPT", "ext": ".pptx", "suffix": "图表", "accept": ".xlsx,.csv", "field": "file"},
    "docs.inspect": {"label": "文档统一检查", "ext": ".json", "suffix": "检查", "accept": ".docx,.xlsx,.pptx,.pdf,.csv", "field": "file"},
    "pipeline": {"label": "工作流配方（YAML 配方）", "ext": None, "suffix": "流水线", "accept": "", "field": None},
}

# 旧版 office-autopilot 动作名 → 新动作 ID（兼容 / 预设迁移）
_LEGACY_ALIASES = {
    "excel_clean": "excel.clean",
    "excel_summary": "excel.aggregate",
    "word_replace": "docs.batch_replace",
    "pdf_watermark": "pdf.watermark",
    "excel_to_chart_ppt": "ppt.chart_from_excel",
    "workflow": "pipeline",
}

MAX_HISTORY = 100
MIN_INTERVAL = 2
DEFAULT_INTERVAL = 5


def _clean_glob(glob: Any) -> str:
    s = str(glob or "").strip()
    if not s:
        return "*.*"
    return s


def _validate_action_params(action: str, params: Any, config: AppConfig | None = None) -> dict[str, Any]:
    if params in (None, ""):
        params = {}
    if not isinstance(params, dict):
        raise ValidationError("action_params 必须是 JSON 对象", code="invalid_action_params")
    p = dict(params)
    if action == "docs.batch_replace":
        rules = p.get("rules")
        if not isinstance(rules, list) or not rules:
            raise ValidationError("批量替换动作需要参数 rules（替换规则列表）", code="invalid_action_params")
    elif action == "pdf.watermark":
        if not str(p.get("text") or "").strip():
            raise ValidationError("PDF 水印动作需要参数 text（水印文字）", code="invalid_action_params")
    elif action == "excel.aggregate":
        if not p.get("group_by"):
            raise ValidationError("Excel 分组汇总动作需要参数 group_by（分组列）", code="invalid_action_params")
        if not p.get("aggregations"):
            raise ValidationError("Excel 分组汇总动作需要参数 aggregations（聚合规则列表）", code="invalid_action_params")
    elif action == "ppt.chart_from_excel":
        ct = str(p.get("chart_type") or "column").lower()
        if ct not in {"column", "bar", "line", "pie"}:
            raise ValidationError("chart_type 仅支持 column / bar / line / pie", code="invalid_action_params")
        th = str(p.get("theme") or "slate").lower()
        if th not in {"slate", "warm", "mono"}:
            raise ValidationError("theme 仅支持 slate / warm / mono", code="invalid_action_params")
        agg = p.get("aggregate")
        if agg not in (None, "", "none", "sum", "avg", "count"):
            raise ValidationError("aggregate 仅支持 sum / avg / count", code="invalid_action_params")
    elif action == "pipeline":
        recipe_id = str(p.get("recipe_id") or "").strip()
        if not recipe_id:
            raise ValidationError("工作流动作需要参数 recipe_id（配方 ID）", code="invalid_action_params")
        cfg = config or get_config()
        if get_recipe_by_id(recipe_id, cfg) is None:
            raise ValidationError(f"未找到工作流配方：{recipe_id}", code="invalid_action_params")
    return p


def _normalize_rule_fields(data: dict[str, Any], existing: dict[str, Any] | None = None, config: AppConfig | None = None) -> dict[str, Any]:
    base = dict(existing or {})
    for key in (
        "name", "watch_dir", "output_dir", "archive_dir", "error_dir", "file_glob",
        "action", "action_params", "interval_sec", "enabled",
    ):
        if key in data:
            base[key] = data[key]

    name = str(base.get("name") or "").strip()
    watch_dir_raw = str(base.get("watch_dir") or "").strip()
    output_dir_raw = str(base.get("output_dir") or "").strip()
    if not watch_dir_raw:
        raise ValidationError("请填写监控目录 watch_dir", code="missing_field")
    if not output_dir_raw:
        raise ValidationError("请填写输出目录 output_dir", code="missing_field")
    watch_dir = Path(watch_dir_raw).expanduser().resolve()
    output_dir = Path(output_dir_raw).expanduser().resolve()
    if not watch_dir.exists() or not watch_dir.is_dir():
        raise ValidationError(f"监控目录不存在：{watch_dir}", code="dir_not_found")
    if output_dir.exists() and not output_dir.is_dir():
        raise ValidationError(f"输出路径已存在且不是目录：{output_dir}", code="invalid_dir")
    archive_dir = None
    if str(base.get("archive_dir") or "").strip():
        archive_dir = str(Path(str(base["archive_dir"]).strip()).expanduser().resolve())
    error_dir = None
    if str(base.get("error_dir") or "").strip():
        error_dir = str(Path(str(base["error_dir"]).strip()).expanduser().resolve())

    action = str(base.get("action") or "").strip().lower()
    action = _LEGACY_ALIASES.get(action, action)
    if action not in WATCH_ACTIONS:
        raise ValidationError(
            f"不支持的动作：{action or '（空）'}（可选：{', '.join(WATCH_ACTIONS)}）", code="invalid_action"
        )
    params = _validate_action_params(action, base.get("action_params") or {}, config=config)

    try:
        interval = int(base.get("interval_sec", DEFAULT_INTERVAL) if base.get("interval_sec") not in (None, "") else DEFAULT_INTERVAL)
    except (TypeError, ValueError):
        raise ValidationError("interval_sec 必须是整数（秒）", code="invalid_options")
    if interval < MIN_INTERVAL:
        raise ValidationError(f"interval_sec 最小为 {MIN_INTERVAL} 秒", code="invalid_options")
    if interval > 86400:
        raise ValidationError("interval_sec 过大（最大 86400 秒）", code="invalid_options")

    enabled = bool(base["enabled"]) if "enabled" in base else True
    if not name:
        name = f"{action} 监控"
    return {
        "name": name,
        "watch_dir": str(watch_dir),
        "output_dir": str(output_dir),
        "archive_dir": archive_dir,
        "error_dir": error_dir,
        "file_glob": _clean_glob(base.get("file_glob")),
        "action": action,
        "action_params": params,
        "interval_sec": interval,
        "enabled": enabled,
    }


def _file_fingerprint(path: Path) -> dict[str, Any]:
    st = path.stat()
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return {
        "path": str(path.resolve()),
        "sha256": h.hexdigest(),
        "mtime": int(st.st_mtime_ns),
        "size": st.st_size,
    }


def _same_fingerprint(a: dict[str, Any] | None, b: dict[str, Any]) -> bool:
    return bool(a and a.get("sha256") == b["sha256"] and a.get("mtime") == b["mtime"] and a.get("size") == b["size"])


def _move_unique(src: Path, dest_dir: Path, name: str | None = None) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    used = {p.name for p in dest_dir.iterdir() if p.is_file()}
    target = dest_dir / unique_name(used, name or src.name)
    try:
        os.replace(src, target)
    except OSError:
        shutil.move(str(src), str(target))
    return target


class WatchManager:
    """监控规则管理 + 单次扫描 + 后台轮询（线程安全）。"""

    def __init__(self, data_dir: str | Path, config: AppConfig | None = None, history_limit: int = MAX_HISTORY):
        self.config = config or get_config()
        self.data_dir = Path(data_dir)
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.rules_file = self.data_dir / "watchers.json"
        self.state_file = self.data_dir / "watch_state.json"
        self.history_file = self.data_dir / "watch_history.json"
        self.history_limit = max(1, int(history_limit))
        self._lock = threading.RLock()
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._only_rule: str | None = None
        self._last_scan_mono: dict[str, float] = {}
        self._last_scan_iso: str | None = None

    # ------------------------------------------------------------------
    # 持久化
    # ------------------------------------------------------------------
    def _read_json_safe(self, path: Path, default: Any) -> Any:
        if not path.exists():
            return default
        try:
            return read_json(path)
        except Exception:
            return default

    def _load_rules(self) -> list[dict[str, Any]]:
        data = self._read_json_safe(self.rules_file, {"rules": []})
        rules = data.get("rules") if isinstance(data, dict) else data
        return [r for r in (rules or []) if isinstance(r, dict) and r.get("id")]

    def _save_rules(self, rules: list[dict[str, Any]]) -> None:
        write_json(self.rules_file, {"rules": rules})

    def _load_state(self) -> dict[str, Any]:
        data = self._read_json_safe(self.state_file, {"rules": {}})
        if not isinstance(data, dict) or not isinstance(data.get("rules"), dict):
            return {"rules": {}}
        return data

    def _save_state(self, state: dict[str, Any]) -> None:
        write_json(self.state_file, state)

    def _load_history(self) -> list[dict[str, Any]]:
        data = self._read_json_safe(self.history_file, {"history": []})
        hist = data.get("history") if isinstance(data, dict) else data
        return [e for e in (hist or []) if isinstance(e, dict)]

    def _save_history(self, history: list[dict[str, Any]]) -> None:
        write_json(self.history_file, {"history": history[: self.history_limit]})

    # ------------------------------------------------------------------
    # 规则 CRUD
    # ------------------------------------------------------------------
    def list_rules(self) -> list[dict[str, Any]]:
        with self._lock:
            return self._load_rules()

    def get_rule(self, rule_id: str) -> dict[str, Any]:
        for r in self.list_rules():
            if r["id"] == rule_id:
                return r
        raise ValidationError(f"监控规则不存在：{rule_id}", code="file_not_found")

    def add_rule(self, data: dict[str, Any], rule_id: str | None = None) -> dict[str, Any]:
        if not isinstance(data, dict):
            raise ValidationError("规则必须是 JSON 对象", code="invalid_rule")
        fields = _normalize_rule_fields(data, config=self.config)
        with self._lock:
            rules = self._load_rules()
            if rule_id:
                rid = rule_id
                rules = [r for r in rules if r.get("id") != rid]
            else:
                rid = new_id("watch")
            now = now_iso()
            rule = {"id": rid, **fields, "created_at": now, "updated_at": now}
            rules.append(rule)
            self._save_rules(rules)
        Path(rule["output_dir"]).mkdir(parents=True, exist_ok=True)
        return rule

    def update_rule(self, rule_id: str, patch: dict[str, Any]) -> dict[str, Any]:
        if not isinstance(patch, dict):
            raise ValidationError("更新内容必须是 JSON 对象", code="invalid_rule")
        with self._lock:
            rules = self._load_rules()
            idx = next((i for i, r in enumerate(rules) if r.get("id") == rule_id), None)
            if idx is None:
                raise ValidationError(f"监控规则不存在：{rule_id}", code="file_not_found")
            existing = rules[idx]
            fields = _normalize_rule_fields(patch, existing, config=self.config)
            updated = {
                **existing, **fields, "id": rule_id,
                "created_at": existing.get("created_at") or now_iso(), "updated_at": now_iso(),
            }
            rules[idx] = updated
            self._save_rules(rules)
        Path(updated["output_dir"]).mkdir(parents=True, exist_ok=True)
        return updated

    def remove_rule(self, rule_id: str) -> dict[str, Any]:
        with self._lock:
            rules = self._load_rules()
            kept = [r for r in rules if r.get("id") != rule_id]
            if len(kept) == len(rules):
                raise ValidationError(f"监控规则不存在：{rule_id}", code="file_not_found")
            self._save_rules(kept)
            state = self._load_state()
            state["rules"].pop(rule_id, None)
            self._save_state(state)
            self._last_scan_mono.pop(rule_id, None)
        return {"deleted": rule_id}

    # ------------------------------------------------------------------
    # 历史
    # ------------------------------------------------------------------
    def history(self, limit: int = 50, rule_id: str | None = None) -> list[dict[str, Any]]:
        with self._lock:
            hist = self._load_history()
        if rule_id:
            hist = [e for e in hist if e.get("rule_id") == rule_id]
        return hist[: max(1, int(limit))]

    def clear_history(self) -> dict[str, Any]:
        with self._lock:
            self._save_history([])
        return {"cleared": True}

    # ------------------------------------------------------------------
    # 动作执行（在独立 RunSandbox 中执行）
    # ------------------------------------------------------------------
    def _run_action(self, rule: dict[str, Any], src: Path, stage: Path) -> dict[str, Any]:
        action = _LEGACY_ALIASES.get(rule["action"], rule["action"])
        params = dict(rule.get("action_params") or {})
        meta = WATCH_ACTIONS[action]
        sb = RunSandbox.create(stage / "runs", f"watch.{action}")

        if action == "pipeline":
            recipe_id = str(params.get("recipe_id") or "").strip()
            found = get_recipe_by_id(recipe_id, self.config)
            if found is None:
                raise ValidationError(f"未找到工作流配方：{recipe_id}", code="file_not_found")
            spec, _is_builtin = found
            inputs: dict[str, Any] = {}
            for k, v in (params.get("inputs") or {}).items():
                in_spec = spec.inputs.get(k)
                if in_spec is not None and in_spec.type == "string":
                    inputs[k] = str(v)
            file_inputs = [
                (k, s) for k, s in spec.inputs.items() if s.type in ("file", "file_list")
            ]
            if not file_inputs:
                raise ValidationError("该配方没有文件输入项，无法用于文件夹监控", code="invalid_action_params")
            wanted = str(params.get("input_key") or "").strip()
            target = next((it for it in file_inputs if wanted and it[0] == wanted), None) or file_inputs[0]
            key, in_spec = target
            inputs[key] = [str(src)] if in_spec.type == "file_list" else str(src)
            report = run_pipeline(spec, inputs, sb, allow_local_image_paths=False, restrict_paths_to_sandbox=False)
        else:
            params.pop("file", None)
            params.pop("files", None)
            field = meta.get("field")
            if field == "files":
                params["files"] = [str(src)]
            elif field:
                params[field] = str(src)
            desc = ACTION_REGISTRY[action]
            report = desc.handler(params, sb, None, False, None)

        if report.status not in {"success", "partial_success"}:
            raise ValidationError(report.error or f"动作 {action} 执行失败", code="action_failed")
        outputs = [Path(p) for p in report.outputs if Path(p).is_file()]
        if not outputs:
            raise ValidationError("动作未产生任何输出文件", code="no_output")
        warnings = [w.message for w in report.warnings]
        detail_parts = [f"{k}={v}" for k, v in (report.metrics or {}).items()]
        detail = f"{action} · " + "，".join(detail_parts[:4]) if detail_parts else action
        return {"outputs": outputs, "detail": detail, "warnings": warnings}

    def _check_compatible(self, rule: dict[str, Any], src: Path) -> str | None:
        action = _LEGACY_ALIASES.get(rule["action"], rule["action"])
        accept = WATCH_ACTIONS[action]["accept"]
        if not accept:
            return None
        ext = src.suffix.lower()
        allowed = {a.strip().lower() for a in accept.split(",") if a.strip()}
        if ext not in allowed:
            return f"文件类型 {ext or '（无扩展名）'} 不适用于动作「{WATCH_ACTIONS[action]['label']}」（需要 {accept}）"
        return None

    def _list_files(self, rule: dict[str, Any]) -> list[Path]:
        watch = Path(rule["watch_dir"])
        if not watch.exists() or not watch.is_dir():
            raise ValidationError(f"监控目录不存在：{watch}", code="dir_not_found")
        patterns = [p.strip() for p in re.split(r"[;,，；]", str(rule.get("file_glob") or "*.*")) if p.strip()]
        found: dict[str, Path] = {}
        for pat in patterns:
            try:
                for p in watch.glob(pat):
                    if p.is_file():
                        found[str(p.resolve())] = p
            except Exception:
                continue
        out: list[Path] = []
        for p in found.values():
            name = p.name
            if name.startswith("~$") or name.startswith(".~lock") or name.startswith("."):
                continue
            if name.endswith((".tmp", ".part", ".crdownload")):
                continue
            out.append(p)
        out.sort(key=lambda p: (p.stat().st_mtime, p.name))
        return out

    # ------------------------------------------------------------------
    # 单次扫描
    # ------------------------------------------------------------------
    def scan_once(self, rule_id: str | None = None, force: bool = False) -> dict[str, Any]:
        with self._lock:
            rules = self._load_rules()
            if rule_id:
                rules = [r for r in rules if r.get("id") == rule_id]
                if not rules:
                    raise ValidationError(f"监控规则不存在：{rule_id}", code="file_not_found")
            else:
                rules = [r for r in rules if r.get("enabled")]
            state = self._load_state()
            state_rules = state.setdefault("rules", {})
            history = self._load_history()
            new_events: list[dict[str, Any]] = []
            counts = {"scanned": 0, "processed": 0, "errors": 0, "skipped": 0, "unchanged": 0}
            ts_iso = now_iso()

            for rule in rules:
                rid = rule["id"]
                processed_map = state_rules.setdefault(rid, {})
                action = _LEGACY_ALIASES.get(rule["action"], rule["action"])
                meta = WATCH_ACTIONS.get(action, WATCH_ACTIONS["excel.clean"])
                try:
                    files = self._list_files(rule)
                except Exception as exc:  # noqa: BLE001
                    evt = self._event(rule, None, "error", None, str(exc), str(getattr(exc, "code", "scan_error")))
                    new_events.append(evt)
                    counts["errors"] += 1
                    self._last_scan_mono[rid] = time.monotonic()
                    continue

                for src in files:
                    counts["scanned"] += 1
                    try:
                        fp = _file_fingerprint(src)
                    except Exception as exc:  # noqa: BLE001
                        evt = self._event(rule, src.name, "error", None, f"无法读取文件：{exc}")
                        new_events.append(evt)
                        counts["errors"] += 1
                        continue
                    key = fp["path"]
                    prev = processed_map.get(key)
                    if not force and _same_fingerprint(prev, fp):
                        counts["unchanged"] += 1
                        continue

                    t0 = time.monotonic()
                    stage = Path(tempfile.mkdtemp(prefix="watch_stage_", dir=str(self.data_dir)))
                    try:
                        if src.stat().st_size == 0:
                            evt = self._event(rule, src.name, "skipped", None, "空文件（0 字节），已跳过", sha256=fp["sha256"], size=0)
                            new_events.append(evt)
                            counts["skipped"] += 1
                            processed_map[key] = {**fp, "status": "skipped", "processed_at": now_iso()}
                            continue
                        bad = self._check_compatible(rule, src)
                        if bad:
                            evt = self._event(rule, src.name, "skipped", None, bad, sha256=fp["sha256"], size=fp["size"])
                            new_events.append(evt)
                            counts["skipped"] += 1
                            processed_map[key] = {**fp, "status": "skipped", "processed_at": now_iso()}
                            continue

                        res = self._run_action(rule, src, stage)
                        out_dir = Path(rule["output_dir"])
                        out_dir.mkdir(parents=True, exist_ok=True)
                        final_outputs: list[Path] = []
                        used = {p.name for p in out_dir.iterdir() if p.is_file()}
                        for i, op in enumerate(res["outputs"]):
                            ext = op.suffix.lower() or (meta["ext"] or ".out")
                            if i == 0 and meta.get("suffix"):
                                fname = unique_name(used, f"{safe_stem(src.stem, '输出', 50)}_{meta['suffix']}{ext}")
                            else:
                                fname = unique_name(used, op.name)
                            used.add(fname)
                            target = out_dir / fname
                            try:
                                os.replace(op, target)
                            except OSError:
                                shutil.copy2(op, target)
                            final_outputs.append(target)
                        if not final_outputs:
                            raise ValidationError("动作未产生任何输出文件", code="no_output")

                        archived = None
                        warnings = list(res.get("warnings", []))
                        if rule.get("archive_dir"):
                            try:
                                archived = str(_move_unique(src, Path(rule["archive_dir"])))
                            except Exception as exc:  # noqa: BLE001
                                warnings.append(f"归档源文件失败：{exc}")

                        evt = self._event(
                            rule, src.name, "ok", str(final_outputs[0]), res.get("detail", ""),
                            outputs=[str(p) for p in final_outputs],
                            duration_ms=int((time.monotonic() - t0) * 1000),
                            sha256=fp["sha256"], size=fp["size"], warnings=warnings, archived=archived,
                        )
                        new_events.append(evt)
                        counts["processed"] += 1
                        processed_map[key] = {**fp, "status": "ok", "processed_at": now_iso(), "output": str(final_outputs[0])}
                    except Exception as exc:  # noqa: BLE001
                        detail = str(exc)
                        code = getattr(exc, "code", "action_error")
                        quarantined = None
                        if rule.get("error_dir"):
                            try:
                                quarantined = str(_move_unique(src, Path(rule["error_dir"])))
                            except Exception:
                                quarantined = None
                        evt = self._event(
                            rule, src.name, "error", None, detail,
                            duration_ms=int((time.monotonic() - t0) * 1000),
                            sha256=fp["sha256"], size=fp["size"], error_code=code, quarantined=quarantined,
                        )
                        new_events.append(evt)
                        counts["errors"] += 1
                        processed_map[key] = {**fp, "status": "error", "processed_at": now_iso(), "error": detail}
                    finally:
                        shutil.rmtree(stage, ignore_errors=True)

                self._last_scan_mono[rid] = time.monotonic()

            if new_events:
                history = list(reversed(new_events)) + history
                history = history[: self.history_limit]
                self._save_history(history)
            self._save_state(state)
            self._last_scan_iso = ts_iso
            return {
                **counts, "events": new_events, "rules_scanned": len(rules),
                "time": ts_iso, "history_total": len(history),
            }

    def _event(
        self, rule: dict[str, Any], filename: str | None, status: str, output: str | None, detail: str,
        error_code: str | None = None, outputs: list[str] | None = None, duration_ms: int = 0,
        sha256: str | None = None, size: int | None = None, warnings: list[str] | None = None,
        archived: str | None = None, quarantined: str | None = None,
    ) -> dict[str, Any]:
        evt: dict[str, Any] = {
            "id": new_id("evt"),
            "time": now_iso(),
            "rule_id": rule.get("id"),
            "rule_name": rule.get("name"),
            "action": rule.get("action"),
            "filename": filename or "（目录）",
            "status": status,
            "output": output,
            "outputs": outputs or ([output] if output else []),
            "detail": detail or "",
            "duration_ms": duration_ms,
        }
        if error_code:
            evt["error_code"] = error_code
        if sha256:
            evt["sha256"] = sha256
        if size is not None:
            evt["size"] = size
            evt["size_human"] = human_size(size)
        if warnings:
            evt["warnings"] = warnings
        if archived:
            evt["archived"] = archived
        if quarantined:
            evt["quarantined"] = quarantined
        return evt

    # ------------------------------------------------------------------
    # 后台轮询
    # ------------------------------------------------------------------
    def status(self) -> dict[str, Any]:
        rules = self.list_rules()
        running = bool(self._thread and self._thread.is_alive())
        return {
            "running": running,
            "only_rule": self._only_rule,
            "rules_total": len(rules),
            "rules_enabled": sum(1 for r in rules if r.get("enabled")),
            "last_scan": self._last_scan_iso,
            "data_dir": str(self.data_dir),
        }

    def start(self, rule_id: str | None = None) -> dict[str, Any]:
        with self._lock:
            if self._thread and self._thread.is_alive():
                if rule_id is None or rule_id == self._only_rule:
                    return self.status()
                self._stop_event.set()
                self._thread.join(timeout=3)
            self._only_rule = rule_id
            self._stop_event.clear()
            self._thread = threading.Thread(target=self._loop, name="officeautopilot-watch", daemon=True)
            self._thread.start()
        return self.status()

    def stop(self, timeout: float = 5.0) -> dict[str, Any]:
        self._stop_event.set()
        t = self._thread
        if t and t.is_alive() and t is not threading.current_thread():
            t.join(timeout=timeout)
        self._thread = None
        self._only_rule = None
        return self.status()

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                rules = self._load_rules()
                for rule in rules:
                    if self._stop_event.is_set():
                        break
                    rid = rule["id"]
                    if self._only_rule and rid != self._only_rule:
                        continue
                    if not rule.get("enabled"):
                        continue
                    interval = max(MIN_INTERVAL, int(rule.get("interval_sec") or DEFAULT_INTERVAL))
                    last = self._last_scan_mono.get(rid, 0.0)
                    if time.monotonic() - last >= interval:
                        try:
                            self.scan_once(rid)
                        except Exception:
                            self._last_scan_mono[rid] = time.monotonic()
            except Exception:
                pass
            self._stop_event.wait(0.35)

    def run_forever(self, rule_id: str | None = None, max_seconds: float | None = None) -> dict[str, Any]:
        """前台阻塞运行（CLI ``watch run`` 使用）：启动轮询直到超时或 Ctrl+C。"""
        before_ids = {e.get("id") for e in self.history(limit=self.history_limit)}
        self.start(rule_id)
        started = time.monotonic()
        try:
            while max_seconds is None or time.monotonic() - started < float(max_seconds):
                time.sleep(0.2)
        except KeyboardInterrupt:
            pass
        finally:
            st = self.stop()
        hist = self.history(limit=self.history_limit)
        new_events = [e for e in hist if e.get("id") not in before_ids]
        new_events.reverse()
        return {
            **st, "events": new_events,
            "processed": sum(1 for e in new_events if e.get("status") == "ok"),
            "errors": sum(1 for e in new_events if e.get("status") == "error"),
            "skipped": sum(1 for e in new_events if e.get("status") == "skipped"),
        }

    # ------------------------------------------------------------------
    # 一键示例预设
    # ------------------------------------------------------------------
    def create_demo_preset(self, sample_dir: str | Path | None = None) -> dict[str, Any]:
        src_dir = Path(sample_dir) if sample_dir else runtime.get_sample_data_dir()
        needed = ["月度销售数据.xlsx", "示例合同.pdf"]
        missing = [n for n in needed if not (src_dir / n).exists()]
        if missing:
            raise ValidationError(f"示例数据目录缺少文件：{', '.join(missing)}（{src_dir}）", code="file_not_found")
        base = self.data_dir / "watch_demo"
        inbox = base / "inbox"
        outputs = base / "outputs"
        archive = base / "archive"
        errors = base / "errors"
        for d in (inbox, outputs, archive, errors):
            d.mkdir(parents=True, exist_ok=True)
        for n in needed:
            shutil.copy(src_dir / n, inbox / n)
        with self._lock:
            state = self._load_state()
            for rid in ("watch_demo_sales", "watch_demo_contract"):
                state["rules"].pop(rid, None)
            for p in (inbox / n for n in needed):
                for rmap in state["rules"].values():
                    rmap.pop(str(p.resolve()), None)
            self._save_state(state)
        rules = self.list_rules()
        existing = {r["id"]: r for r in rules}
        specs = [
            {
                "name": "示例 · 月度销售 → 图表 PPT",
                "watch_dir": str(inbox), "output_dir": str(outputs),
                "archive_dir": str(archive), "error_dir": str(errors),
                "file_glob": "月度销售数据.xlsx", "action": "ppt.chart_from_excel",
                "action_params": {
                    "chart_type": "column", "aggregate": "sum",
                    "category_column": "月份", "value_columns": ["销售额", "订单数"],
                    "theme": "slate", "title": "月度销售数据分析",
                    "output_name": "月度销售数据分析_图表.pptx",
                },
                "interval_sec": 5, "enabled": True,
            },
            {
                "name": "示例 · 合同 PDF 加水印",
                "watch_dir": str(inbox), "output_dir": str(outputs),
                "archive_dir": str(archive), "error_dir": str(errors),
                "file_glob": "示例合同.pdf", "action": "pdf.watermark",
                "action_params": {"text": "内部资料 · 仅供内部使用", "opacity": 0.15, "font_size": 48, "angle": 45},
                "interval_sec": 5, "enabled": True,
            },
        ]
        out_rules = []
        for rid, spec in zip(("watch_demo_sales", "watch_demo_contract"), specs):
            if rid in existing:
                out_rules.append(self.update_rule(rid, spec))
            else:
                out_rules.append(self.add_rule(spec, rule_id=rid))
        return {
            "rules": out_rules, "inbox": str(inbox), "outputs": str(outputs),
            "archive": str(archive), "errors": str(errors), "copied": needed,
        }


# 兼容别名（旧版 office-autopilot 命名）
ACTIONS = WATCH_ACTIONS
