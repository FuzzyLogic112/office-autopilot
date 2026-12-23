#!/usr/bin/env python3
"""OfficeAutoPilot 本地 Web 工作台后端（Flask，仅监听本机回环地址）。

运行：``python server.py`` 或 ``python cli.py serve``，默认 http://127.0.0.1:8765/
所有接口都只读写本地 ``data/`` 目录与 ``outputs/`` 输出目录，不访问任何外部网络。
"""
from __future__ import annotations

import json
import os
import re
import shutil
import signal
import sys
import tempfile
import threading
import time
import traceback
import webbrowser
from functools import wraps
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from flask import Flask, jsonify, request, send_file, send_from_directory
from werkzeug.exceptions import HTTPException, RequestEntityTooLarge

from engine import APP_NAME, APP_NAME_CN, __version__
from engine import batch_fill as bf
from engine import chart_ppt as cp
from engine import excel_tools as ex
from engine import pdf_tools as pdft
from engine import ppt_tools as pt
from engine import word_tools as wt
from engine.blueprint import THEMES, generate_deck, validate_blueprint
from engine.convert import convert_to_pdf, get_libreoffice_status
from engine.doctor import doctor_report
from engine.inspect import inspect_file, scan_placeholders
from engine.jobs import load_jobs, log_job
from engine.samples import default_blueprint, make_all_samples
from engine.util import (
    EngineError,
    ValidationError,
    action_dir,
    ensure_within,
    format_value,
    human_size,
    new_id,
    now_iso,
    safe_filename,
    safe_stem,
    write_json,
)
from engine.watcher import ACTIONS as WATCH_ACTIONS, WatchManager
from engine.workflow import default_workflow_recipe, load_recipe, run_workflow, validate_recipe

ROOT = Path(__file__).resolve().parent
WEB_DIR = ROOT / "web"
ALLOWED_UPLOAD_EXT = {".docx", ".xlsx", ".csv", ".pptx", ".json", ".pdf"}
JOB_ID_RE = re.compile(r"^[A-Za-z0-9_\-]{1,80}$")
MAX_FILES_PER_UPLOAD = 30
MAX_CONTENT_LENGTH = 200 * 1024 * 1024

_DEFAULT_DOWNLOADS = object()


def _json_body() -> Dict[str, Any]:
    data = request.get_json(silent=True)
    if data is None:
        if request.data:
            raise ValidationError("请求体不是合法的 JSON", code="invalid_json")
        return {}
    if not isinstance(data, dict):
        raise ValidationError("请求体必须是 JSON 对象", code="invalid_json")
    return data


def create_app(data_dir: Optional["str | Path"] = None,
               downloads_dir: Any = _DEFAULT_DOWNLOADS,
               testing: bool = False) -> Flask:
    data_root = Path(data_dir).resolve() if data_dir else (
        Path(os.environ.get("OAP_DATA_DIR")).resolve() if os.environ.get("OAP_DATA_DIR") else (ROOT / "data"))
    uploads_root = data_root / "uploads"
    outputs_root = data_root / "outputs"
    recipes_root = data_root / "recipes"
    samples_dir = data_root / "samples"
    jobs_file = data_root / "jobs.json"
    sample_meta_file = data_root / "sample_job.json"
    for d in (uploads_root, outputs_root, recipes_root, samples_dir):
        d.mkdir(parents=True, exist_ok=True)

    if downloads_dir is _DEFAULT_DOWNLOADS:
        if getattr(sys, "frozen", False):
            # 独立可执行文件：不向临时解压目录的父级写 downloads，改存到数据目录下
            downloads_path: Optional[Path] = data_root / "downloads"
        else:
            # 工作区 downloads 目录（/workspace/downloads/office-autopilot-samples）
            downloads_path = ROOT.parent.parent / "downloads" / "office-autopilot-samples"
    elif downloads_dir is None:
        downloads_path = None
    else:
        downloads_path = Path(downloads_dir)

    app = Flask(__name__, static_folder=str(WEB_DIR), static_url_path="/static")
    app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH
    app.config["JSON_AS_ASCII"] = False
    app.json.ensure_ascii = False
    app.config["TESTING"] = testing

    # 文件夹监控管理器（数据目录下持久化规则 / 指纹 / 历史）
    watch_manager = WatchManager(data_root)
    app.extensions["watch_manager"] = watch_manager
    watch_service_file = data_root / "watch_service.json"

    # ------------------------------------------------------------------
    # 错误处理
    # ------------------------------------------------------------------
    @app.errorhandler(EngineError)
    def _handle_engine_error(exc: EngineError):
        return jsonify({"ok": False, "error": exc.to_dict()}), 400

    @app.errorhandler(RequestEntityTooLarge)
    def _handle_413(exc):
        return jsonify({"ok": False, "error": {"code": "file_too_large",
                                               "message": "上传文件过大（单次请求上限 200 MB）"}}), 413

    @app.errorhandler(HTTPException)
    def _handle_http(exc: HTTPException):
        if request.path.startswith("/api/"):
            return jsonify({"ok": False, "error": {"code": f"http_{exc.code}", "message": exc.description or str(exc)}}), exc.code
        return exc

    @app.errorhandler(Exception)
    def _handle_unexpected(exc: Exception):
        app.logger.error("Unhandled error: %s\n%s", exc, traceback.format_exc())
        if request.path.startswith("/api/"):
            return jsonify({"ok": False, "error": {"code": "internal_error", "message": f"服务器内部错误：{exc}"}}), 500
        raise exc

    def api(fn):
        @wraps(fn)
        def wrapper(*a, **kw):
            try:
                return fn(*a, **kw)
            except EngineError as exc:
                return jsonify({"ok": False, "error": exc.to_dict()}), 400
            except Exception as exc:  # noqa: BLE001
                app.logger.error("API error in %s: %s\n%s", fn.__name__, exc, traceback.format_exc())
                return jsonify({"ok": False, "error": {"code": "internal_error", "message": f"处理失败：{exc}"}}), 500
        return wrapper

    def ok(data: Any, status: int = 200):
        return jsonify({"ok": True, "data": data}), status

    # ------------------------------------------------------------------
    # 路径辅助
    # ------------------------------------------------------------------
    def _check_job_id(job_id: Any) -> str:
        j = str(job_id or "")
        if not JOB_ID_RE.match(j):
            raise ValidationError("无效的任务 ID", code="invalid_job_id")
        return j

    def _check_file_name(name: Any) -> str:
        s = str(name or "").strip()
        if not s or "/" in s or "\\" in s or ".." in s or s in (".", ".."):
            raise ValidationError("无效的文件名", code="invalid_filename")
        return s

    def _upload_path(job_id: Any, file: Any) -> Path:
        j = _check_job_id(job_id)
        f = _check_file_name(file)
        base = uploads_root / j
        path = base / f
        ensure_within(base, path)
        if not path.exists() or not path.is_file():
            raise ValidationError(f"找不到已上传的文件：{f}（任务 {j}）", code="file_not_found")
        return path

    def _ref_path(ref: Any, default_job: Any = None) -> Tuple[str, str, Path]:
        if isinstance(ref, str):
            job_id, file = default_job, ref
        elif isinstance(ref, dict):
            job_id, file = ref.get("job_id", default_job), ref.get("file")
        else:
            raise ValidationError("文件引用格式错误：需要 {job_id, file}", code="invalid_ref")
        job_id = _check_job_id(job_id)
        p = _upload_path(job_id, file)
        return job_id, str(file), p

    def _inputs_from_body(body: Dict[str, Any], key: str = "inputs") -> Tuple[str, List[Tuple[str, str, Path]]]:
        raw = body.get(key)
        default_job = body.get("job_id")
        if raw is None and "file" in body:
            raw = [{"job_id": body.get("job_id"), "file": body.get("file")}]
        if isinstance(raw, (str, dict)):
            raw = [raw]
        if not isinstance(raw, list) or not raw:
            raise ValidationError("请先上传并选择至少一个文件", code="no_inputs")
        if len(raw) > 60:
            raise ValidationError("单次最多处理 60 个文件", code="too_many_files")
        out = [_ref_path(r, default_job) for r in raw]
        primary_job = out[0][0]
        return primary_job, out

    def _new_action(primary_job: str, action: str) -> Tuple[Path, str]:
        adir = action_dir(outputs_root, primary_job, action)
        rel = adir.relative_to(outputs_root / primary_job).as_posix()
        return adir, rel

    def _url(job_id: str, rel: str) -> str:
        return f"/api/download/{job_id}/{rel}"

    def _download(job_id: str, path: Path, label: Optional[str] = None, primary: bool = False) -> Dict[str, Any]:
        rel = path.resolve().relative_to((outputs_root / job_id).resolve()).as_posix()
        return {"name": path.name, "label": label or path.name, "url": _url(job_id, rel),
                "size": path.stat().st_size, "size_human": human_size(path.stat().st_size),
                "primary": primary}

    def _log(kind: str, title: str, summary: str, downloads: Optional[List[Dict[str, Any]]] = None,
             job_id: Optional[str] = None, status: str = "ok") -> Dict[str, Any]:
        return log_job(jobs_file, kind, title, summary, status=status,
                       downloads=[{"name": d["name"], "url": d["url"]} for d in (downloads or [])], job_id=job_id)

    def _zip_outputs(adir: Path, zip_name: str, files: List[Path]) -> Path:
        from engine.util import zip_files, unique_name

        names = []
        used = set()
        for f in files:
            n = unique_name(used, f.name)
            used.add(n)
            names.append(n)
        return zip_files(files, adir / zip_name, names)

    # ------------------------------------------------------------------
    # 页面与基础
    # ------------------------------------------------------------------
    @app.get("/")
    def index():
        resp = send_from_directory(WEB_DIR, "index.html")
        resp.headers["Cache-Control"] = "no-store"
        return resp

    @app.after_request
    def _no_cache_api(resp):
        if request.path.startswith("/api/") or request.path.startswith("/static/"):
            resp.headers["Cache-Control"] = "no-store"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        return resp

    @app.get("/api/health")
    def health():
        return ok({"app": APP_NAME, "app_cn": APP_NAME_CN, "version": __version__,
                   "zero_ai": True, "offline": True, "time": now_iso()})

    @app.get("/api/doctor")
    @api
    def api_doctor():
        return ok(doctor_report())

    @app.get("/api/jobs")
    @api
    def api_jobs():
        return ok({"jobs": load_jobs(jobs_file, 30)})

    # ------------------------------------------------------------------
    # 上传
    # ------------------------------------------------------------------
    @app.post("/api/upload")
    @api
    def api_upload():
        files = request.files.getlist("files")
        if not files:
            raise ValidationError("没有收到文件（字段名应为 files）", code="no_files")
        if len(files) > MAX_FILES_PER_UPLOAD:
            raise ValidationError(f"单次最多上传 {MAX_FILES_PER_UPLOAD} 个文件", code="too_many_files")
        existing_job = request.form.get("job_id")
        if existing_job:
            job_id = _check_job_id(existing_job)
            (uploads_root / job_id).mkdir(parents=True, exist_ok=True)
        else:
            job_id = new_id("job")
            (uploads_root / job_id).mkdir(parents=True, exist_ok=True)
        saved = []
        for f in files:
            raw_name = f.filename or ""
            if not raw_name:
                continue
            name = safe_filename(Path(raw_name.replace("\\", "/")).name, fallback="upload")
            ext = Path(name).suffix.lower()
            if ext not in ALLOWED_UPLOAD_EXT:
                raise ValidationError(
                    f"不支持上传 {name} 这种文件类型（支持 .docx / .xlsx / .pptx / .csv / .json / .pdf）",
                    code="unsupported_file_type",
                )
            dest = uploads_root / job_id / name
            f.save(str(dest))
            saved.append({"name": name, "size": dest.stat().st_size,
                          "size_human": human_size(dest.stat().st_size),
                          "kind": ext.lstrip(".")})
        if not saved:
            raise ValidationError("没有有效的上传文件", code="no_files")
        return ok({"job_id": job_id, "files": saved})

    # ------------------------------------------------------------------
    # 示例文件
    # ------------------------------------------------------------------
    def _ensure_sample_job() -> Tuple[str, List[Dict[str, Any]]]:
        if not samples_dir.exists() or not any(samples_dir.glob("*")):
            make_all_samples(samples_dir)
        job_id = None
        if sample_meta_file.exists():
            try:
                job_id = json.loads(sample_meta_file.read_text(encoding="utf-8")).get("job_id")
            except Exception:
                job_id = None
        if not job_id or not (uploads_root / job_id).exists():
            job_id = new_id("sample")
            (uploads_root / job_id).mkdir(parents=True, exist_ok=True)
            write_json(sample_meta_file, {"job_id": job_id, "created_at": now_iso()})
        # 保证上传目录里有全部示例（覆盖同步，避免旧版本残留）
        for p in samples_dir.iterdir():
            if p.is_file():
                shutil.copy2(p, uploads_root / job_id / p.name)
        files = []
        for p in sorted(samples_dir.iterdir(), key=lambda x: x.name):
            if not p.is_file():
                continue
            meta = _sample_meta().get(p.name, {})
            files.append({
                "name": p.name, "stored_name": p.name, "kind": p.suffix.lstrip(".").lower(),
                "size": p.stat().st_size, "size_human": human_size(p.stat().st_size),
                "description": meta.get("desc", ""), "use_for": meta.get("use", ""),
                "url": f"/api/sample-download/{p.name}", "job_id": job_id,
            })
        return job_id, files

    def _sample_meta() -> Dict[str, Dict[str, str]]:
        try:
            from engine.samples import SAMPLE_DESCRIPTIONS
            return SAMPLE_DESCRIPTIONS
        except Exception:
            return {}

    @app.post("/api/samples/generate")
    @api
    def api_samples_generate():
        res = make_all_samples(samples_dir)
        copied_to: List[str] = []
        if downloads_path is not None:
            try:
                downloads_path.mkdir(parents=True, exist_ok=True)
                for f in res["files"]:
                    shutil.copy2(samples_dir / f["name"], downloads_path / f["name"])
                    copied_to.append(str(downloads_path / f["name"]))
            except Exception:
                copied_to = []
        job_id, files = _ensure_sample_job()
        dl = _log("samples", "生成示例文件", f"生成 {len(files)} 个中文业务示例文件", job_id=job_id)
        # 示例下载地址（file:/// 直接指向 downloads 目录，方便在文件管理器打开）
        return ok({"job_id": job_id, "files": files, "count": len(files),
                   "samples_dir": str(samples_dir), "downloads_dir": str(downloads_path) if downloads_path else None,
                   "copied_to": copied_to, "log": dl})

    @app.get("/api/samples")
    @api
    def api_samples_get():
        files_now = [p for p in samples_dir.iterdir() if p.is_file()] if samples_dir.exists() else []
        if not files_now:
            return ok({"job_id": None, "files": [], "count": 0,
                       "samples_dir": str(samples_dir), "downloads_dir": str(downloads_path) if downloads_path else None})
        job_id, files = _ensure_sample_job()
        return ok({"job_id": job_id, "files": files, "count": len(files),
                   "samples_dir": str(samples_dir), "downloads_dir": str(downloads_path) if downloads_path else None})

    @app.get("/api/sample-download/<path:name>")
    def sample_download(name: str):
        safe = _check_file_name(name)
        path = samples_dir / safe
        ensure_within(samples_dir, path)
        if not path.exists():
            raise ValidationError("示例文件不存在，请先点击「生成并体验示例文件」", code="file_not_found")
        return send_file(path, as_attachment=True, download_name=path.name)

    @app.get("/api/ppt/blueprint/sample")
    @api
    def api_blueprint_sample():
        bp = default_blueprint()
        return ok({"blueprint": bp, "text": json.dumps(bp, ensure_ascii=False, indent=2),
                   "themes": {k: v["label"] for k, v in THEMES.items()}})

    # ------------------------------------------------------------------
    # 表格预览 / 检查
    # ------------------------------------------------------------------
    @app.post("/api/table/preview")
    @api
    def api_table_preview():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        prof = ex.table_profile(path, sheet=body.get("sheet") or None)
        prof["job_id"] = job_id
        prof["file"] = name
        return ok(prof)

    @app.post("/api/inspect")
    @api
    def api_inspect():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        info = inspect_file(path)
        info["name"] = name
        info.pop("file", None)
        return ok(info)

    # ------------------------------------------------------------------
    # 模板批量生成
    # ------------------------------------------------------------------
    def _bf_params(body: Dict[str, Any]):
        t_job = _check_job_id(body.get("template_job_id") or body.get("job_id"))
        d_job = _check_job_id(body.get("data_job_id") or body.get("job_id"))
        t_path = _upload_path(t_job, body.get("template"))
        d_path = _upload_path(d_job, body.get("data"))
        return t_job, t_path, d_path

    @app.post("/api/batch-fill/preview")
    @api
    def api_bf_preview():
        body = _json_body()
        if not body.get("template") or not body.get("data"):
            raise ValidationError("请先选择模板文件和数据文件", code="missing_field")
        _t_job, t_path, d_path = _bf_params(body)
        try:
            placeholders = scan_placeholders(t_path)
        except EngineError:
            raise
        except Exception as exc:
            raise ValidationError(f"无法读取模板：{exc}", code="invalid_template")
        if not placeholders:
            raise ValidationError("模板中未发现 {{占位符}}，请先在模板里写上 {{列名}} 形式的占位符", code="no_placeholders")
        try:
            data_info = bf.read_data_source(d_path, sheet=body.get("sheet") or None)
        except ValidationError as exc:
            raise
        except Exception as exc:
            raise ValidationError(f"无法读取数据源：{exc}", code="invalid_data")
        columns = data_info["columns"]
        mapping = bf.auto_map(placeholders, columns)
        unmapped = [p for p in placeholders if p not in mapping]
        ext = t_path.suffix.lower()
        stem = re.sub(r"(模板|模版|template|tpl)$", "", t_path.stem, flags=re.IGNORECASE).strip() or t_path.stem
        first = next((p for p in placeholders if p in ("姓名", "名称", "客户名", "客户名称", "公司", "标题", "name", "title")), placeholders[0])
        suggested = f"{stem}_{{{{ {first} }}}}{ext}".replace("{{ ", "{{").replace(" }}", "}}")
        suffix_label = {"docx": "Word 文档", "pptx": "PPT 演示文稿", "xlsx": "Excel 工作簿"}.get(ext.lstrip("."), ext)
        return ok({
            "template": {"name": t_path.name, "kind": ext.lstrip("."), "label": suffix_label,
                         "placeholders": placeholders, "count": len(placeholders)},
            "data": {"name": d_path.name, "kind": d_path.suffix.lstrip("."),
                     "sheets": data_info["sheets"], "sheet": data_info["sheet"],
                     "columns": columns, "total_rows": data_info["total_rows"],
                     "preview": data_info["preview"]},
            "suggested_mapping": mapping, "unmapped": unmapped,
            "filename_pattern": suggested,
        })

    @app.post("/api/batch-fill/run")
    @api
    def api_bf_run():
        body = _json_body()
        if not body.get("template") or not body.get("data"):
            raise ValidationError("请先选择模板文件和数据文件", code="missing_field")
        t_job, t_path, d_path = _bf_params(body)
        mapping = body.get("mapping") or None
        if mapping is not None:
            if not isinstance(mapping, dict):
                raise ValidationError("mapping 必须是 {占位符: 列名} 对象", code="invalid_mapping")
            mapping = {str(k): str(v) for k, v in mapping.items()}
        limit = body.get("limit")
        if limit in ("", None):
            limit = None
        elif isinstance(limit, str) and limit.isdigit():
            limit = int(limit)
        adir, rel = _new_action(t_job, "batch_fill")
        res = bf.batch_fill(t_path, d_path, adir, mapping=mapping,
                            filename_pattern=body.get("filename_pattern") or None,
                            sheet=body.get("sheet") or None, limit=limit,
                            strict=bool(body.get("strict", False)))
        files = []
        for name in res["files"]:
            fp = adir / name
            files.append({"name": name, "size": fp.stat().st_size, "size_human": human_size(fp.stat().st_size),
                          "url": _url(t_job, f"{rel}/{name}")})
        zip_path = Path(res["zip"])
        downloads = [_download(t_job, zip_path, label=f"下载全部 {res['generated']} 份（ZIP）", primary=True)]
        dl = _log("batch_fill", "模板批量生成",
                  f"{t_path.name} × {d_path.name} → 生成 {res['generated']} 份 {res['template_kind'].upper()}",
                  downloads, job_id=t_job)
        return ok({
            "template": t_path.name, "data_source": d_path.name, "generated": res["generated"],
            "template_kind": res["template_kind"], "filler": res["filler"],
            "placeholders": res["placeholders"], "mapping": res["mapping"],
            "unmapped_placeholders": res["unmapped_placeholders"], "warnings": res["warnings"],
            "files": files, "downloads": downloads, "zip_name": res["zip_name"], "log": dl,
        })

    # ------------------------------------------------------------------
    # Excel 工具
    # ------------------------------------------------------------------
    @app.post("/api/excel/merge")
    @api
    def api_excel_merge():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        mode = body.get("mode") or "vertical"
        adir, _rel = _new_action(primary_job, "excel_merge")
        out = adir / "合并结果.xlsx"
        res = ex.excel_merge([p for _j, _n, p in inputs], out, mode=mode)
        dls = [_download(primary_job, Path(res["out"]), label="下载合并结果（.xlsx）", primary=True)]
        dl = _log("excel_merge", "Excel 合并", f"合并 {len(inputs)} 个文件 → {res['rows']} 行", dls, job_id=primary_job)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    @app.post("/api/excel/split")
    @api
    def api_excel_split():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        column = body.get("column") or body.get("by")
        if not column:
            raise ValidationError("请选择用于拆分的列", code="missing_field")
        adir, rel = _new_action(job_id, "excel_split")
        res = ex.excel_split(path, column, adir, sheet=body.get("sheet") or None)
        zip_path = Path(res["zip"])
        dls = [_download(job_id, zip_path, label=f"下载全部 {len(res['groups'])} 个文件（ZIP）", primary=True)]
        files = [{"name": g["file"], "rows": g["rows"], "value": g["value"],
                  "url": _url(job_id, f"{rel}/{g['file']}")} for g in res["groups"]]
        dl = _log("excel_split", "Excel 按列拆分", f"{name} 按「{res['column']}」拆为 {len(res['groups'])} 个文件",
                  dls, job_id=job_id)
        return ok({"column": res["column"], "groups": files, "total_rows": res["total_rows"],
                   "downloads": dls, "zip_name": zip_path.name, "log": dl})

    @app.post("/api/excel/clean")
    @api
    def api_excel_clean():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        opts = body.get("options") if isinstance(body.get("options"), dict) else {}
        def _opt(key, default=None):
            return body.get(key, opts.get(key, default))
        adir, _rel = _new_action(job_id, "excel_clean")
        out = adir / "清洗结果.xlsx"
        res = ex.excel_clean(
            path, out, sheet=body.get("sheet") or None,
            trim=bool(_opt("trim", True)),
            remove_empty=bool(_opt("remove_empty", True)),
            dedupe_keys=_opt("dedupe_keys") or None,
            normalize_dates=bool(_opt("normalize_dates", False)),
            normalize_numbers=bool(_opt("normalize_numbers", False)),
            keep_columns=_opt("keep_columns") or None,
            rename=_opt("rename") or None,
        )
        dls = [_download(job_id, Path(res["out"]), label="下载清洗结果（.xlsx）", primary=True)]
        dl = _log("excel_clean", "Excel 清洗",
                  f"{name}: {res['rows_before']} → {res['rows_after']} 行，去重 {res['removed_duplicates']}，去空格 {res['trimmed_cells']} 处",
                  dls, job_id=job_id)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    @app.post("/api/excel/summary")
    @api
    def api_excel_summary():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        group_by = body.get("group_by")
        if not group_by:
            raise ValidationError("请选择分组列", code="missing_field")
        adir, _rel = _new_action(primary_job, "excel_summary")
        out = adir / "汇总报表.xlsx"
        res = ex.excel_summary([p for _j, _n, p in inputs], out, group_by=group_by, metrics=body.get("metrics"))
        dls = [_download(primary_job, Path(res["out"]), label="下载汇总报表（.xlsx）", primary=True)]
        dl = _log("excel_summary", "Excel 分组汇总",
                  f"{res['source_rows']} 条记录 → {res['groups']} 组汇总", dls, job_id=primary_job)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    # ------------------------------------------------------------------
    # Word 工具
    # ------------------------------------------------------------------
    @app.post("/api/word/merge")
    @api
    def api_word_merge():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        adir, _rel = _new_action(primary_job, "word_merge")
        out = adir / "合并文档.docx"
        res = wt.word_merge([p for _j, _n, p in inputs], out, page_break=bool(body.get("page_break", True)))
        dls = [_download(primary_job, Path(res["out"]), label="下载合并文档（.docx）", primary=True)]
        dl = _log("word_merge", "Word 合并", f"合并 {len(inputs)} 个文档", dls, job_id=primary_job)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    def _replace_endpoint(body: Dict[str, Any], kind: str):
        primary_job, inputs = _inputs_from_body(body)
        find = body.get("find")
        if find is None or str(find) == "":
            raise ValidationError("请输入要查找的内容", code="empty_find")
        replace = body.get("replace") or ""
        dry_run = bool(body.get("dry_run", False))
        tool = wt.word_replace if kind == "word" else pt.ppt_replace
        paths = [p for _j, _n, p in inputs]
        if dry_run:
            res = tool(paths, find, replace, regex=bool(body.get("regex")), ignore_case=bool(body.get("ignore_case")),
                       dry_run=True)
            return ok({"total_replacements": res["total_replacements"], "files": res["files"],
                       "dry_run": True, "downloads": [], "warnings": []})
        adir, rel = _new_action(primary_job, f"{kind}_replace")
        res = tool(paths, find, replace, output_dir=adir,
                   regex=bool(body.get("regex")), ignore_case=bool(body.get("ignore_case")))
        out_files = [Path(p) for p in res["outputs"]]
        ext = ".docx" if kind == "word" else ".pptx"
        zip_path = _zip_outputs(adir, f"{'Word' if kind == 'word' else 'PPT'}批量替换_{len(out_files)}个文件.zip", out_files)
        dls = [_download(primary_job, zip_path, label=f"下载全部 {len(out_files)} 个文件（ZIP）", primary=True)]
        files = [{"name": f.name, "replacements": r["replacements"],
                  "url": _url(primary_job, f"{rel}/{f.name}")} for f, r in zip(out_files, res["files"])]
        dl = _log(f"{kind}_replace", f"{'Word' if kind == 'word' else 'PPT'} 批量替换",
                  f"共替换 {res['total_replacements']} 处（{len(out_files)} 个文件）", dls, job_id=primary_job)
        return ok({"total_replacements": res["total_replacements"], "files": files, "dry_run": False,
                   "downloads": dls, "log": dl})

    @app.post("/api/word/replace")
    @api
    def api_word_replace():
        return _replace_endpoint(_json_body(), "word")

    @app.post("/api/word/extract-tables")
    @api
    def api_word_tables():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        adir, _rel = _new_action(primary_job, "word_tables")
        out = adir / "Word表格提取.xlsx"
        res = wt.word_extract_tables([p for _j, _n, p in inputs], out)
        dls = [_download(primary_job, Path(res["out"]), label="下载表格（.xlsx）", primary=True)]
        dl = _log("word_extract_tables", "Word 提取表格", f"提取 {res['count']} 张表格", dls, job_id=primary_job)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    @app.post("/api/word/extract-images")
    @api
    def api_word_images():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, _rel = _new_action(job_id, "word_images")
        out = adir / f"图片提取_{safe_stem(path.stem, '文档', 30)}.zip"
        res = wt.word_extract_images(path, out)
        dls = [_download(job_id, Path(res["zip"]), label=f"下载图片包（{res['count']} 张，ZIP）", primary=True)]
        dl = _log("word_extract_images", "Word 提取图片", f"从 {name} 提取 {res['count']} 张图片", dls, job_id=job_id)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    # ------------------------------------------------------------------
    # PPT 工具
    # ------------------------------------------------------------------
    @app.post("/api/ppt/merge")
    @api
    def api_ppt_merge():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        adir, _rel = _new_action(primary_job, "ppt_merge")
        out = adir / "合并演示文稿.pptx"
        res = pt.ppt_merge([p for _j, _n, p in inputs], out)
        dls = [_download(primary_job, Path(res["out"]), label="下载合并演示文稿（.pptx）", primary=True)]
        dl = _log("ppt_merge", "PPT 合并", f"合并 {len(inputs)} 个演示文稿 → {res['slides']} 页", dls, job_id=primary_job)
        res.update({"downloads": dls, "log": dl})
        return ok(res)

    @app.post("/api/ppt/replace")
    @api
    def api_ppt_replace():
        return _replace_endpoint(_json_body(), "ppt")

    @app.post("/api/ppt/extract")
    @api
    def api_ppt_extract():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        fmt = (body.get("format") or "xlsx").lower()
        if fmt not in ("xlsx", "md", "both"):
            raise ValidationError("format 仅支持 xlsx / md / both", code="invalid_options")
        adir, rel = _new_action(primary_job, "ppt_extract")
        paths = [p for _j, _n, p in inputs]
        out_x = adir / "PPT大纲.xlsx" if fmt in ("xlsx", "both") else None
        out_m = adir / "PPT大纲.md" if fmt in ("md", "both") else None
        res = pt.ppt_extract(paths, out_xlsx=out_x, out_md=out_m)
        downloads: List[Dict[str, Any]] = []
        if fmt == "both":
            zip_path = _zip_outputs(adir, "PPT大纲_Excel与Markdown.zip", [out_x, out_m])
            downloads.append(_download(primary_job, zip_path, label="下载大纲（Excel + Markdown，ZIP）", primary=True))
        elif fmt == "xlsx":
            downloads.append(_download(primary_job, out_x, label="下载大纲（.xlsx）", primary=True))
        else:
            downloads.append(_download(primary_job, out_m, label="下载大纲（.md）", primary=True))
        dl = _log("ppt_extract", "PPT 提取大纲", f"提取 {res['slides_count']} 页大纲，格式 {fmt}", downloads, job_id=primary_job)
        return ok({"slides_count": res["slides_count"], "files": res["files"],
                   "decks": [{"file": d["file"], "slides": len(d["slides"])} for d in res["decks"]],
                   "format": fmt, "downloads": downloads, "log": dl})

    @app.post("/api/ppt/blueprint")
    @api
    def api_ppt_blueprint():
        body = _json_body()
        bp = body.get("blueprint")
        if bp is None and body.get("blueprint_text"):
            try:
                bp = json.loads(body["blueprint_text"])
            except json.JSONDecodeError as exc:
                raise ValidationError(f"蓝图 JSON 解析失败：第 {exc.lineno} 行第 {exc.colno} 列 —— {exc.msg}", code="invalid_blueprint")
        if bp is None and body.get("blueprint_file"):
            b_job, _n, b_path = _ref_path(body["blueprint_file"], body.get("job_id"))
            bp = json.loads(b_path.read_text(encoding="utf-8-sig"))
        if bp is None:
            raise ValidationError("请提供蓝图 JSON（blueprint / blueprint_text / blueprint_file）", code="missing_field")
        theme = body.get("theme") or None
        norm, _warnings = validate_blueprint(bp)
        out_job = _check_job_id(body.get("job_id")) if body.get("job_id") else new_id("deck")
        # 输出归属：优先使用当前任务，否则新建一个任务目录
        (uploads_root / out_job).mkdir(parents=True, exist_ok=True)
        adir, _rel = _new_action(out_job, "ppt_blueprint")
        out_name = body.get("out_name") or f"{safe_stem(norm['title'], '蓝图演示', 40)}_演示文稿.pptx"
        if not str(out_name).lower().endswith(".pptx"):
            out_name = str(out_name) + ".pptx"
        out_path = adir / safe_filename(out_name, fallback="蓝图演示.pptx")
        res = generate_deck(bp, out_path, theme=theme)
        dls = [_download(out_job, Path(res["out"]), label="下载演示文稿（.pptx）", primary=True)]
        dl = _log("ppt_blueprint", "PPT 蓝图生成", f"按蓝图生成 {res['slides']} 页（主题 {res['theme']}）", dls, job_id=out_job)
        res["downloads"] = dls
        res["log"] = dl
        res["job_id"] = out_job
        res["out"] = Path(res["out"]).name
        return ok(res)

    # ------------------------------------------------------------------
    # Excel → 图表 PPT（原生可编辑图表）
    # ------------------------------------------------------------------
    @app.post("/api/ppt/chart-preview")
    @api
    def api_ppt_chart_preview():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        prof = cp.preview_chart_source(path, sheet=body.get("sheet") or None)
        prof["job_id"] = job_id
        prof["file"] = name
        return ok(prof)

    @app.post("/api/ppt/chart-ppt")
    @api
    def api_ppt_chart_ppt():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, _rel = _new_action(job_id, "ppt_chart")
        title = body.get("title") or f"{safe_stem(path.stem, '图表', 40)} · 数据分析"
        out_name = f"{safe_stem(title, '图表演示', 40)}_图表.pptx"
        out_path = adir / safe_filename(out_name, fallback="图表演示.pptx")
        res = cp.generate_chart_ppt(
            path, out_path, sheet=body.get("sheet") or None,
            category_column=body.get("category_column") or None,
            value_columns=body.get("value_columns") or None,
            chart_type=body.get("chart_type") or "column",
            aggregate=body.get("aggregate") or None,
            title=title,
            subtitle=body.get("subtitle") if "subtitle" in body and body.get("subtitle") is not None else None,
            theme=body.get("theme") or "slate",
        )
        dls = [_download(job_id, Path(res["out"]), label="下载图表 PPT（.pptx）", primary=True)]
        dl = _log("ppt_chart", "Excel → 图表 PPT",
                  f"{name} → {res['slides']} 页（{res['chart_type_label']}，{res['rows_used']} 个数据点，主题 {res['theme']}）",
                  dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = Path(res["out"]).name
        res["job_id"] = job_id
        return ok(res)

    # ------------------------------------------------------------------
    # PDF 工具箱（无需 LibreOffice）
    # ------------------------------------------------------------------
    @app.post("/api/pdf/merge")
    @api
    def api_pdf_merge():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        adir, _rel = _new_action(primary_job, "pdf_merge")
        out = adir / "合并结果.pdf"
        res = pdft.pdf_merge([p for _j, _n, p in inputs], out, password=body.get("password") or None)
        dls = [_download(primary_job, Path(res["out"]), label="下载合并结果（.pdf）", primary=True)]
        dl = _log("pdf_merge", "PDF 合并", f"合并 {len(inputs)} 个 PDF → 共 {res['pages']} 页", dls, job_id=primary_job)
        res["downloads"] = dls
        res["log"] = dl
        return ok(res)

    @app.post("/api/pdf/split")
    @api
    def api_pdf_split():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, rel = _new_action(job_id, "pdf_split")
        res = pdft.pdf_split(path, adir, mode=body.get("mode") or "single",
                             ranges=body.get("ranges") or None,
                             chunk_size=body.get("chunk_size"),
                             password=body.get("password") or None)
        out_file = Path(res["out"])
        if res.get("zip"):
            dls = [_download(job_id, out_file, label=f"下载全部 {res['count']} 个 PDF（ZIP）", primary=True)]
        else:
            dls = [_download(job_id, out_file, label="下载拆分结果（.pdf）", primary=True)]
        files = []
        for f in res["files"]:
            fp = Path(f["path"])
            entry = {k: v for k, v in f.items() if k != "path"}
            try:
                entry["url"] = _url(job_id, fp.resolve().relative_to((outputs_root / job_id).resolve()).as_posix())
            except ValueError:
                entry["url"] = None
            files.append(entry)
        dl = _log("pdf_split", "PDF 拆分抽页",
                  f"{name}（{res['total_pages']} 页）按 {res['mode']} 拆为 {res['count']} 个文件", dls, job_id=job_id)
        res["files"] = files
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = out_file.name
        return ok(res)

    @app.post("/api/pdf/watermark")
    @api
    def api_pdf_watermark():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, _rel = _new_action(job_id, "pdf_watermark")
        out = adir / f"{safe_stem(path.stem, 'PDF', 40)}_水印.pdf"
        res = pdft.pdf_watermark(
            path, out, body.get("text") or "",
            font_size=body.get("font_size", 48), opacity=body.get("opacity", 0.15),
            angle=body.get("angle", 45), color=body.get("color") or "#6B6A63",
            password=body.get("password") or None,
        )
        dls = [_download(job_id, Path(res["out"]), label="下载加水印 PDF（.pdf）", primary=True)]
        dl = _log("pdf_watermark", "PDF 加水印",
                  f"{name}：{res['pages']} 页加入水印「{res['text']}」（{'嵌入字体' if res['font_embedded'] else '内置 CID 字体'}）",
                  dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = Path(res["out"]).name
        return ok(res)

    @app.post("/api/pdf/encrypt")
    @api
    def api_pdf_encrypt():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        password = body.get("password")
        if password is None or str(password) == "":
            raise ValidationError("请设置打开密码", code="missing_field")
        adir, _rel = _new_action(job_id, "pdf_encrypt")
        out = adir / f"{safe_stem(path.stem, 'PDF', 40)}_加密.pdf"
        res = pdft.pdf_encrypt(path, out, str(password),
                               owner_password=body.get("owner_password") or None)
        dls = [_download(job_id, Path(res["out"]), label="下载加密 PDF（.pdf）", primary=True)]
        dl = _log("pdf_encrypt", "PDF 加密", f"{name}：{res['pages']} 页，{res['algorithm']} 加密", dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = Path(res["out"]).name
        return ok(res)

    @app.post("/api/pdf/decrypt")
    @api
    def api_pdf_decrypt():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, _rel = _new_action(job_id, "pdf_decrypt")
        out = adir / f"{safe_stem(path.stem, 'PDF', 40)}_已解密.pdf"
        res = pdft.pdf_decrypt(path, out, str(body.get("password") or ""))
        dls = [_download(job_id, Path(res["out"]), label="下载已解密 PDF（.pdf）", primary=True)]
        dl = _log("pdf_decrypt", "PDF 解密", f"{name}：解除密码保护（{res['pages']} 页）", dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = Path(res["out"]).name
        return ok(res)

    @app.post("/api/pdf/extract-text")
    @api
    def api_pdf_extract_text():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        fmt = str(body.get("format") or "txt").lower()
        if fmt not in ("txt", "md", "both"):
            raise ValidationError("format 仅支持 txt / md / both", code="invalid_options")
        adir, _rel = _new_action(job_id, "pdf_extract_text")
        stem = safe_stem(path.stem, "PDF", 40)
        res: Dict[str, Any] = {}
        if fmt == "both":
            t = pdft.pdf_extract_text(path, adir / f"{stem}_文字.txt", fmt="txt", password=body.get("password") or None)
            m = pdft.pdf_extract_text(path, adir / f"{stem}_文字.md", fmt="md", password=body.get("password") or None)
            zp = _zip_outputs(adir, f"{stem}_文字提取.zip", [Path(t["out"]), Path(m["out"])])
            dls = [_download(job_id, zp, label="下载提取文字（TXT + Markdown，ZIP）", primary=True)]
            res = {"pages": t["pages"], "total_chars": t["total_chars"],
                   "per_page_chars": t["per_page_chars"], "preview": t["preview"],
                   "warnings": sorted(set(t.get("warnings", []) + m.get("warnings", []))), "format": fmt}
        else:
            t = pdft.pdf_extract_text(path, adir / f"{stem}_文字.{fmt}", fmt=fmt, password=body.get("password") or None)
            dls = [_download(job_id, Path(t["out"]), label=f"下载提取文字（.{fmt}）", primary=True)]
            res = {**t, "out": Path(t["out"]).name, "format": fmt}
        dl = _log("pdf_extract_text", "PDF 提取文字",
                  f"{name}：{res['pages']} 页，共 {res['total_chars']} 字符（{fmt}）", dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        return ok(res)

    @app.post("/api/pdf/extract-tables")
    @api
    def api_pdf_extract_tables():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        adir, _rel = _new_action(job_id, "pdf_extract_tables")
        out = adir / f"{safe_stem(path.stem, 'PDF', 40)}_表格.xlsx"
        res = pdft.pdf_extract_tables(path, out, mode=body.get("mode") or "per_table",
                                      password=body.get("password") or None)
        dls = [_download(job_id, Path(res["out"]), label="下载表格（.xlsx）", primary=True)]
        dl = _log("pdf_extract_tables", "PDF 提取表格",
                  f"{name}：识别到 {res['tables']} 张表格", dls, job_id=job_id)
        res["downloads"] = dls
        res["log"] = dl
        res["out"] = Path(res["out"]).name
        return ok(res)

    @app.post("/api/pdf/inspect")
    @api
    def api_pdf_inspect():
        body = _json_body()
        job_id, name, path = _ref_path(body, body.get("job_id"))
        info = pdft.inspect_pdf(path, password=body.get("password") or None)
        info["name"] = name
        info["file"] = name
        info["job_id"] = job_id
        return ok(info)

    # ------------------------------------------------------------------
    # 文件夹监控（自动跑）
    # ------------------------------------------------------------------
    @app.get("/api/watch")
    @api
    def api_watch_get():
        return ok({
            "rules": watch_manager.list_rules(),
            "status": watch_manager.status(),
            "history": watch_manager.history(limit=50),
            "actions": [{"value": k, "label": v["label"], "accept": v["accept"]} for k, v in WATCH_ACTIONS.items()],
            "demo_dir": str(data_root / "watch_demo"),
        })

    @app.post("/api/watch/rules")
    @api
    def api_watch_add_rule():
        body = _json_body()
        rule = watch_manager.add_rule(body)
        return ok({"rule": rule})

    @app.route("/api/watch/rules/<rule_id>", methods=["PUT", "PATCH"])
    @api
    def api_watch_update_rule(rule_id: str):
        rule = watch_manager.update_rule(rule_id, _json_body())
        return ok({"rule": rule})

    @app.delete("/api/watch/rules/<rule_id>")
    @api
    def api_watch_delete_rule(rule_id: str):
        res = watch_manager.remove_rule(rule_id)
        return ok(res)

    @app.post("/api/watch/scan")
    @api
    def api_watch_scan():
        body = _json_body()
        res = watch_manager.scan_once(body.get("id") or None)
        if res["processed"] or res["errors"] or res["skipped"]:
            _log("watch_scan", "文件夹监控扫描",
                 f"处理 {res['processed']} 个，失败 {res['errors']} 个，跳过 {res['skipped']} 个，未变化 {res['unchanged']} 个")
        return ok(res)

    @app.post("/api/watch/start")
    @api
    def api_watch_start():
        body = _json_body()
        st = watch_manager.start(body.get("id") or None)
        write_json(watch_service_file, {"running": True, "only_rule": body.get("id") or None})
        return ok(st)

    @app.post("/api/watch/stop")
    @api
    def api_watch_stop():
        st = watch_manager.stop()
        write_json(watch_service_file, {"running": False})
        return ok(st)

    @app.post("/api/watch/preset")
    @api
    def api_watch_preset():
        res = watch_manager.create_demo_preset(ROOT / "sample_data")
        return ok(res)

    @app.delete("/api/watch/history")
    @api
    def api_watch_clear_history():
        return ok(watch_manager.clear_history())

    # ------------------------------------------------------------------
    # 工作流
    # ------------------------------------------------------------------
    def _user_workflows() -> List[Dict[str, Any]]:
        items = []
        if recipes_root.exists():
            for p in sorted(recipes_root.glob("*.json")):
                try:
                    data = json.loads(p.read_text(encoding="utf-8"))
                    recipe = data.get("recipe") if isinstance(data, dict) and "recipe" in data else data
                    items.append({"id": p.stem, "name": data.get("name") or recipe.get("name") or p.stem,
                                  "description": data.get("description") or recipe.get("description", ""),
                                  "recipe": recipe, "source": "user",
                                  "saved_at": data.get("saved_at")})
                except Exception:
                    continue
        return items

    @app.get("/api/workflows")
    @api
    def api_workflows():
        builtin = [{"id": "builtin-sample", "name": "月底报表自动化流水线（内置示例）",
                    "description": default_workflow_recipe()["description"],
                    "recipe": default_workflow_recipe(), "source": "builtin"}]
        return ok({"builtin": builtin, "user": _user_workflows()})

    @app.post("/api/workflows")
    @api
    def api_workflow_save():
        body = _json_body()
        name = str(body.get("name") or "").strip()
        if not name:
            raise ValidationError("请给配方起一个名字", code="missing_field")
        recipe = body.get("recipe")
        if isinstance(recipe, str):
            try:
                recipe = json.loads(recipe)
            except json.JSONDecodeError as exc:
                raise ValidationError(f"配方 JSON 解析失败：{exc}", code="invalid_recipe")
        rec = validate_recipe(recipe)
        rec["name"] = name
        wid = f"wf_{time.strftime('%Y%m%d_%H%M%S')}_{os.urandom(2).hex()}"
        saved = {"id": wid, "name": name, "description": rec.get("description", ""),
                 "recipe": rec, "saved_at": now_iso()}
        write_json(recipes_root / f"{wid}.json", saved)
        return ok({"saved": saved})

    @app.delete("/api/workflows/<wid>")
    @api
    def api_workflow_delete(wid: str):
        if not JOB_ID_RE.match(wid) or wid.startswith("builtin"):
            raise ValidationError("无法删除该配方", code="invalid_id")
        p = recipes_root / f"{wid}.json"
        ensure_within(recipes_root, p)
        if not p.exists():
            raise ValidationError("配方不存在", code="file_not_found")
        p.unlink()
        return ok({"deleted": wid})

    @app.post("/api/workflow/run")
    @api
    def api_workflow_run():
        body = _json_body()
        dry_run = bool(body.get("dry_run", False))
        recipe_raw = body.get("recipe")
        use_samples = bool(body.get("use_samples")) or body.get("id") == "builtin-sample"
        job_id = body.get("job_id")
        if recipe_raw is None and body.get("id"):
            wid = str(body["id"])
            if wid == "builtin-sample":
                recipe_raw = default_workflow_recipe()
            else:
                p = recipes_root / f"{_check_job_id(wid)}.json"
                ensure_within(recipes_root, p)
                if not p.exists():
                    raise ValidationError("配方不存在", code="file_not_found")
                recipe_raw = json.loads(p.read_text(encoding="utf-8"))
                use_samples = body.get("use_samples", False)
        if isinstance(recipe_raw, str):
            try:
                recipe_raw = json.loads(recipe_raw)
            except json.JSONDecodeError as exc:
                raise ValidationError(f"配方 JSON 解析失败：第 {exc.lineno} 行：{exc.msg}", code="invalid_recipe")
        rec = load_recipe(recipe_raw)

        if job_id and not use_samples:
            job_id = _check_job_id(job_id)
            src_dir = uploads_root / job_id
            if not src_dir.exists():
                raise ValidationError("上传任务不存在，请先上传工作流所需文件", code="file_not_found")
            out_job = job_id
        else:
            _sj, _files = _ensure_sample_job()
            if dry_run:
                src_dir = samples_dir
                out_job = _check_job_id(job_id) if job_id else new_id("workflow")
                (uploads_root / out_job).mkdir(parents=True, exist_ok=True)
            else:
                out_job = _check_job_id(job_id) if job_id else new_id("workflow")
                (uploads_root / out_job).mkdir(parents=True, exist_ok=True)
                src_dir = samples_dir

        if dry_run:
            tmp_dir = Path(tempfile.mkdtemp(prefix="oap_wf_dry_"))
            try:
                for f in src_dir.iterdir():
                    if f.is_file():
                        shutil.copy2(f, tmp_dir / f.name)
                res = run_workflow(rec, tmp_dir, dry_run=True)
            finally:
                shutil.rmtree(tmp_dir, ignore_errors=True)
            return ok({"name": res["name"], "dry_run": True, "steps": res["steps"],
                       "outputs": [], "would_outputs": [Path(p).name for p in res["would_outputs"]],
                       "elapsed_ms": res["elapsed_ms"], "downloads": []})

        adir, rel = _new_action(out_job, "workflow")
        # 把输入文件复制进动作工作目录，配方中的相对路径都以它为基准，产物也留在该目录内
        for f in src_dir.iterdir():
            if f.is_file():
                shutil.copy2(f, adir / f.name)
        res = run_workflow(rec, adir, dry_run=False)
        downloads: List[Dict[str, Any]] = []
        for p in res["outputs"]:
            fp = Path(p)
            try:
                fp.resolve().relative_to((outputs_root / out_job).resolve())
            except ValueError:
                continue
            downloads.append(_download(out_job, fp))
        dl = _log("workflow_run", f"工作流：{res['name']}",
                  f"{len(res['steps'])} 步完成，生成 {len(downloads)} 个文件", downloads, job_id=out_job)
        # 精简步骤里的绝对路径
        steps = []
        for s in res["steps"]:
            steps.append({"index": s["index"], "op": s["op"], "ok": s["ok"], "summary": s["summary"],
                          "elapsed_ms": s["elapsed_ms"]})
        return ok({"name": res["name"], "dry_run": False, "steps": steps,
                   "outputs": [d["name"] for d in downloads], "downloads": downloads,
                   "elapsed_ms": res["elapsed_ms"], "job_id": out_job, "log": dl})

    # ------------------------------------------------------------------
    # PDF 转换
    # ------------------------------------------------------------------
    @app.post("/api/convert/pdf")
    @api
    def api_convert_pdf():
        body = _json_body()
        primary_job, inputs = _inputs_from_body(body)
        adir, rel = _new_action(primary_job, "convert_pdf")
        res = convert_to_pdf([p for _j, _n, p in inputs], adir)
        dls: List[Dict[str, Any]] = []
        ok_files = [f for f in res["files"] if f.get("ok") and f.get("output")]
        for f in ok_files:
            p = Path(f["output"])
            dls.append(_download(primary_job, p, label=f.get("file", p.name)))
        downloads_primary: List[Dict[str, Any]] = []
        if len(ok_files) > 1:
            zip_path = _zip_outputs(adir, "PDF批量转换.zip", [Path(f["output"]) for f in ok_files])
            downloads_primary.append(_download(primary_job, zip_path, label="下载全部 PDF（ZIP）", primary=True))
        elif len(ok_files) == 1:
            dls[0]["primary"] = True
        downloads = downloads_primary + [d for d in dls if not d.get("primary")]
        dl = _log("convert_pdf", "PDF 转换", f"转换 {res['converted']} 个 PDF，失败 {res['failed']} 个", downloads, job_id=primary_job)
        return ok({"converted": res["converted"], "failed": res["failed"],
                   "files": [{"file": f["file"], "ok": f["ok"], "error": f.get("error")} for f in res["files"]],
                   "downloads": downloads, "log": dl})

    # ------------------------------------------------------------------
    # 下载
    # ------------------------------------------------------------------
    @app.get("/api/download/<job_id>/<path:relpath>")
    def download_file(job_id: str, relpath: str):
        j = _check_job_id(job_id)
        base = outputs_root / j
        target = (base / relpath)
        ensure_within(base, target)
        if not target.exists() or not target.is_file():
            return jsonify({"ok": False, "error": {"code": "file_not_found", "message": "输出文件不存在（可能已过期）"}}), 404
        return send_file(target, as_attachment=True, download_name=target.name)

    return app


def run(host: str = "127.0.0.1", port: int = 8765, open_browser: bool = True,
        data_dir: Optional[str] = None) -> None:
    app = create_app(data_dir=data_dir)
    url = f"http://{host}:{port}/"
    print("=" * 60)
    print(f"  {APP_NAME}（{APP_NAME_CN}）v{__version__}")
    print(f"  本地工作台：{url}")
    print("  · 100% 本地运行 · 零 AI · 零外部 CDN · 仅监听本机回环地址")
    print("  · 按 Ctrl+C 停止服务")
    print("=" * 60)
    manager: Optional[WatchManager] = app.extensions.get("watch_manager")
    # 若上次退出前开启了文件夹监控后台轮询，则恢复运行
    if manager is not None:
        data_root = Path(os.environ.get("OAP_DATA_DIR")).resolve() if os.environ.get("OAP_DATA_DIR") else (
            Path(data_dir).resolve() if data_dir else (ROOT / "data"))
        svc_file = data_root / "watch_service.json"
        try:
            if svc_file.exists() and json.loads(svc_file.read_text(encoding="utf-8")).get("running"):
                manager.start()
        except Exception:
            pass
    # 优雅退出：SIGINT / SIGTERM 时先停止监控轮询线程
    prev_handlers: Dict[int, Any] = {}
    if manager is not None and threading.current_thread() is threading.main_thread():
        def _graceful(signum, frame):
            try:
                manager.stop(timeout=3)
            except Exception:
                pass
            prev = prev_handlers.get(signum)
            if callable(prev):
                return prev(signum, frame)
            raise SystemExit(0)

        for sig in (signal.SIGINT, signal.SIGTERM):
            try:
                prev_handlers[sig] = signal.getsignal(sig)
                signal.signal(sig, _graceful)
            except Exception:
                pass
    if open_browser:
        threading.Timer(0.9, lambda: webbrowser.open(url)).start()
    try:
        app.run(host=host, port=port, debug=False, threaded=True, use_reloader=False)
    finally:
        if manager is not None:
            try:
                manager.stop(timeout=3)
            except Exception:
                pass


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description=f"{APP_NAME} 本地 Web 工作台")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--data-dir", default=None)
    a = ap.parse_args()
    run(host=a.host, port=a.port, open_browser=not a.no_browser, data_dir=a.data_dir)
