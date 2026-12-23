"""Action handlers for features ported from office-autopilot v1.1.2.

Each handler follows the office-workbench action signature:
``(raw_params, sandbox, assets_dir, allow_local_image_paths, allowed_root) -> RunReport``.
"""
from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any

from office_autopilot.core import blueprint as bp_mod
from office_autopilot.core import chart_ppt as cp_mod
from office_autopilot.core import inspect_tools
from office_autopilot.core import oap_extract
from office_autopilot.core import pdf_tools as pdf
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.util import ValidationError
from office_autopilot.models.common import FileResult, RunReport, WarningItem, utc_now_iso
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
from office_autopilot.models.ppt import BlueprintParams, ChartPptParams, PptExtractOutlineParams


def _check_path(path: Path, allowed_root: Path | None) -> Path:
    resolved = path.resolve()
    if allowed_root is not None:
        root_resolved = allowed_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise ValueError(f"安全拦截：禁止在沙箱模式下读取沙箱外宿主机路径（{path.name}）")
    return resolved


def _as_paths(val: Any, allowed_root: Path | None = None) -> list[Path]:
    if val is None:
        return []
    if isinstance(val, (str, Path)):
        return [_check_path(Path(val), allowed_root)]
    if isinstance(val, list):
        out: list[Path] = []
        for item in val:
            if isinstance(item, list):
                out.extend(_check_path(Path(x), allowed_root) for x in item if x)
            elif item:
                out.append(_check_path(Path(item), allowed_root))
        return out
    raise ValueError(f"无法将参数解析为文件列表：{val!r}")


def _as_path(val: Any, name: str, allowed_root: Path | None = None) -> Path:
    if isinstance(val, list) and val:
        val = val[0]
    if not val:
        raise ValueError(f"缺少必填文件参数：{name}")
    return _check_path(Path(val), allowed_root)


def _failed(sb: RunSandbox, action: str, t0: float, params: Any, msg: str, files: list[FileResult] | None = None) -> RunReport:
    report = RunReport(
        run_id=sb.run_id,
        action=action,
        status="failed",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump() if hasattr(params, "model_dump") else dict(params or {}),
        files=files or [],
        error=msg,
    )
    sb.save_report(report)
    return report


def _warn_items(messages: list[str], code: str, file_name: str | None = None) -> list[WarningItem]:
    return [WarningItem(code=code, message=str(m), file=file_name) for m in messages if str(m).strip()]


def _kw(raw: dict[str, Any], exclude: set[str]) -> dict[str, Any]:
    return {k: v for k, v in raw.items() if k not in exclude and v is not None}


# ---------------------------------------------------------------------------
# PDF toolbox
# ---------------------------------------------------------------------------


def run_pdf_merge(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfMergeParams(**_kw(raw, {"files"}))
    files: list[Path] = []
    try:
        files = _as_paths(raw.get("files"), root)
        if not files:
            raise ValidationError("请至少提供 1 个 PDF 文件", code="no_inputs")
        out_path = sb.unique_output_path(params.output_name if params.output_name.lower().endswith(".pdf") else f"{params.output_name}.pdf")
        res = pdf.pdf_merge(files, out_path, password=params.password or None)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.merge", t0, params, str(exc))
    file_results = [
        FileResult(input_name=item["file"], status="success", meta={"pages": item["pages"], "size": item["size"]})
        for item in res["files"]
    ]
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.merge",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=file_results,
        metrics={"pages": res["pages"], "merged_files": res["merged"]},
    )
    sb.save_report(report)
    return report


def run_pdf_split(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfSplitParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        res = pdf.pdf_split(
            fpath,
            sb.outputs_dir,
            mode=params.mode,
            ranges=params.ranges or None,
            chunk_size=params.chunk_size,
            password=params.password or None,
        )
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.split", t0, params, str(exc))
    outputs = [Path(f["path"]) for f in res["files"]]
    if res.get("zip"):
        outputs.append(Path(res["zip"]))
    primary = Path(res["out"])
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.split",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary),
        outputs=[str(p) for p in outputs],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(primary), meta={"total_pages": res["total_pages"], "count": res["count"]})],
        metrics={"total_pages": res["total_pages"], "outputs": res["count"], "mode": res["mode"]},
    )
    sb.save_report(report)
    return report


def run_pdf_watermark(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfWatermarkParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        out_path = sb.unique_output_path(f"{fpath.stem}_水印.pdf")
        res = pdf.pdf_watermark(
            fpath,
            out_path,
            params.text,
            font_size=params.font_size,
            opacity=params.opacity,
            angle=params.angle,
            color=params.color,
            password=params.password or None,
        )
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.watermark", t0, params, str(exc))
    warnings = _warn_items(res.get("warnings", []), "PDF_WATERMARK_WARNING", fpath.name)
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.watermark",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"pages": res["pages"]})],
        warnings=warnings,
        metrics={
            "pages": res["pages"],
            "font_embedded": res["font_embedded"],
            "font_bundled": res.get("font_bundled"),
            "font_source": res.get("font", {}).get("source"),
        },
    )
    sb.save_report(report)
    return report


def run_pdf_encrypt(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfEncryptParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        out_path = sb.unique_output_path(f"{fpath.stem}_加密.pdf")
        res = pdf.pdf_encrypt(fpath, out_path, params.password, owner_password=params.owner_password or None, algorithm=params.algorithm)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.encrypt", t0, params, str(exc))
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.encrypt",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(exclude={"password", "owner_password"}),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"pages": res["pages"]})],
        metrics={"pages": res["pages"], "algorithm": res["algorithm"], "encrypted": True},
    )
    sb.save_report(report)
    return report


def run_pdf_decrypt(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfDecryptParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        out_path = sb.unique_output_path(f"{fpath.stem}_已解密.pdf")
        res = pdf.pdf_decrypt(fpath, out_path, params.password or "")
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.decrypt", t0, params, str(exc))
    warnings = _warn_items(res.get("warnings", []), "PDF_DECRYPT_WARNING", fpath.name)
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.decrypt",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(exclude={"password"}),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"pages": res["pages"]})],
        warnings=warnings,
        metrics={"pages": res["pages"], "was_encrypted": res["was_encrypted"], "encrypted": False},
    )
    sb.save_report(report)
    return report


def run_pdf_extract_text(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfExtractTextParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        stem = RunSandbox.sanitize_filename(fpath.stem, default="PDF")
        outputs: list[Path] = []
        warnings: list[str] = []
        total_pages = 0
        total_chars = 0
        if params.format == "both":
            t_res = pdf.pdf_extract_text(fpath, sb.unique_output_path(f"{stem}_文字.txt"), fmt="txt", password=params.password or None)
            m_res = pdf.pdf_extract_text(fpath, sb.unique_output_path(f"{stem}_文字.md"), fmt="md", password=params.password or None)
            outputs = [Path(t_res["out"]), Path(m_res["out"])]
            total_pages = t_res["pages"]
            total_chars = t_res["total_chars"]
            warnings = sorted(set(t_res.get("warnings", []) + m_res.get("warnings", [])))
            zip_path = sb.create_zip_bundle(outputs, zip_name=f"{stem}_文字提取.zip")
            outputs.append(zip_path)
            primary = zip_path
        else:
            res = pdf.pdf_extract_text(fpath, sb.unique_output_path(f"{stem}_文字.{params.format}"), fmt=params.format, password=params.password or None)
            outputs = [Path(res["out"])]
            primary = outputs[0]
            total_pages = res["pages"]
            total_chars = res["total_chars"]
            warnings = res.get("warnings", [])
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.extract_text", t0, params, str(exc))
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.extract_text",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary),
        outputs=[str(p) for p in outputs],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(primary), meta={"pages": total_pages})],
        warnings=_warn_items(warnings, "PDF_TEXT_WARNING", fpath.name),
        metrics={"pages": total_pages, "total_chars": total_chars, "format": params.format},
    )
    sb.save_report(report)
    return report


def run_pdf_extract_tables(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfExtractTablesParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        out_path = sb.unique_output_path(f"{fpath.stem}_表格.xlsx")
        res = pdf.pdf_extract_tables(fpath, out_path, mode=params.mode, password=params.password or None)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.extract_tables", t0, params, str(exc))
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.extract_tables",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"tables": res["tables"]})],
        warnings=_warn_items(res.get("warnings", []), "PDF_TABLE_WARNING", fpath.name),
        metrics={"tables": res["tables"], "pages": res["pages"], "mode": params.mode},
    )
    sb.save_report(report)
    return report


def run_pdf_inspect(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PdfInspectParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        info = pdf.inspect_pdf(fpath, password=params.password or None)
        out_path = sb.unique_output_path(f"{fpath.stem}_检查报告.json")
        out_path.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "pdf.inspect", t0, params, str(exc))
    warnings = [
        WarningItem(code=str(i.get("code", "PDF_ISSUE")).upper(), message=str(i.get("message", "")), file=fpath.name)
        for i in info.get("issues", [])
    ]
    status = "success" if info.get("valid", True) else "failed"
    report = RunReport(
        run_id=sb.run_id,
        action="pdf.inspect",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success" if status == "success" else "failed", output_path=str(out_path))],
        warnings=warnings,
        metrics={
            "pages": info.get("pages"),
            "encrypted": info.get("encrypted"),
            "total_text_chars": info.get("total_text_chars", 0),
            "warnings": info.get("warnings", 0),
            "errors": info.get("errors", 0),
        },
        error=None if status == "success" else "PDF 文件无效或无法读取",
    )
    sb.save_report(report)
    return report


# ---------------------------------------------------------------------------
# PPT blueprint / chart PPT / extract outline
# ---------------------------------------------------------------------------


def run_ppt_blueprint(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = BlueprintParams(**_kw(raw, {}))
    try:
        bp_source: Any = params.blueprint
        if bp_source is None and params.blueprint_text.strip():
            try:
                bp_source = json.loads(params.blueprint_text)
            except json.JSONDecodeError as exc:
                raise ValidationError(f"蓝图 JSON 解析失败：第 {exc.lineno} 行第 {exc.colno} 列 —— {exc.msg}", code="invalid_blueprint") from exc
        if bp_source is None and params.blueprint_file:
            bp_path = _as_path(params.blueprint_file, "blueprint_file", root)
            try:
                bp_source = json.loads(bp_path.read_text(encoding="utf-8-sig"))
            except Exception as exc:  # noqa: BLE001
                raise ValidationError(f"无法读取蓝图文件：{exc}", code="invalid_blueprint") from exc
        if bp_source is None:
            raise ValidationError("请提供蓝图 JSON（蓝图内容、JSON 文本或 .json 文件）", code="missing_field")
        norm, _warnings = bp_mod.validate_blueprint(bp_source)
        out_name = params.output_name.strip() or f"{norm['title']}_演示文稿.pptx"
        if not out_name.lower().endswith(".pptx"):
            out_name = f"{out_name}.pptx"
        out_path = sb.unique_output_path(out_name)
        res = bp_mod.generate_deck(bp_source, out_path, theme=params.theme or None)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "ppt.blueprint", t0, params, str(exc))
    report = RunReport(
        run_id=sb.run_id,
        action="ppt.blueprint",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(exclude={"blueprint", "blueprint_text"}),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name="blueprint.json", status="success", output_path=str(out_path), meta={"slides": res["slides"]})],
        warnings=_warn_items(res.get("warnings", []), "BLUEPRINT_WARNING"),
        metrics={"slides": res["slides"], "theme": res["theme"], "title": res["title"]},
    )
    sb.save_report(report)
    return report


def run_ppt_chart_from_excel(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = ChartPptParams(**_kw(raw, {"file"}))
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        out_name = params.output_name.strip() or f"{fpath.stem}_图表.pptx"
        if not out_name.lower().endswith(".pptx"):
            out_name = f"{out_name}.pptx"
        out_path = sb.unique_output_path(out_name)
        res = cp_mod.generate_chart_ppt(
            fpath,
            out_path,
            sheet=params.sheet_name or None,
            category_column=params.category_column or None,
            value_columns=params.value_columns or None,
            chart_type=params.chart_type,
            aggregate=params.aggregate or None,
            title=params.title or None,
            subtitle=params.subtitle,
            theme=params.theme,
        )
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "ppt.chart_from_excel", t0, params, str(exc))
    report = RunReport(
        run_id=sb.run_id,
        action="ppt.chart_from_excel",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"slides": res["slides"]})],
        warnings=_warn_items(res.get("warnings", []), "CHART_PPT_WARNING", fpath.name),
        metrics={
            "slides": res["slides"],
            "chart_type": res["chart_type"],
            "theme": res["theme"],
            "rows_used": res["rows_used"],
            "category_column": res["category_column"],
            "value_columns": res["value_columns"],
        },
    )
    sb.save_report(report)
    return report


def run_ppt_extract_outline(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = PptExtractOutlineParams(**_kw(raw, {"files"}))
    try:
        files = _as_paths(raw.get("files"), root)
        if not files:
            raise ValidationError("请至少选择一个 .pptx 文件", code="no_inputs")
        base = RunSandbox.sanitize_filename(params.output_name or "ppt_outline", default="ppt_outline")
        base = str(Path(base).with_suffix(""))
        out_xlsx = sb.unique_output_path(f"{base}.xlsx") if params.format in {"xlsx", "both"} else None
        out_md = sb.unique_output_path(f"{base}.md") if params.format in {"md", "both"} else None
        res = oap_extract.ppt_extract(files, out_xlsx=out_xlsx, out_md=out_md)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "ppt.extract_outline", t0, params, str(exc))
    outputs: list[Path] = []
    if res.get("xlsx"):
        outputs.append(Path(res["xlsx"]))
    if res.get("md"):
        outputs.append(Path(res["md"]))
    primary = outputs[-1]
    if params.format == "both" and len(outputs) > 1:
        zip_path = sb.create_zip_bundle(outputs, zip_name=f"{base}_大纲.zip")
        outputs.append(zip_path)
        primary = zip_path
    report = RunReport(
        run_id=sb.run_id,
        action="ppt.extract_outline",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary),
        outputs=[str(p) for p in outputs],
        files=[FileResult(input_name=f.name, status="success", meta={"slides": len(d["slides"])}) for f, d in zip(files, res["decks"])],
        metrics={"slides": res["slides_count"], "format": params.format},
    )
    sb.save_report(report)
    return report


# ---------------------------------------------------------------------------
# Word extract images & unified inspect
# ---------------------------------------------------------------------------


def run_docs_extract_images(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = {"output_name": str(raw.get("output_name") or "")}
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        stem = RunSandbox.sanitize_filename(fpath.stem, default="文档")
        out_path = sb.unique_output_path(f"{stem}_图片提取.zip")
        res = oap_extract.word_extract_images(fpath, out_path)
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "docs.extract_images", t0, params, str(exc))
    warnings: list[WarningItem] = []
    if res["count"] == 0:
        warnings.append(WarningItem(code="NO_IMAGES", message=f"文档 {fpath.name} 未发现内嵌图片", file=fpath.name))
    report = RunReport(
        run_id=sb.run_id,
        action="docs.extract_images",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params,
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success", output_path=str(out_path), meta={"images": res["count"]})],
        warnings=warnings,
        metrics={"images": res["count"]},
    )
    sb.save_report(report)
    return report


def run_docs_inspect(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    t0 = time.perf_counter()
    params = {"strict": bool(raw.get("strict", False))}
    try:
        fpath = _as_path(raw.get("file"), "file", root)
        info = inspect_tools.inspect_file(fpath, strict=params["strict"])
        out_path = sb.unique_output_path(f"{fpath.stem}_检查报告.json")
        out_path.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as exc:  # noqa: BLE001
        return _failed(sb, "docs.inspect", t0, params, str(exc))
    warnings = [
        WarningItem(code=str(i.get("code", "ISSUE")).upper(), message=str(i.get("message", "")), file=fpath.name)
        for i in info.get("issues", [])
    ]
    valid = bool(info.get("valid", True))
    report = RunReport(
        run_id=sb.run_id,
        action="docs.inspect",
        status="success" if valid else "failed",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params,
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=fpath.name, status="success" if valid else "failed", output_path=str(out_path))],
        warnings=warnings,
        metrics={
            "kind": info.get("kind"),
            "valid": valid,
            "placeholders": info.get("placeholders", {}).get("total", 0),
            "warnings": info.get("warnings", 0),
            "errors": info.get("errors", 0),
        },
        error=None if valid else "文档检查未通过（无法打开或格式无效）",
    )
    sb.save_report(report)
    return report
