from __future__ import annotations

import math
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from docx.shared import Mm
from docxtpl import DocxTemplate, InlineImage

from office_autopilot.core.converter import convert_to_pdf_via_libreoffice, detect_libreoffice
from office_autopilot.core.excel_ops import (
    _is_empty,
    _read_sheet_table,
    _read_sheet_table_with_rows,
    _try_parse_numeric,
    get_tabular_sheet_names,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, PreflightResult, RunReport, WarningItem, utc_now_iso
from office_autopilot.models.template import WordRenderParams

_GROUPED_BUILTINS = frozenset({"rows", "summary", "_group_", "_row_index"})
_SUMMARY_ROW_LABELS = frozenset({"总计", "合计", "total", "grand total"})


def _format_cell_value(
    val: Any,
    *,
    col_name: str,
    empty_fallback: str,
    number_formats: dict[str, str],
    date_formats: dict[str, str],
) -> Any:
    if _is_empty(val):
        return empty_fallback
    if col_name in date_formats:
        fmt = date_formats[col_name]
        if isinstance(val, datetime) or hasattr(val, "strftime"):
            return val.strftime(fmt)
    if col_name in number_formats:
        ok, num = _try_parse_numeric(val)
        if ok and num is not None:
            try:
                return format(num, number_formats[col_name])
            except Exception:
                return str(num)
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def _render_filename(pattern: str, context: dict[str, Any], row_index: int, ext: str) -> str:
    safe_ctx = {
        k: ("" if v is None else str(v))
        for k, v in context.items()
        if not isinstance(v, (list, dict, InlineImage))
    }
    safe_ctx.setdefault("_row_index", str(row_index))

    raw = RunSandbox.safe_format_template(pattern, safe_ctx).strip(" _-")
    if not raw:
        raw = f"doc_{row_index}"
    if not raw.lower().endswith(ext):
        raw = f"{raw}{ext}"
    return RunSandbox.sanitize_filename(raw, default=f"doc_{row_index}{ext}")


def inspect_word_template(
    template_path: Path,
    excel_path: Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 1,
    column_mapping: dict[str, str] | None = None,
    filename_pattern: str = "{_row_index}",
) -> PreflightResult:
    template_path = Path(template_path)
    excel_path = Path(excel_path)
    mapping = column_mapping or {}

    tpl = DocxTemplate(str(template_path))
    raw_vars = sorted(tpl.get_undeclared_template_variables())
    sheet_names = get_tabular_sheet_names(excel_path)

    selected, headers, indexed_rows, _ = _read_sheet_table_with_rows(
        excel_path, sheet_name=sheet_name, header_row=header_row
    )
    rows = [r for _, r in indexed_rows]
    header_set = set(headers)

    matched: list[str] = []
    missing: list[str] = []
    suggested: dict[str, str] = {}

    for var in raw_vars:
        if var in _GROUPED_BUILTINS:
            matched.append(var)
            continue
        mapped_col = mapping.get(var)
        if mapped_col and mapped_col in header_set:
            matched.append(var)
            suggested[var] = mapped_col
        elif var in header_set:
            matched.append(var)
            suggested[var] = var
        else:
            missing.append(var)

    empty_warnings: dict[str, list[int]] = {}
    for c_idx, col in enumerate(headers):
        empty_rows = [excel_row_num for excel_row_num, r in indexed_rows if _is_empty(r[c_idx])]
        if empty_rows:
            empty_warnings[col] = empty_rows[:50]

    sample_rows = [dict(zip(headers, r)) for r in rows[:5]]
    preview_names: list[str] = []
    for idx, row_dict in enumerate(sample_rows[:3], start=1):
        ctx = dict(row_dict)
        for t_var, col in suggested.items():
            if col in row_dict:
                ctx[t_var] = row_dict[col]
        preview_names.append(_render_filename(filename_pattern, ctx, idx, ".docx"))

    return PreflightResult(
        template_type="docx",
        sheet_names=sheet_names,
        selected_sheet=selected,
        excel_columns=headers,
        sample_rows=sample_rows,
        template_vars=raw_vars,
        matched_vars=matched,
        missing_vars=missing,
        suggested_mapping=suggested,
        empty_cell_warnings=empty_warnings,
        total_rows=len(rows),
        estimated_outputs=len(rows),
        preview_filenames=preview_names,
    )


def _compute_group_summary(headers: list[str], group_rows: list[dict[str, Any]]) -> dict[str, Any]:
    # Exclude pre-existing total/summary rows so aggregated inputs are never double-counted
    first_col = headers[0] if headers else None
    effective_rows = [
        r
        for r in group_rows
        if not (first_col and str(r.get(first_col, "")).strip().lower() in _SUMMARY_ROW_LABELS)
    ]
    if not effective_rows:
        effective_rows = group_rows
    summary: dict[str, Any] = {"count": len(effective_rows)}
    for col in headers:
        nums: list[float] = []
        for r in effective_rows:
            ok, parsed = _try_parse_numeric(r.get(col))
            if ok and parsed is not None:
                nums.append(float(parsed))
        if nums:
            total = sum(nums)
            avg = total / len(nums)
            summary[f"{col}_sum"] = int(total) if total.is_integer() else round(total, 2)
            summary[f"{col}_mean"] = round(avg, 2)
            summary[f"{col}_min"] = int(min(nums)) if min(nums).is_integer() else round(min(nums), 2)
            summary[f"{col}_max"] = int(max(nums)) if max(nums).is_integer() else round(max(nums), 2)
    return summary


def render_word_batch(
    template_path: Path,
    excel_path: Path,
    params: WordRenderParams,
    sandbox: RunSandbox,
    *,
    assets_dir: Path | None = None,
    allow_local_image_paths: bool = False,
) -> RunReport:
    t0 = time.perf_counter()
    template_path, excel_path = Path(template_path), Path(excel_path)
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    outputs: list[Path] = []

    try:
        _, headers, rows, w_list = _read_sheet_table(
            excel_path, sheet_name=params.sheet_name, header_row=params.header_row
        )
        warnings.extend(w_list)
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="template.render_word",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"读取数据源 Excel 失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    if not rows:
        report = RunReport(
            run_id=sandbox.run_id,
            action="template.render_word",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error="数据源 Excel 不含任何有效数据行",
        )
        sandbox.save_report(report)
        return report

    image_spec_map = {spec.column: spec for spec in params.image_columns}
    raw_records = [dict(zip(headers, r)) for r in rows]

    # Check missing template vars for anomaly tracking
    missing_var_count = 0
    try:
        probe_tpl = DocxTemplate(str(template_path))
        tpl_vars = sorted(probe_tpl.get_undeclared_template_variables())
        valid_mapped = {k for k, v in params.column_mapping.items() if v in headers}
        available_keys = (
            set(headers)
            | valid_mapped
            | set(params.extra_context.keys())
            | _GROUPED_BUILTINS
        )
        for v in tpl_vars:
            if v not in available_keys:
                missing_var_count += 1
                warnings.append(
                    WarningItem(code="MISSING_TEMPLATE_VAR", message=f"模板变量「{v}」在数据表及附加字段中未找到")
                )
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="template.render_word",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"读取 Word 模板失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    soffice = detect_libreoffice() if params.export_pdf else None
    if params.export_pdf and soffice is None:
        warnings.append(
            WarningItem(
                code="LIBREOFFICE_MISSING",
                message="未检测到 LibreOffice，已跳过联动导出 PDF，保留生成的 .docx 文件",
            )
        )

    def _build_row_context(tpl: DocxTemplate, rec: dict[str, Any], row_idx: int) -> dict[str, Any]:
        ctx: dict[str, Any] = {}
        for col, raw_val in rec.items():
            if col in image_spec_map:
                if _is_empty(raw_val):
                    ctx[col] = params.empty_value_fallback
                else:
                    resolved = sandbox.resolve_asset_image(
                        str(raw_val),
                        assets_dir=assets_dir,
                        allow_local_image_paths=allow_local_image_paths,
                    )
                    if resolved is None:
                        warnings.append(
                            WarningItem(
                                code="IMAGE_NOT_FOUND_OR_BLOCKED",
                                message=f"第 {row_idx} 行图片列「{col}」值「{raw_val}」未在允许素材目录中找到或被安全拦截",
                                row=row_idx,
                            )
                        )
                        ctx[col] = params.empty_value_fallback
                    else:
                        spec = image_spec_map[col]
                        kwargs = {"width": Mm(spec.width_mm)}
                        if spec.height_mm is not None:
                            kwargs["height"] = Mm(spec.height_mm)
                        ctx[col] = InlineImage(tpl, str(resolved), **kwargs)
            else:
                ctx[col] = _format_cell_value(
                    raw_val,
                    col_name=col,
                    empty_fallback=params.empty_value_fallback,
                    number_formats=params.number_formats,
                    date_formats=params.date_formats,
                )

        # Apply explicit column_mapping (template_var -> excel_col)
        for tpl_var, src_col in params.column_mapping.items():
            if src_col in ctx:
                ctx[tpl_var] = ctx[src_col]

        ctx.update(params.extra_context)
        ctx["_row_index"] = row_idx
        return ctx

    if params.mode == "per_row":
        for idx, rec in enumerate(raw_records, start=1):
            out_path: Path | None = None
            try:
                tpl = DocxTemplate(str(template_path))
                ctx = _build_row_context(tpl, rec, idx)
                out_name = _render_filename(params.filename_pattern, ctx, idx, ".docx")
                out_path = sandbox.unique_output_path(out_name)
                tpl.render(ctx)
                tpl.save(str(out_path))
                outputs.append(out_path)
                file_results.append(FileResult(input_name=f"row_{idx}", status="success", output_path=str(out_path)))
            except Exception as exc:
                file_results.append(FileResult(input_name=f"row_{idx}", status="failed", error=str(exc)))
                warnings.append(WarningItem(code="RENDER_ROW_FAILED", message=f"第 {idx} 行渲染失败：{exc}", row=idx))
            # PDF export is isolated: a LibreOffice failure never invalidates a saved .docx row
            if out_path is not None and params.export_pdf and soffice is not None:
                try:
                    pdf_p = convert_to_pdf_via_libreoffice(out_path, sandbox.outputs_dir, soffice_path=soffice)
                    outputs.append(pdf_p)
                except Exception as exc:
                    warnings.append(
                        WarningItem(
                            code="EXPORT_FAILED",
                            message=f"第 {idx} 行 Word 已生成，但导出 PDF 失败：{exc}",
                            row=idx,
                            file=out_path.name,
                        )
                    )
    else:
        # Grouped mode
        groups: dict[str, list[dict[str, Any]]] = {}
        if not params.group_column or params.group_column == "_all_":
            groups["全部数据"] = raw_records
        else:
            if params.group_column not in headers:
                report = RunReport(
                    run_id=sandbox.run_id,
                    action="template.render_word",
                    status="failed",
                    finished_at=utc_now_iso(),
                    duration_ms=int((time.perf_counter() - t0) * 1000),
                    params=params.model_dump(),
                    error=f"分组列「{params.group_column}」不存在",
                )
                sandbox.save_report(report)
                return report
            for rec in raw_records:
                gval = rec.get(params.group_column)
                gname = "未分类" if _is_empty(gval) else str(gval).strip()
                groups.setdefault(gname, []).append(rec)

        for idx, (gname, g_records) in enumerate(groups.items(), start=1):
            out_path: Path | None = None
            try:
                tpl = DocxTemplate(str(template_path))
                formatted_rows = [_build_row_context(tpl, r, r_i) for r_i, r in enumerate(g_records, start=1)]
                ctx = dict(formatted_rows[0]) if formatted_rows else {}
                ctx["rows"] = formatted_rows
                ctx["summary"] = _compute_group_summary(headers, g_records)
                ctx["_group_"] = gname
                ctx.update(params.extra_context)
                pattern = params.filename_pattern
                if pattern == "{_row_index}":
                    pattern = "{_group_}"
                out_name = _render_filename(pattern, ctx, idx, ".docx")
                out_path = sandbox.unique_output_path(out_name)
                tpl.render(ctx)
                tpl.save(str(out_path))
                outputs.append(out_path)
                file_results.append(FileResult(input_name=gname, status="success", output_path=str(out_path)))
            except Exception as exc:
                file_results.append(FileResult(input_name=gname, status="failed", error=str(exc)))
                warnings.append(WarningItem(code="RENDER_GROUP_FAILED", message=f"分组「{gname}」渲染失败：{exc}"))
            if out_path is not None and params.export_pdf and soffice is not None:
                try:
                    pdf_p = convert_to_pdf_via_libreoffice(out_path, sandbox.outputs_dir, soffice_path=soffice)
                    outputs.append(pdf_p)
                except Exception as exc:
                    warnings.append(
                        WarningItem(
                            code="EXPORT_FAILED",
                            message=f"分组「{gname}」Word 已生成，但导出 PDF 失败：{exc}",
                            file=out_path.name,
                        )
                    )

    success_cnt = sum(1 for fr in file_results if fr.status == "success")
    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "failed" if success_cnt == 0 else ("partial_success" if failed_cnt > 0 else "success")

    primary: Path | None = outputs[0] if outputs else None
    if params.bundle_zip and len(outputs) > 1:
        bundle = sandbox.create_zip_bundle(outputs, zip_name="word_batch.zip")
        outputs.append(bundle)
        primary = bundle

    report = RunReport(
        run_id=sandbox.run_id,
        action="template.render_word",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary) if primary else None,
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={
            "generated_docs": success_cnt,
            "failed_docs": failed_cnt,
            "anomaly_count": missing_var_count,
        },
        error=None if success_cnt > 0 else "未能生成任何 Word 文档",
    )
    sandbox.save_report(report)
    return report
