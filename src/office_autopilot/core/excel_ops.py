from __future__ import annotations

import copy
import csv
import io
import math
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, RunReport, WarningItem, utc_now_iso
from office_autopilot.models.excel import (
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)

HEADER_FILL = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
HEADER_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="1E3A5F")
TOTAL_FILL = PatternFill(start_color="F2F4F7", end_color="F2F4F7", fill_type="solid")
TOTAL_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="111827")
BODY_FONT = Font(name="Microsoft YaHei", size=10, color="1F2937")
THIN_BORDER = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)

DIFF_ADDED_FILL = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
DIFF_MODIFIED_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
DIFF_DELETED_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

_NUMERIC_STRIP_RE = re.compile(r"[¥$€,，\s]")
_SHEET_TITLE_ILLEGAL_RE = re.compile(r"[\[\]:*?/\\']")
_CURRENCY_OR_PCT_RE = re.compile(r"[¥$€%]")
_LEADING_ZERO_CODE_RE = re.compile(r"^0\d+$")


def _display_width(value: Any) -> int:
    if value is None:
        return 0
    s = str(value)
    width = 0
    for ch in s:
        width += 2 if ord(ch) > 127 else 1
    return width


def style_worksheet(ws: openpyxl.worksheet.worksheet.Worksheet, *, freeze_row: int = 2, bold_last_row: bool = False) -> None:
    if ws.max_row == 0 or ws.max_column == 0:
        return
    ws.freeze_panes = f"A{freeze_row}"
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(vertical="center", horizontal="center")
    for r_idx in range(2, ws.max_row + 1):
        is_total = bold_last_row and r_idx == ws.max_row
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = THIN_BORDER
            cell.font = TOTAL_FONT if is_total else BODY_FONT
            if is_total:
                cell.fill = TOTAL_FILL

    for c_idx in range(1, ws.max_column + 1):
        max_w = 8
        for r_idx in range(1, min(ws.max_row, 500) + 1):
            max_w = max(max_w, _display_width(ws.cell(row=r_idx, column=c_idx).value))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max_w + 4, 48)


def _is_empty(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    if isinstance(val, str):
        return val.strip() == ""
    try:
        res = pd.isna(val)
        if isinstance(res, (bool,)):
            return res
    except Exception:
        pass
    return False


def _deduplicate_headers(
    header_vals: list[Any],
    file_name: str,
    sheet_title: str,
) -> tuple[list[str], list[WarningItem]]:
    while header_vals and (header_vals[-1] is None or str(header_vals[-1]).strip() == ""):
        header_vals.pop()
    headers: list[str] = []
    used_headers: set[str] = set()
    warnings: list[WarningItem] = []
    for idx, h in enumerate(header_vals):
        base = str(h).strip() if h is not None and str(h).strip() != "" else f"未命名列_{idx + 1}"
        if base in used_headers:
            suffix_n = 2
            deduped = f"{base}_{suffix_n}"
            while deduped in used_headers:
                suffix_n += 1
                deduped = f"{base}_{suffix_n}"
            warnings.append(
                WarningItem(
                    code="DUPLICATE_COLUMN",
                    message=f"文件 {file_name} 工作表 {sheet_title} 存在重复列名「{base}」，已自动重命名为「{deduped}」",
                    file=file_name,
                )
            )
            used_headers.add(deduped)
            headers.append(deduped)
        else:
            used_headers.add(base)
            headers.append(base)
    return headers, warnings


def _read_csv_with_rows(
    file_path: Path,
    header_row: int = 1,
) -> tuple[str, list[str], list[tuple[int, list[Any]]], list[WarningItem]]:
    raw_bytes = file_path.read_bytes()
    text: str | None = None
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    # Use io.StringIO(newline="") + csv.reader so embedded newlines inside quoted
    # fields are preserved, and sniff the delimiter (, ; TAB) like office-autopilot v1.1.x.
    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    raw_rows = [list(r) for r in csv.reader(io.StringIO(text, newline=""), dialect)]
    if len(raw_rows) < header_row:
        return "CSV", [], [], []

    headers, warnings = _deduplicate_headers(list(raw_rows[header_row - 1]), file_path.name, "CSV")
    col_count = len(headers)
    indexed_rows: list[tuple[int, list[Any]]] = []
    for offset, raw_row in enumerate(raw_rows[header_row:], start=1):
        excel_row_num = header_row + offset
        sliced: list[Any] = [c if c != "" else None for c in raw_row[:col_count]]
        if len(sliced) < col_count:
            sliced.extend([None] * (col_count - len(sliced)))
        if all(_is_empty(v) for v in sliced):
            continue
        indexed_rows.append((excel_row_num, sliced))
    return "CSV", headers, indexed_rows, warnings


def get_tabular_sheet_names(file_path: Path) -> list[str]:
    file_path = Path(file_path)
    if file_path.suffix.lower() == ".csv":
        return ["CSV"]
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _read_sheet_table_with_rows(
    file_path: Path,
    sheet_name: str | None = None,
    header_row: int = 1,
) -> tuple[str, list[str], list[tuple[int, list[Any]]], list[WarningItem]]:
    file_path = Path(file_path)
    if file_path.suffix.lower() == ".csv":
        return _read_csv_with_rows(file_path, header_row=header_row)

    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        if sheet_name is not None:
            if sheet_name not in wb.sheetnames:
                raise KeyError(f"工作表不存在：{sheet_name}")
            ws = wb[sheet_name]
        else:
            ws = wb.active

        raw_rows = list(ws.iter_rows(values_only=True))
        if len(raw_rows) < header_row:
            return ws.title, [], [], []

        raw_header = list(raw_rows[header_row - 1])
        # Forward-fill merged header cells (e.g. A1:B1 = 「人员信息」) so multi-level
        # headers don't silently produce 未命名列_2 / 未命名列_3.
        merged_header_ranges = 0
        for mrange in ws.merged_cells.ranges:
            if not (mrange.min_row <= header_row <= mrange.max_row):
                continue
            top_val = ws.cell(row=mrange.min_row, column=mrange.min_col).value
            if _is_empty(top_val):
                continue
            while len(raw_header) < mrange.max_col:
                raw_header.append(None)
            filled_any = False
            for ci in range(mrange.min_col - 1, mrange.max_col):
                if _is_empty(raw_header[ci]):
                    raw_header[ci] = top_val
                    filled_any = True
            if filled_any:
                merged_header_ranges += 1

        headers, warnings = _deduplicate_headers(raw_header, file_path.name, ws.title)
        if merged_header_ranges > 0:
            warnings.append(
                WarningItem(
                    code="MERGED_HEADER",
                    message=f"文件 {file_path.name} 工作表 {ws.title} 表头行包含 {merged_header_ranges} 处合并单元格，已自动向前填充合并主值",
                    file=file_path.name,
                )
            )
        col_count = len(headers)

        # Propagate top-left values across merged data-region cells so split/aggregate don't misclassify as 未分类
        merged_fill_map: dict[tuple[int, int], Any] = {}
        merged_data_ranges = 0
        for mrange in ws.merged_cells.ranges:
            if mrange.max_row <= header_row or mrange.min_col > col_count:
                continue
            top_val = ws.cell(row=mrange.min_row, column=mrange.min_col).value
            if _is_empty(top_val):
                continue
            merged_data_ranges += 1
            for rr in range(max(mrange.min_row, header_row + 1), mrange.max_row + 1):
                for cc in range(mrange.min_col, min(mrange.max_col, col_count) + 1):
                    merged_fill_map[(rr, cc)] = top_val

        if merged_data_ranges > 0:
            warnings.append(
                WarningItem(
                    code="MERGED_DATA_CELLS",
                    message=f"文件 {file_path.name} 工作表 {ws.title} 数据区包含 {merged_data_ranges} 处合并单元格，已自动填充合并主值以防拆表或汇总错位",
                    file=file_path.name,
                )
            )

        indexed_rows: list[tuple[int, list[Any]]] = []
        none_coords: list[tuple[int, int]] = []
        for offset, raw_row in enumerate(raw_rows[header_row:], start=1):
            excel_row_num = header_row + offset
            sliced = list(raw_row[:col_count])
            if len(sliced) < col_count:
                sliced.extend([None] * (col_count - len(sliced)))
            for c_idx in range(col_count):
                if sliced[c_idx] is None:
                    filled = merged_fill_map.get((excel_row_num, c_idx + 1))
                    if filled is not None:
                        sliced[c_idx] = filled
                    elif offset <= 500:
                        none_coords.append((excel_row_num, c_idx + 1))
            if all(_is_empty(v) for v in sliced):
                continue
            indexed_rows.append((excel_row_num, sliced))

        # Detect uncached Excel formulas (data_only=True reads them as None) and alert the user explicitly
        if none_coords:
            none_by_row: dict[int, set[int]] = {}
            for r_num, c_num in none_coords:
                none_by_row.setdefault(r_num, set()).add(c_num)
            wb_f = openpyxl.load_workbook(file_path, data_only=False, read_only=True)
            try:
                ws_f = wb_f[ws.title]
                uncached_cnt = 0
                sample_formula = ""
                max_check_row = max(none_by_row.keys())
                for r_idx_f, f_row in enumerate(
                    ws_f.iter_rows(min_row=header_row + 1, max_row=max_check_row, max_col=col_count, values_only=True),
                    start=header_row + 1,
                ):
                    cols_to_check = none_by_row.get(r_idx_f)
                    if not cols_to_check:
                        continue
                    for c_num in cols_to_check:
                        if c_num - 1 < len(f_row):
                            fv = f_row[c_num - 1]
                            if isinstance(fv, str) and fv.startswith("="):
                                uncached_cnt += 1
                                if not sample_formula:
                                    sample_formula = fv
                if uncached_cnt > 0:
                    warnings.append(
                        WarningItem(
                            code="UNCACHED_FORMULA",
                            message=(
                                f"文件 {file_path.name} 工作表 {ws.title} 检测到至少 {uncached_cnt} 个未缓存计算结果的公式单元格（如 {sample_formula}），"
                                "离线读取会得到空值；建议先用 Excel/LibreOffice 保存重算，或在「格式转换」中转为 .xlsx。"
                            ),
                            file=file_path.name,
                        )
                    )
            finally:
                wb_f.close()

        return ws.title, headers, indexed_rows, warnings
    finally:
        wb.close()


def _read_sheet_table(
    file_path: Path,
    sheet_name: str | None = None,
    header_row: int = 1,
) -> tuple[str, list[str], list[list[Any]], list[WarningItem]]:
    title, headers, indexed_rows, warnings = _read_sheet_table_with_rows(
        file_path, sheet_name=sheet_name, header_row=header_row
    )
    return title, headers, [r for _, r in indexed_rows], warnings


def preview_excel(file: Path, sheet_name: str | None = None, header_row: int = 1, max_rows: int = 5) -> dict[str, Any]:
    sheet_names = get_tabular_sheet_names(file)
    selected, headers, rows, warnings = _read_sheet_table(file, sheet_name=sheet_name, header_row=header_row)
    sample = [dict(zip(headers, r)) for r in rows[:max_rows]]
    return {
        "sheet_names": sheet_names,
        "selected_sheet": selected,
        "columns": headers,
        "total_rows": len(rows),
        "sample_rows": sample,
        "warnings": [w.model_dump() for w in warnings],
    }


def merge_excels(files: list[Path], params: ExcelMergeParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    frames: list[pd.DataFrame] = []
    ordered_cols: list[str] = []

    for fpath in files:
        fpath = Path(fpath)
        try:
            sheet_names = get_tabular_sheet_names(fpath)
        except Exception as exc:
            err_msg = f"读取表格失败：{exc}"
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=err_msg))
            warnings.append(WarningItem(code="XLSX_READ_FAILED", message=f"文件 {fpath.name} {err_msg}", file=fpath.name))
            continue

        if params.sheet_mode == "all":
            target_sheets = sheet_names
        elif params.sheet_mode == "named":
            if params.sheet_name and params.sheet_name in sheet_names:
                target_sheets = [params.sheet_name]
            else:
                warnings.append(
                    WarningItem(
                        code="MISSING_SHEET",
                        message=f"文件 {fpath.name} 缺少指定工作表「{params.sheet_name}」，已跳过",
                        file=fpath.name,
                    )
                )
                file_results.append(FileResult(input_name=fpath.name, status="skipped", error=f"缺少工作表 {params.sheet_name}"))
                continue
        else:
            target_sheets = [sheet_names[0]] if sheet_names else []

        loaded_any = False
        for sname in target_sheets:
            try:
                actual_name, headers, rows, w_list = _read_sheet_table(
                    fpath, sheet_name=sname, header_row=params.header_row
                )
                warnings.extend(w_list)
                if not headers:
                    continue
                df = pd.DataFrame(rows, columns=headers)
                for c in headers:
                    if c not in ordered_cols:
                        ordered_cols.append(c)
                if params.add_source_cols:
                    df["_来源文件"] = fpath.name
                    df["_来源工作表"] = actual_name
                frames.append(df)
                loaded_any = True
            except Exception as exc:
                warnings.append(
                    WarningItem(
                        code="SHEET_READ_ERROR",
                        message=f"读取 {fpath.name} / {sname} 失败：{exc}",
                        file=fpath.name,
                    )
                )

        if loaded_any:
            file_results.append(FileResult(input_name=fpath.name, status="success"))
        else:
            file_results.append(FileResult(input_name=fpath.name, status="skipped", error="无有效数据行"))

    if not frames:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.merge",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=file_results,
            warnings=warnings,
            error="未能从输入文件中读取到任何有效表格数据",
        )
        sandbox.save_report(report)
        return report

    if params.align == "intersection":
        data_cols_sets = [set(df.columns) - {"_来源文件", "_来源工作表"} for df in frames]
        common = set.intersection(*data_cols_sets)
        final_cols = [c for c in ordered_cols if c in common and c not in {"_来源文件", "_来源工作表"}]
        if params.add_source_cols:
            final_cols.extend(["_来源文件", "_来源工作表"])
        merged = pd.concat([df[[c for c in final_cols if c in df.columns]] for df in frames], ignore_index=True)
    else:
        final_cols = [c for c in ordered_cols if not (params.add_source_cols and c in {"_来源文件", "_来源工作表"})]
        if params.add_source_cols:
            final_cols.extend(["_来源文件", "_来源工作表"])
        merged = pd.concat(frames, ignore_index=True, sort=False)
        merged = merged.reindex(columns=final_cols)

    out_path = sandbox.unique_output_path(params.output_name)
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "合并结果"
    ws_out.append(list(merged.columns))
    for row in merged.itertuples(index=False, name=None):
        ws_out.append([None if _is_empty(v) else v for v in row])
    style_worksheet(ws_out)
    wb_out.save(out_path)

    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "partial_success" if failed_cnt > 0 else "success"
    report = RunReport(
        run_id=sandbox.run_id,
        action="excel.merge",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=file_results,
        warnings=warnings,
        metrics={"merged_rows": len(merged), "merged_columns": len(merged.columns), "failed_files": failed_cnt},
    )
    sandbox.save_report(report)
    return report


def split_excel(file: Path, params: ExcelSplitParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    file = Path(file)
    warnings: list[WarningItem] = []

    try:
        header_styles = []
        col_widths: dict[int, float | None] = {}
        if file.suffix.lower() != ".csv":
            wb_src = openpyxl.load_workbook(file, data_only=False)
            ws_src = wb_src[params.sheet_name] if params.sheet_name else wb_src.active
            for col_idx in range(1, ws_src.max_column + 1):
                c = ws_src.cell(row=params.header_row, column=col_idx)
                header_styles.append(
                    {
                        "font": copy.copy(c.font),
                        "fill": copy.copy(c.fill),
                        "border": copy.copy(c.border),
                        "alignment": copy.copy(c.alignment),
                        "number_format": c.number_format,
                    }
                )
                col_widths[col_idx] = ws_src.column_dimensions[get_column_letter(col_idx)].width
            wb_src.close()

        _, headers, rows, w_list = _read_sheet_table(file, sheet_name=params.sheet_name, header_row=params.header_row)
        warnings.extend(w_list)
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.split",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=[FileResult(input_name=file.name, status="failed", error=str(exc))],
            error=f"读取源表失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    if params.split_column not in headers:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.split",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=[FileResult(input_name=file.name, status="failed", error=f"拆分列不存在：{params.split_column}")],
            error=f"拆分依据列「{params.split_column}」不存在，可选列：{', '.join(headers)}",
        )
        sandbox.save_report(report)
        return report

    split_idx = headers.index(params.split_column)
    groups: dict[str, list[list[Any]]] = {}
    for row in rows:
        raw_val = row[split_idx]
        group_name = params.empty_group_name if _is_empty(raw_val) else str(raw_val).strip()
        groups.setdefault(group_name, []).append(row)

    outputs: list[Path] = []
    summary_rows: list[list[Any]] = []
    file_results: list[FileResult] = []

    for group_name, group_rows in groups.items():
        fname = params.filename_pattern.replace("{group}", group_name)
        if not fname.lower().endswith(".xlsx"):
            fname = f"{fname}.xlsx"
        out_path = sandbox.unique_output_path(fname)

        wb_g = openpyxl.Workbook()
        ws_g = wb_g.active
        safe_sheet_title = _SHEET_TITLE_ILLEGAL_RE.sub("_", group_name).strip(" '")[:28] or "Sheet1"
        ws_g.title = safe_sheet_title
        ws_g.append(headers)
        for row in group_rows:
            ws_g.append(row)

        # Preserve source header cell styling and column widths
        ws_g.freeze_panes = "A2"
        for col_idx in range(1, len(headers) + 1):
            cell = ws_g.cell(row=1, column=col_idx)
            if col_idx - 1 < len(header_styles):
                st = header_styles[col_idx - 1]
                cell.font = copy.copy(st["font"])
                cell.fill = copy.copy(st["fill"])
                cell.border = copy.copy(st["border"])
                cell.alignment = copy.copy(st["alignment"])
                cell.number_format = st["number_format"]
            w = col_widths.get(col_idx)
            if w:
                ws_g.column_dimensions[get_column_letter(col_idx)].width = w
            else:
                max_w = max([_display_width(headers[col_idx - 1])] + [_display_width(r[col_idx - 1]) for r in group_rows[:200]])
                ws_g.column_dimensions[get_column_letter(col_idx)].width = min(max_w + 4, 48)
        wb_g.save(out_path)
        outputs.append(out_path)
        summary_rows.append([group_name, len(group_rows), out_path.name])
        file_results.append(FileResult(input_name=group_name, status="success", output_path=str(out_path), meta={"rows": len(group_rows)}))

    summary_path = sandbox.unique_output_path("split_summary.xlsx")
    wb_sum = openpyxl.Workbook()
    ws_sum = wb_sum.active
    ws_sum.title = "拆分汇总"
    ws_sum.append(["分组名称", "行数", "输出文件名"])
    for sr in summary_rows:
        ws_sum.append(sr)
    style_worksheet(ws_sum)
    wb_sum.save(summary_path)
    outputs.append(summary_path)

    primary = summary_path
    if params.bundle_zip:
        zip_path = sandbox.create_zip_bundle(outputs, zip_name="all_split.zip")
        outputs.append(zip_path)
        primary = zip_path

    report = RunReport(
        run_id=sandbox.run_id,
        action="excel.split",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary),
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={"group_count": len(groups), "total_rows": len(rows)},
    )
    sandbox.save_report(report)
    return report


def _try_parse_date(val: Any, fmt: str) -> tuple[bool, Any]:
    if _is_empty(val):
        return True, None
    if isinstance(val, datetime):
        return True, val.strftime(fmt)
    if hasattr(val, "strftime"):
        return True, val.strftime(fmt)
    s = str(val).strip()
    # 纯数字串只有 8 位 YYYYMMDD 才可能是日期；像 "00123" 这样的编号不要交给 dateutil 猜
    if s.isdigit() and len(s) != 8:
        return False, val
    for candidate_fmt in (
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%Y.%m.%d",
        "%Y年%m月%d日",
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
        "%Y%m%d",
    ):
        try:
            return True, datetime.strptime(s, candidate_fmt).strftime(fmt)
        except ValueError:
            continue
    parsed = pd.to_datetime(s, errors="coerce")
    if pd.notna(parsed):
        return True, parsed.strftime(fmt)
    return False, val


def _try_parse_numeric(val: Any) -> tuple[bool, Any]:
    if _is_empty(val):
        return True, None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if isinstance(val, float) and not math.isfinite(val):
            return False, val
        return True, val
    s = str(val).strip()
    if _LEADING_ZERO_CODE_RE.match(s):
        # Keep leading-zero codes such as "00123" as text instead of turning them into 123
        return True, s
    is_percent = s.endswith("%")
    cleaned = _NUMERIC_STRIP_RE.sub("", s).rstrip("%")
    try:
        num = float(cleaned)
        if not math.isfinite(num):
            return False, val
        if is_percent:
            num = num / 100.0
        elif num.is_integer() and "." not in cleaned:
            return True, int(num)
        return True, num
    except ValueError:
        return False, val


_DATE_RE_YMD = re.compile(r"^(\d{4})\s*[年/\-.]\s*(\d{1,2})\s*[月/\-.]\s*(\d{1,2})\s*日?$")
_DATE_RE_COMPACT = re.compile(r"^(\d{4})(\d{2})(\d{2})$")
_FULLWIDTH_TRANS = str.maketrans("０１２３４５６７８９．，％－＋", "0123456789.,%-+")


def _normalize_number_cell(s: str) -> tuple[Any, str | None] | None:
    """把 '1,234.50' / '¥1,200' / '12.5%' / '(500)' 等文本数字转为数值，保留前导零编号。"""
    raw = s.strip()
    if not raw or raw.startswith("="):
        return None
    t = raw.translate(_FULLWIDTH_TRANS).strip()
    pct = t.endswith("%")
    core = t[:-1].strip() if pct else t
    neg = False
    if core.startswith("(") and core.endswith(")"):
        neg = True
        core = core[1:-1]
    core = core.lstrip("¥￥$€£").strip()
    core = re.sub(r"[\s,]", "", core)
    if not core:
        return None
    if core.startswith(("+", "-")):
        if core[0] == "-":
            neg = not neg
        core = core[1:]
    if not re.fullmatch(r"\d+(\.\d+)?", core):
        return None
    if len(core.replace(".", "")) > 15:
        return None
    int_part = core.split(".")[0]
    if len(int_part) > 1 and int_part.startswith("0") and not pct:
        return None  # 保留前导零的编号（如 00123）
    num: float = float(core)
    if neg:
        num = -num
    if pct:
        return num / 100.0, "0.00%"
    if "." not in core:
        return int(num), "#,##0"
    return num, "#,##0.00"


def clean_excel(file: Path, params: ExcelCleanParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    file = Path(file)
    warnings: list[WarningItem] = []

    try:
        _, headers, indexed_rows, w_list = _read_sheet_table_with_rows(
            file, sheet_name=params.sheet_name, header_row=params.header_row
        )
        warnings.extend(w_list)
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.clean",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=[FileResult(input_name=file.name, status="failed", error=str(exc))],
            error=f"读取表格失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    # Optional column selection (keep_columns) then rename (rename_columns)
    renamed_cols = 0
    if params.keep_columns:
        missing_keep = [c for c in params.keep_columns if c not in headers]
        for col in missing_keep:
            warnings.append(WarningItem(code="MISSING_COLUMN", message=f"要保留的列「{col}」在表中不存在，已忽略", file=file.name))
        keep_idx = [headers.index(c) for c in params.keep_columns if c in headers]
        if not keep_idx:
            report = RunReport(
                run_id=sandbox.run_id,
                action="excel.clean",
                status="failed",
                finished_at=utc_now_iso(),
                duration_ms=int((time.perf_counter() - t0) * 1000),
                params=params.model_dump(),
                files=[FileResult(input_name=file.name, status="failed", error="keep_columns 指定的列均不存在")],
                error="要保留的列均不存在，无法清洗",
            )
            sandbox.save_report(report)
            return report
        headers = [headers[i] for i in keep_idx]
        indexed_rows = [(rnum, [row[i] for i in keep_idx]) for rnum, row in indexed_rows]
    if params.rename_columns:
        renamed_cols = sum(1 for h in headers if h in params.rename_columns)
        headers = [params.rename_columns.get(h, h) for h in headers]

    rows = [r for _, r in indexed_rows]

    def _resolve_ref(col: str) -> str | None:
        if col in headers:
            return col
        mapped = params.rename_columns.get(col)
        if mapped and mapped in headers:
            return mapped
        return None

    # Never deduplicate on a subset of a composite key or bypass required fields.
    mandatory = set(params.dedup_columns + params.required_columns)
    referenced = mandatory.union(params.date_columns, params.numeric_columns)
    missing = {col for col in referenced if _resolve_ref(col) is None}
    for col in sorted(missing):
        warnings.append(WarningItem(code="MISSING_COLUMN", message=f"清洗规则引用的列「{col}」在表中不存在", file=file.name))
    if missing & mandatory:
        msg = f"缺少去重或必填列：{', '.join(sorted(missing & mandatory))}，已停止清洗"
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.clean",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=[FileResult(input_name=file.name, status="failed", error=msg)],
            warnings=warnings,
            error=msg,
        )
        sandbox.save_report(report)
        return report

    col_index = {h: i for i, h in enumerate(headers)}
    cleaned_records: list[tuple[int, list[Any]]] = []
    cell_formats: dict[tuple[int, int], str] = {}
    dates_normalized = 0
    numbers_normalized = 0

    # Step 1: whitespace trim + optional normalize_dates / normalize_numbers (preserving 1-based row numbers)
    for excel_row_num, row in indexed_rows:
        new_row = list(row)
        if params.trim_whitespace:
            new_row = [
                re.sub(r"[\u200b\u00a0\ufeff]", "", v).strip() if isinstance(v, str) else v
                for v in new_row
            ]
        if params.normalize_dates or params.normalize_numbers:
            for ci, val in enumerate(new_row):
                if not isinstance(val, str) or val.startswith("=") or not val.strip():
                    continue
                if params.normalize_dates:
                    ok_d, parsed_d = _try_parse_date(val, params.date_format)
                    if ok_d and parsed_d is not None and parsed_d != val:
                        new_row[ci] = parsed_d
                        cell_formats[(excel_row_num, ci + 1)] = "@"
                        dates_normalized += 1
                        continue
                if params.normalize_numbers:
                    res_num = _normalize_number_cell(val)
                    if res_num is not None:
                        num_val, num_fmt = res_num
                        new_row[ci] = num_val
                        if num_fmt:
                            cell_formats[(excel_row_num, ci + 1)] = num_fmt
                        numbers_normalized += 1
        cleaned_records.append((excel_row_num, new_row))

    # Step 2: deduplication
    dedup_cols = [c for c in (_resolve_ref(x) for x in params.dedup_columns) if c]
    removed_duplicates = 0
    if dedup_cols:
        key_indices = [col_index[c] for c in dedup_cols]
        seen_keys: dict[tuple[Any, ...], int] = {}
        deduped: list[tuple[int, list[Any]]] = []
        if params.dedup_keep == "first":
            for rec in cleaned_records:
                key = tuple("" if _is_empty(rec[1][k]) else str(rec[1][k]) for k in key_indices)
                if key in seen_keys:
                    removed_duplicates += 1
                    continue
                seen_keys[key] = 1
                deduped.append(rec)
        else:
            for rec in reversed(cleaned_records):
                key = tuple("" if _is_empty(rec[1][k]) else str(rec[1][k]) for k in key_indices)
                if key in seen_keys:
                    removed_duplicates += 1
                    continue
                seen_keys[key] = 1
                deduped.append(rec)
            deduped.reverse()
        cleaned_records = deduped

    # Step 3: date, numeric, and required validation
    valid_records: list[tuple[int, list[Any]]] = []
    anomaly_entries: list[list[Any]] = []
    anomaly_row_set: set[int] = set()

    date_col_refs = [c for c in (_resolve_ref(x) for x in params.date_columns) if c]
    numeric_col_refs = [c for c in (_resolve_ref(x) for x in params.numeric_columns) if c]
    required_col_refs = [c for c in (_resolve_ref(x) for x in params.required_columns) if c]

    for excel_row_num, row in cleaned_records:
        row_issues: list[tuple[str, Any, str]] = []

        for col in date_col_refs:
            ci = col_index[col]
            ok, parsed = _try_parse_date(row[ci], params.date_format)
            if ok:
                row[ci] = parsed
            else:
                row_issues.append((col, row[ci], f"无法解析为日期（目标格式 {params.date_format}）"))

        for col in numeric_col_refs:
            ci = col_index[col]
            ok, parsed = _try_parse_numeric(row[ci])
            if ok:
                row[ci] = parsed
            else:
                row_issues.append((col, row[ci], "无法解析为有效数值"))

        for col in required_col_refs:
            ci = col_index[col]
            if _is_empty(row[ci]):
                row_issues.append((col, row[ci], "必填列为空"))

        if row_issues:
            anomaly_row_set.add(excel_row_num)
            for col, raw_val, reason in row_issues:
                anomaly_entries.append([excel_row_num, col, raw_val, reason])
                warnings.append(
                    WarningItem(
                        code="VALIDATION_ANOMALY",
                        message=f"第 {excel_row_num} 行列「{col}」异常：{reason}",
                        file=file.name,
                        row=excel_row_num,
                    )
                )
            if not params.drop_invalid_rows:
                valid_records.append((excel_row_num, row))
        else:
            valid_records.append((excel_row_num, row))

    out_path = sandbox.unique_output_path(params.output_name)
    wb_out = openpyxl.Workbook()
    ws_clean = wb_out.active
    ws_clean.title = "清洗后数据"
    ws_clean.append(headers)
    for out_row_idx, (excel_row_num, r) in enumerate(valid_records, start=2):
        ws_clean.append(r)
        for c_idx in range(1, len(headers) + 1):
            fmt = cell_formats.get((excel_row_num, c_idx))
            if fmt:
                ws_clean.cell(row=out_row_idx, column=c_idx).number_format = fmt
    style_worksheet(ws_clean)

    ws_err = wb_out.create_sheet("校验异常行")
    ws_err.append(["原表行号", "异常列名", "原始值", "异常原因"])
    for item in anomaly_entries:
        ws_err.append(item)
    style_worksheet(ws_err)
    wb_out.save(out_path)

    report = RunReport(
        run_id=sandbox.run_id,
        action="excel.clean",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=file.name, status="success", output_path=str(out_path))],
        warnings=warnings,
        metrics={
            "input_rows": len(rows),
            "output_rows": len(valid_records),
            "removed_duplicates": removed_duplicates,
            "anomaly_count": len(anomaly_row_set),
            "anomaly_field_issues": len(anomaly_entries),
            "dropped_invalid_rows": len(anomaly_row_set) if params.drop_invalid_rows else 0,
            "dates_normalized": dates_normalized,
            "numbers_normalized": numbers_normalized,
            "renamed_columns": renamed_cols,
        },
    )
    sandbox.save_report(report)
    return report


def _values_equal(v1: Any, v2: Any, *, ignore_whitespace: bool, tolerance: float) -> bool:
    if _is_empty(v1) and _is_empty(v2):
        return True
    if _is_empty(v1) or _is_empty(v2):
        return False

    s1 = str(v1).strip() if ignore_whitespace else str(v1)
    s2 = str(v2).strip() if ignore_whitespace else str(v2)

    # Preserve currency/percent symbol distinctions (e.g. ¥100 vs $100) and leading-zero codes ("00123" vs "123")
    if isinstance(v1, str) or isinstance(v2, str):
        m1 = _CURRENCY_OR_PCT_RE.findall(s1)
        m2 = _CURRENCY_OR_PCT_RE.findall(s2)
        if m1 != m2:
            return False
        if _LEADING_ZERO_CODE_RE.match(s1) or _LEADING_ZERO_CODE_RE.match(s2):
            return s1 == s2

    if isinstance(v1, (int, float)) and isinstance(v2, (int, float)) and not isinstance(v1, bool) and not isinstance(v2, bool):
        if math.isfinite(float(v1)) and math.isfinite(float(v2)):
            return abs(float(v1) - float(v2)) <= tolerance
        return False

    ok1, n1 = _try_parse_numeric(v1)
    ok2, n2 = _try_parse_numeric(v2)
    if ok1 and ok2 and n1 is not None and n2 is not None and not isinstance(v1, bool) and not isinstance(v2, bool):
        return abs(float(n1) - float(n2)) <= tolerance
    return s1 == s2


def _index_by_key(
    headers: list[str],
    rows: list[list[Any]],
    key_columns: list[str],
    *,
    ignore_whitespace: bool,
) -> tuple[dict[tuple[str, ...], dict[str, Any]], list[str]]:
    indexed: dict[tuple[str, ...], dict[str, Any]] = {}
    duplicates: list[str] = []
    for row in rows:
        rec = dict(zip(headers, row))
        key_parts = []
        for kc in key_columns:
            v = rec.get(kc)
            if _is_empty(v):
                s = ""
            elif isinstance(v, float) and math.isfinite(v) and v.is_integer():
                s = str(int(v))
            else:
                s = str(v).strip() if ignore_whitespace else str(v)
            key_parts.append(s)
        key = tuple(key_parts)
        if key in indexed:
            duplicates.append(" | ".join(key))
        else:
            indexed[key] = rec
    return indexed, duplicates


def diff_excels(old_file: Path, new_file: Path, params: ExcelDiffParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    old_file, new_file = Path(old_file), Path(new_file)
    warnings: list[WarningItem] = []

    try:
        _, old_headers, old_rows, w1 = _read_sheet_table(old_file, sheet_name=params.old_sheet, header_row=params.header_row)
        _, new_headers, new_rows, w2 = _read_sheet_table(new_file, sheet_name=params.new_sheet, header_row=params.header_row)
        warnings.extend(w1 + w2)
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.diff",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"读取对比表格失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    for label, hdrs in (("旧表", old_headers), ("新表", new_headers)):
        missing_keys = [k for k in params.key_columns if k not in hdrs]
        if missing_keys:
            msg = f"{label}缺少主键列：{', '.join(missing_keys)}"
            report = RunReport(
                run_id=sandbox.run_id,
                action="excel.diff",
                status="failed",
                finished_at=utc_now_iso(),
                duration_ms=int((time.perf_counter() - t0) * 1000),
                params=params.model_dump(),
                error=msg,
            )
            sandbox.save_report(report)
            return report

    old_map, old_dups = _index_by_key(old_headers, old_rows, params.key_columns, ignore_whitespace=params.ignore_whitespace)
    new_map, new_dups = _index_by_key(new_headers, new_rows, params.key_columns, ignore_whitespace=params.ignore_whitespace)
    if old_dups or new_dups:
        parts = []
        if old_dups:
            parts.append(f"旧表重复主键：{', '.join(old_dups[:10])}")
        if new_dups:
            parts.append(f"新表重复主键：{', '.join(new_dups[:10])}")
        msg = "存在重复主键，拒绝模糊错配（" + "；".join(parts) + "）"
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.diff",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=msg,
        )
        sandbox.save_report(report)
        return report

    if params.compare_columns:
        compare_cols = []
        for c in params.compare_columns:
            if c in params.key_columns:
                continue
            if c in old_headers and c in new_headers:
                compare_cols.append(c)
            else:
                warnings.append(
                    WarningItem(
                        code="MISSING_COMPARE_COLUMN",
                        message=f"指定对比列「{c}」在旧表或新表中不存在，已跳过",
                    )
                )
    else:
        compare_cols = [c for c in new_headers if c in old_headers and c not in params.key_columns]

    all_keys = list(old_map.keys()) + [k for k in new_map.keys() if k not in old_map]
    added_cnt = modified_cnt = deleted_cnt = unchanged_cnt = 0
    full_rows: list[tuple[str, list[Any], set[int]]] = []
    field_changes: list[list[Any]] = []
    add_del_rows: list[tuple[str, list[Any]]] = []

    display_cols = ["变更状态"] + list(params.key_columns) + compare_cols

    for key in all_keys:
        in_old = key in old_map
        in_new = key in new_map
        key_str = " | ".join(key)

        if in_new and not in_old:
            added_cnt += 1
            rec = new_map[key]
            row_vals = ["新增"] + [rec.get(c) for c in params.key_columns] + [rec.get(c) for c in compare_cols]
            full_rows.append(("added", row_vals, set()))
            add_del_rows.append(("added", row_vals))
        elif in_old and not in_new:
            deleted_cnt += 1
            rec = old_map[key]
            row_vals = ["删除"] + [rec.get(c) for c in params.key_columns] + [rec.get(c) for c in compare_cols]
            full_rows.append(("deleted", row_vals, set()))
            add_del_rows.append(("deleted", row_vals))
        else:
            o_rec = old_map[key]
            n_rec = new_map[key]
            changed_col_indices: set[int] = set()
            row_vals: list[Any] = [""] + [n_rec.get(c) for c in params.key_columns]
            for idx, col in enumerate(compare_cols):
                ov, nv = o_rec.get(col), n_rec.get(col)
                if not _values_equal(ov, nv, ignore_whitespace=params.ignore_whitespace, tolerance=params.numeric_tolerance):
                    changed_col_indices.add(1 + len(params.key_columns) + idx)
                    row_vals.append(f"{'' if ov is None else ov} → {'' if nv is None else nv}")
                    field_changes.append([key_str, col, ov, nv])
                else:
                    row_vals.append(nv)
            if changed_col_indices:
                modified_cnt += 1
                row_vals[0] = "修改"
                full_rows.append(("modified", row_vals, changed_col_indices))
            else:
                unchanged_cnt += 1
                row_vals[0] = "无变化"
                full_rows.append(("unchanged", row_vals, set()))

    out_path = sandbox.unique_output_path(params.output_name)
    wb_out = openpyxl.Workbook()

    ws_sum = wb_out.active
    ws_sum.title = "汇总统计"
    ws_sum.append(["指标", "数量"])
    ws_sum.append(["旧表总行数", len(old_map)])
    ws_sum.append(["新表总行数", len(new_map)])
    ws_sum.append(["新增行数", added_cnt])
    ws_sum.append(["修改行数", modified_cnt])
    ws_sum.append(["删除行数", deleted_cnt])
    ws_sum.append(["无变化行数", unchanged_cnt])
    ws_sum.append(["字段变更明细条数", len(field_changes)])
    style_worksheet(ws_sum)

    ws_full = wb_out.create_sheet("全量对比视图")
    ws_full.append(display_cols)
    for status_tag, row_vals, changed_cols in full_rows:
        ws_full.append(row_vals)
        r_idx = ws_full.max_row
        if status_tag == "added":
            for c in ws_full[r_idx]:
                c.fill = DIFF_ADDED_FILL
        elif status_tag == "deleted":
            for c in ws_full[r_idx]:
                c.fill = DIFF_DELETED_FILL
        elif status_tag == "modified":
            ws_full.cell(row=r_idx, column=1).fill = DIFF_MODIFIED_FILL
            for col_0 in changed_cols:
                ws_full.cell(row=r_idx, column=col_0 + 1).fill = DIFF_MODIFIED_FILL
    style_worksheet(ws_full)

    ws_changes = wb_out.create_sheet("字段变更明细")
    ws_changes.append(["主键值", "变更列名", "旧值", "新值"])
    for ch in field_changes:
        ws_changes.append(ch)
    style_worksheet(ws_changes)

    ws_ad = wb_out.create_sheet("仅新增与删除")
    ws_ad.append(display_cols)
    for status_tag, row_vals in add_del_rows:
        ws_ad.append(row_vals)
        r_idx = ws_ad.max_row
        fill = DIFF_ADDED_FILL if status_tag == "added" else DIFF_DELETED_FILL
        for c in ws_ad[r_idx]:
            c.fill = fill
    style_worksheet(ws_ad)

    wb_out.save(out_path)

    report = RunReport(
        run_id=sandbox.run_id,
        action="excel.diff",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[
            FileResult(input_name=old_file.name, status="success"),
            FileResult(input_name=new_file.name, status="success", output_path=str(out_path)),
        ],
        warnings=warnings,
        metrics={
            "added": added_cnt,
            "modified": modified_cnt,
            "deleted": deleted_cnt,
            "unchanged": unchanged_cnt,
            "field_changes": len(field_changes),
        },
    )
    sandbox.save_report(report)
    return report


_PERCENT_NAME_RE = re.compile(r"(率|占比|比例|百分比|%|％|同比|环比|增长率|完成度|毛利率|净利率)")


def _looks_ratio_column(col: str, nums: list[float]) -> bool:
    """判断一列是否为 0–1 小数比率列（mean 需保留高精度并按百分比显示）。"""
    if not nums:
        return False
    if all(-1e-9 <= v <= 1.0 + 1e-9 for v in nums) and any(1e-9 < abs(v) < 1.0 - 1e-9 for v in nums):
        return True
    if _PERCENT_NAME_RE.search(col) and all(abs(v) <= 1.0 for v in nums):
        return True
    return False


def aggregate_excel(file: Path, params: ExcelAggregateParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    file = Path(file)
    warnings: list[WarningItem] = []

    try:
        _, headers, rows, w_list = _read_sheet_table(file, sheet_name=params.sheet_name, header_row=params.header_row)
        warnings.extend(w_list)
    except Exception as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.aggregate",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"读取汇总表失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    missing = [c for c in params.group_by if c not in headers] + [a.column for a in params.aggregations if a.column not in headers]
    if missing:
        report = RunReport(
            run_id=sandbox.run_id,
            action="excel.aggregate",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"汇总引用的列不存在：{', '.join(sorted(set(missing)))}",
        )
        sandbox.save_report(report)
        return report

    df = pd.DataFrame(rows, columns=headers)
    for g in params.group_by:
        df[g] = df[g].apply(lambda v: "未分类" if _is_empty(v) else str(v).strip())

    # Safely coerce numeric columns needed for numeric aggregations
    numeric_needed = {a.column for a in params.aggregations if a.func in {"sum", "mean", "min", "max"}}
    for col in numeric_needed:
        bad_count = 0
        coerced = []
        for v in df[col]:
            ok, parsed = _try_parse_numeric(v)
            if ok:
                coerced.append(parsed)
            else:
                bad_count += 1
                coerced.append(None)
        if bad_count > 0:
            warnings.append(
                WarningItem(
                    code="NON_NUMERIC_SKIPPED",
                    message=f"列「{col}」有 {bad_count} 个非数值单元格，聚合时已跳过",
                    file=file.name,
                )
            )
        df[col] = pd.to_numeric(coerced, errors="coerce")

    grouped = df.groupby(params.group_by, dropna=False, sort=False)
    result_df = pd.DataFrame(index=grouped.size().index).reset_index()

    ratio_cols: set[str] = set()
    for spec in params.aggregations:
        if spec.func != "mean":
            continue
        nums = [float(v) for v in df[spec.column].dropna().tolist()]
        if _looks_ratio_column(spec.column, nums):
            ratio_cols.add(spec.column)

    agg_col_names: list[tuple[str, str, str]] = []
    for spec in params.aggregations:
        out_col = f"{spec.column}_{spec.func}"
        if out_col in result_df.columns:
            idx = 2
            while f"{out_col}_{idx}" in result_df.columns:
                idx += 1
            out_col = f"{out_col}_{idx}"
        series = getattr(grouped[spec.column], spec.func)()
        precision = 6 if (spec.func == "mean" and spec.column in ratio_cols) else 4
        vals = [None if pd.isna(v) else round(float(v), precision) if isinstance(v, float) else int(v) for v in series.values]
        result_df[out_col] = vals
        agg_col_names.append((out_col, spec.column, spec.func))

    if params.sort_by and params.sort_by in result_df.columns:
        result_df = result_df.sort_values(by=params.sort_by, ascending=not params.descending, kind="mergesort").reset_index(drop=True)

    out_path = sandbox.unique_output_path(params.output_name)
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "分组汇总"
    ws_out.append(list(result_df.columns))
    for row in result_df.itertuples(index=False, name=None):
        ws_out.append([None if _is_empty(v) else v for v in row])

    data_end_row = ws_out.max_row
    if params.include_total_row and len(result_df) > 0:
        total_row: list[Any] = ["总计"] + [""] * (len(params.group_by) - 1)
        for out_col, src_col, func in agg_col_names:
            if func == "sum":
                s = df[src_col].sum(skipna=True)
                total_row.append(round(float(s), 4) if pd.notna(s) else 0)
            elif func == "mean":
                m = df[src_col].mean(skipna=True)
                precision = 6 if src_col in ratio_cols else 4
                total_row.append(round(float(m), precision) if pd.notna(m) else 0)
            elif func == "count":
                total_row.append(int(df[src_col].count()))
            elif func == "min":
                mn = df[src_col].min(skipna=True)
                total_row.append(round(float(mn), 4) if pd.notna(mn) else None)
            elif func == "max":
                mx = df[src_col].max(skipna=True)
                total_row.append(round(float(mx), 4) if pd.notna(mx) else None)
        ws_out.append(total_row)

    style_worksheet(ws_out, bold_last_row=params.include_total_row and len(result_df) > 0)
    # Apply readable numeric formatting to aggregated value columns
    metric_start_col = len(params.group_by) + 1
    for offset, (_, src_col, func) in enumerate(agg_col_names):
        col_idx = metric_start_col + offset
        if func == "mean" and src_col in ratio_cols:
            num_fmt = "0.00%"
        else:
            num_fmt = "#,##0" if func == "count" else "#,##0.00"
        for r_idx in range(2, ws_out.max_row + 1):
            c = ws_out.cell(row=r_idx, column=col_idx)
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                c.number_format = num_fmt

    if params.add_bar_chart and len(result_df) > 0 and agg_col_names:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = f"{params.group_by[0]} 分组汇总"
        chart.y_axis.title = agg_col_names[0][0]
        chart.x_axis.title = params.group_by[0]
        first_metric_col = len(params.group_by) + 1
        data_ref = Reference(ws_out, min_col=first_metric_col, min_row=1, max_row=data_end_row)
        cats_ref = Reference(ws_out, min_col=1, min_row=2, max_row=data_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 16
        chart.height = 10
        anchor_col = get_column_letter(ws_out.max_column + 2)
        ws_out.add_chart(chart, f"{anchor_col}2")

    wb_out.save(out_path)

    report = RunReport(
        run_id=sandbox.run_id,
        action="excel.aggregate",
        status="success",
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=[FileResult(input_name=file.name, status="success", output_path=str(out_path))],
        warnings=warnings,
        metrics={"groups": len(result_df), "source_rows": len(rows)},
    )
    sandbox.save_report(report)
    return report
