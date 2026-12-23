"""Excel 日常工具箱：合并、拆分、清洗、分组汇总（全部基于 openpyxl，确定性、零 AI）。"""
from __future__ import annotations

import csv
import datetime as _dt
import os
import re
import unicodedata
from collections import OrderedDict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from .util import (
    AtomicDir,
    EngineError,
    ValidationError,
    display_width,
    format_value,
    safe_filename,
    safe_stem,
    to_number,
    unique_name,
    zip_files,
)

EXCEL_EXT = (".xlsx", ".csv")
FONT_NAME = "Microsoft YaHei"

HEADER_FILL = PatternFill("solid", fgColor="1B4332")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT_NAME, bold=True, color="1F2421", size=13)
BODY_FONT = Font(name=FONT_NAME, color="1F2421", size=10.5)
TOTAL_FONT = Font(name=FONT_NAME, bold=True, color="1F2421", size=10.5)
TOTAL_FILL = PatternFill("solid", fgColor="E7EFEA")
ALT_FILL = PatternFill("solid", fgColor="F5F7F5")
THIN_SIDE = Side(style="thin", color="D9D5CB")
MEDIUM_SIDE = Side(style="medium", color="1B4332")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")


# ---------------------------------------------------------------------------
# 读取
# ---------------------------------------------------------------------------
def _decode_csv(path: Path) -> List[List[str]]:
    last_err: Optional[Exception] = None
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                sample = fh.read(8192)
                fh.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                except csv.Error:
                    dialect = csv.excel
                return [list(r) for r in csv.reader(fh, dialect)]
        except UnicodeDecodeError as exc:
            last_err = exc
            continue
    raise ValidationError(f"无法识别 CSV 文件编码：{path.name}（{last_err}）", code="csv_encoding")


_NUM_LIKE = re.compile(r"^-?(0|[1-9]\d{0,10})(\.\d+)?$")


def _convert_csv_value(raw: str) -> Any:
    s = (raw or "").strip()
    if s == "":
        return None
    if _NUM_LIKE.match(s) and not (len(s) > 1 and s.lstrip("-").startswith("0") and "." not in s):
        try:
            return int(s) if "." not in s else float(s)
        except ValueError:
            return s
    return s


def _clean_headers(raw_headers: Sequence[Any]) -> List[str]:
    cols: List[str] = []
    used: Dict[str, int] = {}
    for i, h in enumerate(raw_headers):
        name = format_value(h) if not isinstance(h, str) else h.strip()
        if not name:
            name = f"列{i + 1}"
        if name in used:
            used[name] += 1
            name = f"{name}_{used[name]}"
        else:
            used[name] = 1
        cols.append(name)
    return cols


def list_sheets(path: "str | Path") -> List[str]:
    p = Path(path)
    if p.suffix.lower() == ".csv":
        return ["CSV"]
    if p.suffix.lower() != ".xlsx":
        raise ValidationError(f"仅支持 .xlsx / .csv：{p.name}", code="unsupported_file_type")
    wb = load_workbook(str(p), read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def read_table(path: "str | Path", sheet: Optional[str] = None):
    """读取 .xlsx 或 .csv 的第一行表头表格，返回列名与行字典列表。"""
    p = Path(path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p}", code="file_not_found")
    ext = p.suffix.lower()
    if ext == ".csv":
        raw = _decode_csv(p)
        raw = [r for r in raw if any(str(c).strip() for c in r)]
        if not raw:
            return {"path": str(p), "name": p.name, "columns": [], "rows": [], "total_rows": 0,
                    "sheets": ["CSV"], "sheet": "CSV", "formats": {}}
        headers = _clean_headers(raw[0])
        rows: List[Dict[str, Any]] = []
        for r in raw[1:]:
            if len(r) > len(headers):
                for j in range(len(headers), len(r)):
                    headers.append(f"列{j + 1}")
            if not any(str(c).strip() for c in r):
                continue
            d = {}
            for j, col in enumerate(headers):
                val = r[j] if j < len(r) else None
                d[col] = _convert_csv_value(val) if isinstance(val, str) or val is None else val
            rows.append(d)
        return {"path": str(p), "name": p.name, "columns": headers, "rows": rows,
                "total_rows": len(rows), "sheets": ["CSV"], "sheet": "CSV", "formats": {}}
    if ext != ".xlsx":
        raise ValidationError(f"仅支持 .xlsx / .csv：{p.name}", code="unsupported_file_type")

    wb = load_workbook(str(p), read_only=True, data_only=True)
    try:
        sheets = list(wb.sheetnames)
        if sheet:
            if sheet not in sheets:
                raise ValidationError(f"工作表不存在：{sheet}（可用：{', '.join(sheets)}）", code="sheet_not_found")
            ws = wb[sheet]
            sheet_name = sheet
        else:
            if not sheets:
                return {"path": str(p), "name": p.name, "columns": [], "rows": [], "total_rows": 0,
                        "sheets": [], "sheet": None, "formats": {}}
            ws = wb.worksheets[0]
            sheet_name = ws.title
        grid: List[List[Any]] = []
        fmt_votes: Dict[int, Dict[str, int]] = {}
        for row in ws.iter_rows():
            vals: List[Any] = []
            for ci, cell in enumerate(row):
                vals.append(cell.value)
                nf = getattr(cell, "number_format", None)
                if (nf and nf != "General"
                        and isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool)):
                    votes = fmt_votes.setdefault(ci, {})
                    votes[nf] = votes.get(nf, 0) + 1
            grid.append(vals)
    finally:
        wb.close()

    # 去掉末尾全空行
    while grid and not any(v is not None and str(v).strip() != "" for v in grid[-1]):
        grid.pop()
    if not grid:
        return {"path": str(p), "name": p.name, "columns": [], "rows": [], "total_rows": 0,
                "sheets": sheets, "sheet": sheet_name, "formats": {}}
    header_raw = grid[0]
    headers = _clean_headers(header_raw)
    width = len(headers)
    for r in grid[1:]:
        width = max(width, len(r))
    for j in range(len(headers), width):
        headers.append(f"列{j + 1}")
    rows = []
    for r in grid[1:]:
        if not any(v is not None and str(v).strip() != "" for v in r):
            continue
        d = {}
        for j, col in enumerate(headers):
            d[col] = r[j] if j < len(r) else None
        rows.append(d)
    # 记录每列最常见的数字格式（用于识别百分比列、金额列等，供 summary 等后续处理使用）
    formats: Dict[str, str] = {}
    for ci, votes in fmt_votes.items():
        if ci < len(headers) and votes:
            formats[headers[ci]] = max(votes.items(), key=lambda kv: kv[1])[0]
    return {"path": str(p), "name": p.name, "columns": headers, "rows": rows,
            "total_rows": len(rows), "sheets": sheets, "sheet": sheet_name, "formats": formats}


def table_profile(path: "str | Path", sheet: Optional[str] = None, preview_rows: int = 5) -> Dict[str, Any]:
    """给前端/CLI 的表格概览：工作表列表、列名、前几行预览。"""
    t = read_table(path, sheet)
    return {
        "file": t["name"],
        "kind": Path(path).suffix.lower().lstrip("."),
        "sheets": t["sheets"],
        "sheet": t["sheet"],
        "columns": t["columns"],
        "total_rows": t["total_rows"],
        "preview": [{c: format_value(row.get(c)) for c in t["columns"]} for row in t["rows"][:preview_rows]],
    }


# ---------------------------------------------------------------------------
# 写入与样式
# ---------------------------------------------------------------------------
def _autofit(ws, min_width: int = 8, max_width: int = 46, skip_rows: Sequence[int] = ()) -> None:
    widths: Dict[int, int] = {}
    merged_cols = set()
    for mr in ws.merged_cells.ranges:
        for col in range(mr.min_col, mr.max_col + 1):
            merged_cols.add(col)
    for row in ws.iter_rows():
        for cell in row:
            if cell.row in skip_rows or cell.column in merged_cols:
                continue
            v = cell.value
            if v is None:
                continue
            if isinstance(v, _dt.datetime):
                txt = "2026-01-01 00:00"
            elif isinstance(v, _dt.date):
                txt = "2026-01-01"
            else:
                txt = str(v)
            w = display_width(txt) + 3
            if w > widths.get(cell.column, 0):
                widths[cell.column] = w
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_width, min(max_width, w))
    for col in merged_cols:
        if col not in widths:
            ws.column_dimensions[get_column_letter(col)].width = min_width


def _style_header(ws, row: int, ncols: int) -> None:
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = CELL_BORDER
    ws.row_dimensions[row].height = 24


def _write_standard_sheet(ws, columns: Sequence[str], rows: Sequence[Dict[str, Any]],
                          title: Optional[str] = None) -> int:
    """向工作表写入标准表头 + 数据，返回表头所在行号。"""
    r = 1
    if title:
        ws.cell(row=1, column=1, value=title).font = TITLE_FONT
        if len(columns) > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(columns))
        ws.row_dimensions[1].height = 26
        r = 2
    header_row = r
    for c, name in enumerate(columns, 1):
        ws.cell(row=header_row, column=c, value=name)
    _style_header(ws, header_row, len(columns))
    for i, row in enumerate(rows):
        rr = header_row + 1 + i
        for c, name in enumerate(columns, 1):
            v = row.get(name) if isinstance(row, dict) else None
            cell = ws.cell(row=rr, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if isinstance(v, (_dt.datetime, _dt.date)) and not isinstance(v, bool):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = CENTER
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                cell.number_format = "#,##0.##"
        if i % 2 == 1:
            for c in range(1, len(columns) + 1):
                ws.cell(row=rr, column=c).fill = ALT_FILL
    last_row = header_row + len(rows)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    if columns:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(columns))}{max(header_row, last_row)}"
    _autofit(ws, skip_rows=(header_row,) if not title else (1, header_row))
    return header_row


def _atomic_save_wb(wb: Workbook, out_path: "str | Path") -> Path:
    out = Path(out_path)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.oap_tmp_{os.getpid()}.xlsx")
    try:
        wb.save(str(tmp))
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            tmp.unlink(missing_ok=True)
    return out


def _validate_excel_inputs(inputs: "Sequence[str | Path] | str | Path") -> List[Path]:
    if isinstance(inputs, (str, Path)):
        inputs = [inputs]
    paths = [Path(p) for p in inputs]
    if not paths:
        raise ValidationError("请至少选择一个输入文件", code="no_inputs")
    for p in paths:
        if not p.exists():
            raise ValidationError(f"文件不存在：{p.name}", code="file_not_found")
        if p.suffix.lower() not in EXCEL_EXT:
            raise ValidationError(f"不支持的表格文件类型：{p.name}（仅支持 .xlsx / .csv）",
                                  code="unsupported_file_type")
    return paths


def _sheet_title(name: str, used: set) -> str:
    s = re.sub(r"[\[\]:*?/\\]", "_", name).strip() or "Sheet"
    s = s[:31]
    base = s
    i = 2
    while s in used:
        suffix = f"_{i}"
        s = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(s)
    return s


# ---------------------------------------------------------------------------
# 1) 合并
# ---------------------------------------------------------------------------
def excel_merge(inputs: "Sequence[str | Path] | str | Path", out_path: "str | Path",
                mode: str = "vertical") -> Dict[str, Any]:
    """合并多个 .xlsx/.csv。

    mode="vertical"  纵向追加、按表头对齐（后出现的新列自动追加在右侧）
    mode="sheets"    每个文件单独一个工作表
    """
    if mode not in ("vertical", "sheets"):
        raise ValidationError("合并模式仅支持 vertical（纵向追加）或 sheets（一文件一表）", code="invalid_mode")
    paths = _validate_excel_inputs(inputs)
    out = Path(out_path)
    wb = Workbook()
    wb.remove(wb.active)
    warnings: List[str] = []

    if mode == "vertical":
        tables = [read_table(p) for p in paths]
        headers: List[str] = []
        for t in tables:
            for c in t["columns"]:
                if c not in headers:
                    headers.append(c)
        all_rows: List[Dict[str, Any]] = []
        for t in tables:
            if not t["columns"]:
                warnings.append(f"跳过空文件：{t['name']}")
                continue
            for row in t["rows"]:
                all_rows.append({h: row.get(h) for h in headers})
        if not headers:
            raise ValidationError("输入文件中没有可合并的数据表", code="empty_input")
        ws = wb.create_sheet("合并数据")
        _write_standard_sheet(ws, headers, all_rows)
        out = _atomic_save_wb(wb, out)
        return {"out": str(out), "mode": mode, "files": [p.name for p in paths],
                "rows": len(all_rows), "columns": headers, "sheets": ["合并数据"], "warnings": warnings}

    used_titles: set = set()
    total_rows = 0
    sheet_names: List[str] = []
    for p in paths:
        t = read_table(p)
        st = _sheet_title(safe_stem(p.stem, "数据", 24), used_titles)
        ws = wb.create_sheet(st)
        _write_standard_sheet(ws, t["columns"], t["rows"])
        sheet_names.append(st)
        total_rows += len(t["rows"])
    out = _atomic_save_wb(wb, out)
    return {"out": str(out), "mode": mode, "files": [p.name for p in paths],
            "rows": total_rows, "columns": None, "sheets": sheet_names, "warnings": warnings}


# ---------------------------------------------------------------------------
# 2) 拆分
# ---------------------------------------------------------------------------
def _resolve_column(columns: Sequence[str], column: "str | int") -> str:
    if isinstance(column, int):
        idx = column
        if 1 <= idx <= len(columns):
            return columns[idx - 1]
        raise ValidationError(f"列序号超出范围：{idx}（共 {len(columns)} 列）", code="column_not_found")
    col = str(column).strip()
    if col in columns:
        return col
    # 允许用列字母（A、B …）或 1 开始的序号
    if re.fullmatch(r"[A-Za-z]{1,2}", col):
        idx = 0
        for ch in col.upper():
            idx = idx * 26 + (ord(ch) - 64)
        if 1 <= idx <= len(columns):
            return columns[idx - 1]
    if col.isdigit() and 1 <= int(col) <= len(columns):
        return columns[int(col) - 1]
    raise ValidationError(f"找不到列「{column}」。可用列：{', '.join(columns)}", code="column_not_found")


def excel_split(path: "str | Path", column: "str | int", out_dir: "str | Path",
                sheet: Optional[str] = None, max_groups: int = 500) -> Dict[str, Any]:
    """按某列的值把一张表拆成多个 .xlsx，并打包成 zip。"""
    p = Path(path)
    t = read_table(p, sheet)
    if not t["columns"]:
        raise ValidationError("表格为空，无法拆分", code="empty_input")
    col = _resolve_column(t["columns"], column)
    groups: "OrderedDict[str, List[Dict[str, Any]]]" = OrderedDict()
    for row in t["rows"]:
        key = format_value(row.get(col)) or "未填写"
        groups.setdefault(key, []).append(row)
    if not groups:
        raise ValidationError("表格没有数据行，无法拆分", code="empty_input")
    if len(groups) > max_groups:
        raise ValidationError(f"分组数量过多（{len(groups)} 组，上限 {max_groups}），请检查列「{col}」",
                              code="too_many_groups")

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    stem = safe_stem(p.stem, "数据", 40)
    used_names: set = set()
    used_titles: set = set()
    stage = AtomicDir()
    zip_name = f"{stem}_按{col}_拆分.zip"
    zip_name = unique_name(used_names, zip_name)
    used_names.add(zip_name)
    group_info: List[Dict[str, Any]] = []
    staged_files: List[Path] = []
    try:
        for value, rows in groups.items():
            fname = unique_name(used_names, f"{stem}_{safe_stem(value, '未填写', 40)}.xlsx")
            used_names.add(fname)
            wb = Workbook()
            ws = wb.active
            ws.title = _sheet_title(str(value), used_titles)
            _write_standard_sheet(ws, t["columns"], rows)
            sp = stage.path(fname)
            wb.save(str(sp))
            staged_files.append(sp)
            group_info.append({"value": value, "rows": len(rows), "file": fname})
        zip_staged = zip_files(staged_files, stage.path(zip_name))
        stage.commit(out)
    except Exception:
        stage.abort()
        raise
    return {"out_dir": str(out), "zip": str(out / zip_name), "column": col,
            "groups": group_info, "total_rows": len(t["rows"])}


# ---------------------------------------------------------------------------
# 3) 清洗
# ---------------------------------------------------------------------------
_DATE_RE_YMD = re.compile(r"^(\d{4})\s*[年/\-.]\s*(\d{1,2})\s*[月/\-.]\s*(\d{1,2})\s*日?$")
_DATE_RE_COMPACT = re.compile(r"^(\d{4})(\d{2})(\d{2})$")
_FULLWIDTH = str.maketrans("０１２３４５６７８９．，％－＋", "0123456789.,%-+")


def _parse_date_string(s: str) -> Optional[_dt.date]:
    t = s.strip()
    m = _DATE_RE_YMD.match(t)
    if not m:
        m2 = _DATE_RE_COMPACT.match(t)
        if m2:
            m = m2
    if not m:
        return None
    try:
        return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _normalize_number_string(s: str) -> Optional[Tuple[Any, Optional[str]]]:
    """把 '1,234.50' / '¥1,200' / '12.5%' 等文本数字转换为数值。

    返回 (新值, number_format) 或 None（无需/无法转换）。
    """
    raw = s.strip()
    if not raw or raw.startswith("="):
        return None
    t = raw.translate(_FULLWIDTH).strip()
    pct = t.endswith("%")
    core = t[:-1].strip() if pct else t
    neg = False
    if core.startswith("(") and core.endswith(")"):
        neg = True
        core = core[1:-1]
    core = re.sub(r"[¥￥$€£\s,]", "", core)
    if not core:
        return None
    if core.startswith(("+", "-")):
        core = core[1:] if core[0] == "+" else core
        neg = neg or raw.strip().startswith("-") or t.startswith("-")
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
        num = num / 100.0
        return num, "0.0%"
    if "." not in core:
        return int(num), "#,##0"
    return num, "#,##0.00"


def excel_clean(path: "str | Path", out_path: "str | Path", sheet: Optional[str] = None,
                trim: bool = True, remove_empty: bool = True,
                dedupe_keys: Optional[Sequence[str]] = None,
                normalize_dates: bool = False, normalize_numbers: bool = False,
                keep_columns: Optional[Sequence[str]] = None,
                rename: Optional[Dict[str, str]] = None) -> Dict[str, Any]:
    """清洗 Excel 工作表：去空格、删空行、按列去重、日期/数字规范化、选列与改名。"""
    p = Path(path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p}", code="file_not_found")
    if p.suffix.lower() != ".xlsx":
        raise ValidationError("数据清洗目前仅支持 .xlsx 输入", code="unsupported_file_type")
    out = Path(out_path)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")

    wb = load_workbook(str(p), data_only=False)
    if sheet:
        if sheet not in wb.sheetnames:
            raise ValidationError(f"工作表不存在：{sheet}（可用：{', '.join(wb.sheetnames)}）", code="sheet_not_found")
        ws = wb[sheet]
    else:
        ws = wb.worksheets[0]

    grid: List[List[Any]] = [list(r) for r in ws.iter_rows(values_only=True)]
    while grid and not any(v is not None and str(v).strip() != "" for v in grid[-1]):
        grid.pop()
    if not grid:
        raise ValidationError("工作表为空，无法清洗", code="empty_input")
    max_cols = max(len(r) for r in grid)
    grid = [r + [None] * (max_cols - len(r)) for r in grid]
    headers = _clean_headers(grid[0])
    has_header = any(h not in (None, "") for h in grid[0])
    data_rows = grid[1:] if has_header else grid
    if not has_header:
        headers = [f"列{j + 1}" for j in range(max_cols)]

    # 列筛选（按原始列名），再做列改名
    if keep_columns:
        missing = [c for c in keep_columns if c not in headers]
        if missing:
            raise ValidationError(f"要保留的列不存在：{', '.join(missing)}（可用：{', '.join(headers)}）",
                                  code="column_not_found")
        keep_idx = [headers.index(c) for c in keep_columns]
        headers = [headers[i] for i in keep_idx]
    else:
        keep_idx = list(range(len(headers)))

    renamed_count = 0
    if rename:
        renamed_count = sum(1 for h in headers if h in rename)
        headers = [rename.get(h, h) for h in headers]

    # 若去重键在列里找不到，尝试通过 rename 映射到改名后的列
    key_indices: List[int] = []
    if dedupe_keys:
        for k in dedupe_keys:
            target = k if k in headers else (rename.get(k) if rename else None)
            if target is not None and target in headers:
                key_indices.append(headers.index(target))
            else:
                raise ValidationError(f"去重键列不存在：{k}（可用：{', '.join(headers)}）", code="column_not_found")

    stats = {
        "rows_before": len(data_rows), "trimmed_cells": 0, "removed_empty_rows": 0,
        "removed_duplicates": 0, "dates_normalized": 0, "numbers_normalized": 0,
        "renamed_columns": renamed_count,
    }
    fmt_map: Dict[Tuple[int, int], str] = {}
    cleaned: List[List[Any]] = []

    for r in data_rows:
        if not any(v is not None and str(v).strip() != "" for v in r):
            stats["removed_empty_rows"] += 1
            continue
        new_row: List[Any] = []
        for out_c, src_idx in enumerate(keep_idx):
            v = r[src_idx]
            if isinstance(v, str) and not v.startswith("="):
                if trim:
                    s = v.strip()
                    if s != v:
                        stats["trimmed_cells"] += 1
                    v = s
                if normalize_dates:
                    d = _parse_date_string(v)
                    if d is not None:
                        v = d
                        stats["dates_normalized"] += 1
                        fmt_map[(len(cleaned) + 2, out_c + 1)] = "yyyy-mm-dd"
                if normalize_numbers and isinstance(v, str):
                    res = _normalize_number_string(v)
                    if res is not None:
                        v, nf = res
                        stats["numbers_normalized"] += 1
                        if nf:
                            fmt_map[(len(cleaned) + 2, out_c + 1)] = nf
            new_row.append(v)
        cleaned.append(new_row)

    if key_indices:
        seen = set()
        deduped: List[List[Any]] = []
        kept_fmt: Dict[Tuple[int, int], str] = {}
        for old_i, row in enumerate(cleaned):
            key = tuple(format_value(row[i]) for i in key_indices)
            if key in seen:
                stats["removed_duplicates"] += 1
                continue
            seen.add(key)
            new_i = len(deduped) + 1
            for c in range(1, len(row) + 1):
                if (old_i + 2, c) in fmt_map:
                    kept_fmt[(new_i + 1, c)] = fmt_map[(old_i + 2, c)]
            deduped.append(row)
        cleaned = deduped
        fmt_map = kept_fmt

    # 回写目标工作表
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)
    for c, name in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=name)
    _style_header(ws, 1, len(headers))
    for i, row in enumerate(cleaned):
        rr = 2 + i
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=rr, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if (rr, c) in fmt_map:
                cell.number_format = fmt_map[(rr, c)]
            elif isinstance(v, (_dt.datetime, _dt.date)):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                cell.number_format = "#,##0.##"
        if i % 2 == 1:
            for c in range(1, len(headers) + 1):
                ws.cell(row=rr, column=c).fill = ALT_FILL
    ws.freeze_panes = "A2"
    if headers:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, 1 + len(cleaned))}"
    _autofit(ws, skip_rows=(1,))

    out = _atomic_save_wb(wb, out)
    stats["rows_after"] = len(cleaned)
    return {"out": str(out), "sheet": ws.title, "columns": headers, **stats}


# ---------------------------------------------------------------------------
# 4) 分组汇总
# ---------------------------------------------------------------------------
AGGS = ("sum", "avg", "count", "min", "max")
_AGG_CN = {"sum": "合计", "avg": "平均", "count": "计数", "min": "最小", "max": "最大"}
# 列名中常见的「比例 / 百分比」语义提示
_PERCENT_NAME_RE = re.compile(r"(率|占比|比例|百分比|%|％|同比|环比|增长率|完成度|毛利率|净利率)")

def _looks_ratio_column(col: str, nums: Sequence[float], number_format: Optional[str]) -> bool:
    """判断一列是否为「百分比 / 0–1 小数比率」列（avg 需保留高精度并按百分比显示）。"""
    if number_format and "%" in str(number_format):
        return True
    if not nums:
        return False
    # 0–1 区间且存在真小数（例如 0.185、0.22）：典型的比率列
    if all(-1e-9 <= v <= 1.0 + 1e-9 for v in nums) and any(1e-9 < abs(v) < 1.0 - 1e-9 for v in nums):
        return True
    if _PERCENT_NAME_RE.search(col) and all(abs(v) <= 1.0 for v in nums):
        return True
    return False


def _parse_metrics(metrics: Any) -> Optional[List[Dict[str, str]]]:
    if metrics is None:
        return None
    if isinstance(metrics, str):
        metrics = [m for m in re.split(r"[,，;；\n]+", metrics) if m.strip()]
    out: List[Dict[str, str]] = []
    for m in metrics:
        if isinstance(m, dict):
            col = str(m.get("column") or m.get("col") or "").strip()
            agg = str(m.get("agg") or "sum").lower()
            label = m.get("label")
        elif isinstance(m, str) and (":" in m or "：" in m):
            col, agg = re.split(r"[:：]", m, maxsplit=1)
            col, agg, label = col.strip(), agg.strip().lower(), None
        else:
            raise ValidationError(f"无法识别的汇总指标：{m}（格式应为 列名:sum|avg|count|min|max）",
                                  code="invalid_metrics")
        if not col:
            raise ValidationError("汇总指标缺少列名", code="invalid_metrics")
        if agg not in AGGS:
            raise ValidationError(f"不支持的汇总方式：{agg}（支持 sum / avg / count / min / max）",
                                  code="invalid_metrics")
        out.append({"column": col, "agg": agg, "label": label})
    return out


def excel_summary(inputs: "Sequence[str | Path] | str | Path", out_path: "str | Path",
                  group_by: "str | Sequence[str]", metrics: Any = None) -> Dict[str, Any]:
    """多文件分组汇总：group_by 维度 + sum/count/avg/min/max 指标 → 带样式的 .xlsx 报表。"""
    paths = _validate_excel_inputs(inputs)
    if isinstance(group_by, str):
        group_cols = [g.strip() for g in re.split(r"[,，]+", group_by) if g.strip()]
    else:
        group_cols = [str(g).strip() for g in (group_by or []) if str(g).strip()]
    if not group_cols:
        raise ValidationError("请指定分组列（group_by）", code="missing_group_by")
    metric_defs = _parse_metrics(metrics)

    # 纵向合并所有输入
    all_rows: List[Dict[str, Any]] = []
    union_cols: List[str] = []
    col_formats: Dict[str, str] = {}
    for p in paths:
        t = read_table(p)
        for c in t["columns"]:
            if c not in union_cols:
                union_cols.append(c)
        for c, nf in (t.get("formats") or {}).items():
            if nf and c not in col_formats:
                col_formats[c] = nf
        all_rows.extend(t["rows"])
    if not all_rows:
        raise ValidationError("输入文件里没有数据行，无法汇总", code="empty_input")
    missing = [g for g in group_cols if g not in union_cols]
    if missing:
        raise ValidationError(f"分组列不存在：{', '.join(missing)}（可用：{', '.join(union_cols)}）",
                              code="column_not_found")

    # 默认指标：所有数值列求和；若没有数值列则统计记录数
    if metric_defs is None:
        numeric_cols: List[str] = []
        for c in union_cols:
            if c in group_cols:
                continue
            vals = [to_number(r.get(c)) for r in all_rows]
            if any(v is not None for v in vals) and sum(1 for v in vals if v is not None) >= max(1, len(all_rows) // 3):
                numeric_cols.append(c)
        metric_defs = [{"column": c, "agg": "sum", "label": None} for c in numeric_cols]
    for md in metric_defs:
        if md["column"] not in union_cols:
            raise ValidationError(f"指标列不存在：{md['column']}（可用：{', '.join(union_cols)}）",
                                  code="column_not_found")
        if not md["label"]:
            md["label"] = f"{md['column']}{_AGG_CN[md['agg']]}"

    # 分组
    groups: "OrderedDict[Tuple[str, ...], List[Dict[str, Any]]]" = OrderedDict()
    for row in all_rows:
        key = tuple(format_value(row.get(g)) or "(空)" for g in group_cols)
        groups.setdefault(key, []).append(row)

    def _agg(rows: List[Dict[str, Any]], col: str, agg: str) -> Any:
        vals = [to_number(r.get(col)) for r in rows]
        nums = [v for v in vals if v is not None]
        if agg == "count":
            return sum(1 for r in rows if format_value(r.get(col)) != "")
        if not nums:
            return None
        if agg == "sum":
            s = sum(nums)
            return int(s) if float(s).is_integer() else round(s, 2)
        if agg == "avg":
            avg = sum(nums) / len(nums)
            if _looks_ratio_column(col, nums, col_formats.get(col)):
                # 比率/百分比列：保留至少 4 位小数精度（这里用 6 位），显示为 0.00%
                return round(avg, 6)
            return round(avg, 2)
        if agg == "min":
            m = min(nums)
            return int(m) if float(m).is_integer() else m
        if agg == "max":
            m = max(nums)
            return int(m) if float(m).is_integer() else m
        raise ValidationError(f"不支持的汇总方式：{agg}", code="invalid_metrics")

    # 预先判断每个 avg 指标列是否为比率列（按整列全部数值 + 源 number_format 判断）
    metric_ratio: List[bool] = []
    for md in metric_defs:
        if md["agg"] != "avg":
            metric_ratio.append(False)
            continue
        all_nums = [v for v in (to_number(r.get(md["column"])) for r in all_rows) if v is not None]
        metric_ratio.append(_looks_ratio_column(md["column"], all_nums, col_formats.get(md["column"])))

    def _metric_number_format(m_i: int, v: Any) -> str:
        md = metric_defs[m_i]
        if md["agg"] == "avg" and metric_ratio[m_i]:
            return "0.00%"
        if md["agg"] == "avg" or (isinstance(v, float) and not float(v).is_integer()):
            return "#,##0.00"
        return "#,##0"

    columns = [(g, f"group:{g}", g) for g in group_cols]
    for i, md in enumerate(metric_defs):
        columns.append((md["label"], f"metric:{i}", md["agg"]))
    columns.append(("记录数", "count", "count"))

    wb = Workbook()
    ws = wb.active
    ws.title = "分组汇总"
    ncols = len(columns)
    title = f"{' / '.join(group_cols)} · 分组汇总（共 {len(groups)} 组，{len(all_rows)} 条源记录）"
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 28
    header_row = 2
    for c, (label, _, _) in enumerate(columns, 1):
        ws.cell(row=header_row, column=c, value=label)
    _style_header(ws, header_row, ncols)

    for r_i, (key, rows) in enumerate(groups.items()):
        rr = header_row + 1 + r_i
        for g_i, gv in enumerate(key):
            cell = ws.cell(row=rr, column=1 + g_i, value=gv)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = LEFT
        for m_i, md in enumerate(metric_defs):
            v = _agg(rows, md["column"], md["agg"])
            cell = ws.cell(row=rr, column=1 + len(group_cols) + m_i, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            cell.alignment = CENTER
            if isinstance(v, (int, float)):
                cell.number_format = _metric_number_format(m_i, v)
        cnt_cell = ws.cell(row=rr, column=ncols, value=len(rows))
        cnt_cell.font = BODY_FONT
        cnt_cell.border = CELL_BORDER
        cnt_cell.alignment = CENTER
        if r_i % 2 == 1:
            for c in range(1, ncols + 1):
                ws.cell(row=rr, column=c).fill = ALT_FILL

    # 合计行
    total_row = header_row + 1 + len(groups)
    ws.cell(row=total_row, column=1, value="合计")
    if len(group_cols) > 1:
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=len(group_cols))
    for c in range(1, ncols + 1):
        cell = ws.cell(row=total_row, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
        cell.border = Border(left=THIN_SIDE, right=THIN_SIDE, top=MEDIUM_SIDE, bottom=THIN_SIDE)
        cell.alignment = CENTER if c > 1 else LEFT
    for m_i, md in enumerate(metric_defs):
        v = _agg(all_rows, md["column"], md["agg"])
        cell = ws.cell(row=total_row, column=1 + len(group_cols) + m_i, value=v)
        if isinstance(v, (int, float)):
            cell.number_format = _metric_number_format(m_i, v)
    ws.cell(row=total_row, column=ncols, value=len(all_rows)).number_format = "#,##0"

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    _autofit(ws, skip_rows=(1,))
    for c in range(1, ncols + 1):
        ws.column_dimensions[get_column_letter(c)].width = max(
            ws.column_dimensions[get_column_letter(c)].width or 8, 11)

    # 第二张表：指标说明（列宽收窄 + 自动换行 + 按页宽缩放，避免导出/打印 PDF 时被横向拆成两页）
    ws2 = wb.create_sheet("指标说明")
    ws2.cell(row=1, column=1, value="项目")
    ws2.cell(row=1, column=2, value="内容")
    for _c in (1, 2):
        _hc = ws2.cell(row=1, column=_c)
        _hc.font = HEADER_FONT
        _hc.fill = HEADER_FILL
        _hc.alignment = CENTER
        _hc.border = CELL_BORDER
    ws2.row_dimensions[1].height = 24
    notes = [
        ("分组列", "、".join(group_cols)),
        ("数据来源", "、".join(p.name for p in paths)),
        ("源记录数", str(len(all_rows))),
        ("分组数", str(len(groups))),
        ("指标", "；".join(f"{md['label']} = {md['column']} 的 {md['agg']}" for md in metric_defs) or "（无）"),
        ("生成引擎", "OfficeAutoPilot 本地规则引擎（零 AI）"),
    ]
    for i, (k, v) in enumerate(notes, 2):
        _c1 = ws2.cell(row=i, column=1, value=k)
        _c1.font = BODY_FONT
        _c1.alignment = LEFT
        _c1.border = CELL_BORDER
        _c2 = ws2.cell(row=i, column=2, value=v)
        _c2.font = BODY_FONT
        _c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        _c2.border = CELL_BORDER
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 45
    ws2.sheet_view.showGridLines = False

    # 打印/导出 PDF：两张表都按页宽缩放（fitToWidth=1），不横向分页
    for _ws in (ws, ws2):
        _ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        _ws.page_setup.orientation = "portrait"
        _ws.page_setup.fitToWidth = 1
        _ws.page_setup.fitToHeight = 0
        _ws.print_options.horizontalCentered = True

    out = _atomic_save_wb(wb, out_path)
    return {
        "out": str(out),
        "group_by": group_cols,
        "groups": len(groups),
        "source_rows": len(all_rows),
        "columns": [c[0] for c in columns],
        "metrics": [{"column": md["column"], "agg": md["agg"], "label": md["label"]} for md in metric_defs],
        "files": [p.name for p in paths],
    }
