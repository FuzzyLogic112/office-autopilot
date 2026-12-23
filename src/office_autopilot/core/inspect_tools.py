"""统一检查与校验：大纲、统计、占位符（{{变量}}）、空单元格/未填充标签与问题列表。

复用第三方开源项目 officekit（MIT）的 view_outline / view_stats / view_issues /
validate_document，并在此基础上补齐：Word 页眉页脚与文本框占位符、PPT 表格与
备注占位符、Excel 空单元格统计。
"""
from __future__ import annotations

import csv
from pathlib import Path
from typing import Any, Dict, List

from .textops import PLACEHOLDER_RE, count_placeholders, iter_docx_paragraphs, iter_pptx_paragraphs, placeholder_name
from .util import ValidationError, human_size

SUPPORTED = (".docx", ".xlsx", ".pptx", ".pdf")


def detect_kind(path: "str | Path") -> str:
    suffix = Path(path).suffix.lower()
    if suffix == ".docx":
        return "docx"
    if suffix == ".xlsx":
        return "xlsx"
    if suffix == ".pptx":
        return "pptx"
    if suffix == ".pdf":
        return "pdf"
    if suffix == ".csv":
        return "csv"
    if suffix == ".json":
        return "json"
    raise ValidationError(
        f"不支持的文件类型：{suffix or '（无扩展名）'}（支持 .docx / .xlsx / .pptx / .pdf）",
        code="unsupported_file_type",
    )


def _scan_xlsx(path: Path) -> Dict[str, Any]:
    from openpyxl import load_workbook

    wb = load_workbook(str(path), read_only=True, data_only=False)
    counts: Dict[str, int] = {}
    locations: List[Dict[str, str]] = []
    empty_cells = 0
    total_cells = 0
    formula_cells = 0
    sheet_info: List[Dict[str, Any]] = []
    try:
        for ws in wb.worksheets:
            rows = 0
            cols = 0
            scanned = 0
            for row in ws.iter_rows():
                rows += 1
                if len(row) > cols:
                    cols = len(row)
                for cell in row:
                    scanned += 1
                    total_cells += 1
                    v = cell.value
                    if v is None or v == "":
                        empty_cells += 1
                    else:
                        if isinstance(v, str) and v.startswith("="):
                            formula_cells += 1
                        if isinstance(v, str) and "{{" in v:
                            for m in PLACEHOLDER_RE.finditer(v):
                                name = placeholder_name(m.group(1))
                                counts[name] = counts.get(name, 0) + 1
                                if len(locations) < 30:
                                    locations.append({"name": name, "where": f"{ws.title}!{cell.coordinate}"})
                if scanned > 200000:  # 安全上限，防止超大表拖慢检查
                    break
            sheet_info.append({"name": ws.title, "rows": rows, "cols": cols})
    finally:
        wb.close()
    return {
        "placeholder_counts": counts,
        "placeholder_locations": locations,
        "empty_cells": empty_cells,
        "total_cells": total_cells,
        "formula_cells": formula_cells,
        "sheet_info": sheet_info,
    }


def _scan_csv(path: Path) -> Dict[str, Any]:
    last_err = None
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                sample = fh.read(8192)
                fh.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                except csv.Error:
                    dialect = csv.excel
                rows = list(csv.reader(fh, dialect))
            break
        except UnicodeDecodeError as exc:
            last_err = exc
            continue
    else:
        raise ValidationError(f"无法识别 CSV 编码：{path.name}（{last_err}）", code="csv_encoding")
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    header = rows[0] if rows else []
    counts: Dict[str, int] = {}
    for r in rows:
        for cell in r:
            for m in PLACEHOLDER_RE.finditer(cell or ""):
                name = placeholder_name(m.group(1))
                counts[name] = counts.get(name, 0) + 1
    return {
        "header": [h.strip() for h in header],
        "rows": max(0, len(rows) - 1),
        "cols": len(header),
        "placeholder_counts": counts,
    }


def _fallback_outline(path: Path, kind: str) -> Dict[str, Any]:
    """与 officekit.view_outline 结构一致的兼容实现（规避 openpyxl 3.1 只读对象差异）。"""
    if kind == "xlsx":
        from openpyxl import load_workbook

        wb = load_workbook(str(path), read_only=True)
        try:
            sheets = []
            for name in wb.sheetnames:
                ws = wb[name]
                try:
                    dim = ws.calculate_dimension() or ""
                except Exception:
                    dim = ""
                sheets.append({"name": name, "dimension": dim})
            return {"kind": "xlsx", "sheets": sheets}
        finally:
            wb.close()
    if kind == "docx":
        from docx import Document

        doc = Document(str(path))
        headings = []
        for para in doc.paragraphs:
            style = (para.style.name or "") if para.style else ""
            if style.startswith("Heading") and para.text.strip():
                digits = style.replace("Heading", "").strip()
                headings.append({"level": int(digits) if digits.isdigit() else 1, "text": para.text})
        return {"kind": "docx", "headings": headings}
    if kind == "pptx":
        from pptx import Presentation

        prs = Presentation(str(path))
        slides = []
        for i, slide in enumerate(prs.slides, 1):
            title = slide.shapes.title.text if slide.shapes.title is not None else ""
            slides.append({"index": i, "title": title or ""})
        return {"kind": "pptx", "slides": slides}
    raise ValueError(f"unknown kind {kind}")


def inspect_file(path: "str | Path", strict: bool = False) -> Dict[str, Any]:
    """检查单个文档（docx / xlsx / pptx，附加支持 csv）。

    返回结构::

        {
          "file": 绝对路径, "name": 文件名, "kind": "docx|xlsx|pptx|csv",
          "size_bytes": int, "size_human": str, "valid": bool,
          "stats": {...}, "outline": {...},
          "placeholders": {"names": [...], "counts": {...}, "total": int},
          "issues": [{"code", "severity", "message"}, ...],
          "warnings": int, "errors": int
        }
    """
    from office_autopilot._vendor.officekit import core as ok_core
    from office_autopilot._vendor.officekit import view as ok_view

    p = Path(path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p}", code="file_not_found")
    kind = detect_kind(p)
    size = p.stat().st_size

    issues: List[Dict[str, Any]] = []
    stats: Dict[str, Any] = {}
    outline: Dict[str, Any] = {}
    counts: Dict[str, int] = {}
    locations: List[Dict[str, str]] = []
    valid = True

    if kind == "csv":
        info = _scan_csv(p)
        stats = {"rows": info["rows"], "columns": info["cols"], "header": info["header"]}
        outline = {"kind": "csv", "columns": info["header"]}
        counts = info["placeholder_counts"]
    elif kind == "pdf":
        from .pdf_tools import inspect_pdf

        pi = inspect_pdf(p)
        return {
            "file": str(p.resolve()), "name": p.name, "kind": "pdf",
            "size_bytes": size, "size_human": human_size(size),
            "valid": pi["valid"],
            "strict_failed": bool(strict and (pi["errors"] or pi["warnings"])),
            "stats": pi["stats"], "outline": pi["outline"],
            "placeholders": {"names": [], "counts": {}, "total": 0, "locations": []},
            "issues": pi["issues"], "warnings": pi["warnings"], "errors": pi["errors"],
        }
    else:
        # 1) 基础可打开性校验（来自 officekit）
        base_issues = ok_core.validate_document(p)
        if base_issues:
            valid = False
            for msg in base_issues:
                issues.append({"code": "cannot_open", "severity": "error", "message": msg})
            return {
                "file": str(p.resolve()), "name": p.name, "kind": kind,
                "size_bytes": size, "size_human": human_size(size),
                "valid": False, "stats": {}, "outline": {},
                "placeholders": {"names": [], "counts": {}, "total": 0, "locations": []},
                "issues": issues, "warnings": 0, "errors": len(issues),
            }

        try:
            stats = ok_view.view_stats(p)
        except Exception as exc:  # noqa: BLE001
            valid = False
            issues.append({"code": "read_error", "severity": "error", "message": f"读取文档统计失败：{exc}"})
        try:
            outline = ok_view.view_outline(p)
        except Exception:
            # openpyxl 3.1 的只读工作表没有 .dimensions 属性，officekit.view_outline 会报错；
            # 这里用兼容方式生成等价的大纲结构。
            try:
                outline = _fallback_outline(p, kind)
            except Exception as exc:  # noqa: BLE001
                valid = False
                issues.append({"code": "read_error", "severity": "error", "message": f"读取文档大纲失败：{exc}"})

        if kind == "docx":
            try:
                from docx import Document
                doc = Document(str(p))
                counts = count_placeholders(iter_docx_paragraphs(doc))
                # 统计未填充标签所在位置（前 20 处）
                for para in iter_docx_paragraphs(doc):
                    txt = para.text or ""
                    if "{{" in txt:
                        for m in PLACEHOLDER_RE.finditer(txt):
                            if len(locations) < 20:
                                locations.append({"name": placeholder_name(m.group(1)),
                                                  "where": txt.strip()[:40]})
                if not doc.paragraphs and not doc.tables and not counts:
                    issues.append({"code": "empty", "severity": "warning", "message": "文档没有任何正文内容"})
            except Exception as exc:  # noqa: BLE001
                valid = False
                issues.append({"code": "read_error", "severity": "error", "message": f"解析 Word 文档失败：{exc}"})
        elif kind == "pptx":
            try:
                from pptx import Presentation
                prs = Presentation(str(p))
                counts = count_placeholders(iter_pptx_paragraphs(prs, include_notes=True))
                for idx, slide in enumerate(prs.slides, 1):
                    for shape in getattr(slide, "shapes", []):
                        if getattr(shape, "has_text_frame", False) and "{{" in (shape.text_frame.text or ""):
                            for m in PLACEHOLDER_RE.finditer(shape.text_frame.text):
                                if len(locations) < 20:
                                    locations.append({"name": placeholder_name(m.group(1)), "where": f"第 {idx} 页"})
                if len(prs.slides) == 0:
                    issues.append({"code": "empty", "severity": "warning", "message": "演示文稿没有任何幻灯片"})
                # 若幻灯片没有标题占位符，用第一段非空文本作为大纲标题
                out_slides = outline.get("slides") if isinstance(outline, dict) else None
                if out_slides:
                    for idx, slide in enumerate(prs.slides):
                        if idx < len(out_slides) and not out_slides[idx].get("title"):
                            for shape in getattr(slide, "shapes", []):
                                if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                                    out_slides[idx]["title"] = shape.text_frame.text.strip().split("\n")[0][:60]
                                    break
            except Exception as exc:  # noqa: BLE001
                valid = False
                issues.append({"code": "read_error", "severity": "error", "message": f"解析 PPT 文档失败：{exc}"})
        elif kind == "xlsx":
            try:
                x = _scan_xlsx(p)
                counts = x["placeholder_counts"]
                locations = x["placeholder_locations"]
                stats["empty_cells"] = x["empty_cells"]
                stats["total_cells"] = x["total_cells"]
                stats["formula_cells"] = x["formula_cells"]
                if x["empty_cells"] > 0:
                    issues.append({
                        "code": "empty_cells", "severity": "warning",
                        "message": f"已用区域内有 {x['empty_cells']} 个空单元格（共 {x['total_cells']} 个）",
                    })
                if not x["sheet_info"]:
                    issues.append({"code": "empty", "severity": "warning", "message": "工作簿没有任何工作表"})
            except Exception as exc:  # noqa: BLE001
                valid = False
                issues.append({"code": "read_error", "severity": "error", "message": f"解析 Excel 工作簿失败：{exc}"})

    names = sorted(counts.keys())
    total = int(sum(counts.values()))
    for name in names:
        issues.append({
            "code": "unfilled_placeholder", "severity": "warning",
            "message": f"存在未填充占位符 {{{{ {name} }}}}（{counts[name]} 处）",
        })

    warnings = sum(1 for i in issues if i["severity"] == "warning")
    errors = sum(1 for i in issues if i["severity"] == "error")
    return {
        "file": str(p.resolve()),
        "name": p.name,
        "kind": kind,
        "size_bytes": size,
        "size_human": human_size(size),
        "valid": valid,
        "strict_failed": bool(strict and (errors or warnings)),
        "stats": stats,
        "outline": outline,
        "placeholders": {
            "names": names,
            "counts": counts,
            "total": total,
            "locations": locations,
        },
        "issues": issues,
        "warnings": warnings,
        "errors": errors,
    }


def scan_placeholders(path: "str | Path") -> List[str]:
    """只返回文档中的占位符名字列表（保持出现顺序）。"""
    from .textops import PLACEHOLDER_RE, iter_docx_paragraphs, iter_pptx_paragraphs, placeholder_name

    p = Path(path)
    kind = detect_kind(p)
    seen: List[str] = []

    def add_from_text(text: str) -> None:
        for m in PLACEHOLDER_RE.finditer(text or ""):
            n = placeholder_name(m.group(1))
            if n not in seen:
                seen.append(n)

    if kind == "docx":
        from docx import Document
        for para in iter_docx_paragraphs(Document(str(p))):
            add_from_text(para.text)
    elif kind == "pptx":
        from pptx import Presentation
        for para in iter_pptx_paragraphs(Presentation(str(p)), include_notes=True):
            add_from_text(para.text)
    elif kind == "xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(str(p), read_only=True, data_only=False)
        try:
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for v in row:
                        if isinstance(v, str) and "{{" in v:
                            add_from_text(v)
        finally:
            wb.close()
    elif kind == "csv":
        info = _scan_csv(p)
        for name in info["placeholder_counts"]:
            if name not in seen:
                seen.append(name)
    return seen
