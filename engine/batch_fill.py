"""Excel / CSV 驱动的模板批量生成（docx / pptx / xlsx）。

流程：扫描模板占位符 → 读取数据源（.xlsx / .csv）→ 自动匹配列名（支持手工覆盖）
→ 按行填充并生成自定义文件名 → 全部输出先写入暂存目录，最后统一提交并打包 ZIP。
任一行失败都会回滚暂存目录，不会留下半成品。
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .excel_tools import read_table
from .inspect import scan_placeholders
from .textops import (
    PLACEHOLDER_RE,
    iter_docx_paragraphs,
    iter_pptx_paragraphs,
    normalize_column_key,
    placeholder_name,
    replace_paragraph,
)
from .util import (
    AtomicDir,
    ValidationError,
    format_value,
    safe_filename,
    safe_stem,
    unique_name,
    zip_files,
)

TEMPLATE_EXT = (".docx", ".pptx", ".xlsx")
DATA_EXT = (".xlsx", ".csv")


# ---------------------------------------------------------------------------
# 数据源
# ---------------------------------------------------------------------------
def read_data_source(path: "str | Path", sheet: Optional[str] = None) -> Dict[str, Any]:
    """读取 .xlsx / .csv 数据源，所有值格式化为字符串，供映射预览与填充使用。"""
    p = Path(path)
    if not p.exists():
        raise ValidationError(f"数据文件不存在：{p}", code="file_not_found")
    if p.suffix.lower() not in DATA_EXT:
        raise ValidationError(f"数据源仅支持 .xlsx / .csv：{p.name}", code="unsupported_file_type")
    t = read_table(p, sheet)
    rows: List[Dict[str, str]] = []
    for row in t["rows"]:
        rows.append({c: format_value(row.get(c)) for c in t["columns"]})
    return {
        "name": t["name"],
        "path": str(p),
        "sheets": t["sheets"],
        "sheet": t["sheet"],
        "columns": t["columns"],
        "rows": rows,
        "total_rows": len(rows),
        "preview": rows[:5],
    }


def auto_map(placeholders: Sequence[str], columns: Sequence[str]) -> Dict[str, str]:
    """占位符 → 列名 的自动匹配：先精确匹配，再忽略大小写/空白/下划线匹配。"""
    mapping: Dict[str, str] = {}
    used_cols = set()
    for ph in placeholders:
        if ph in columns and ph not in used_cols:
            mapping[ph] = ph
            used_cols.add(ph)
    norm_cols = {normalize_column_key(c): c for c in columns}
    for ph in placeholders:
        if ph in mapping:
            continue
        key = normalize_column_key(ph)
        if key in norm_cols:
            col = norm_cols[key]
            if col not in used_cols or ph == col:
                mapping[ph] = col
                used_cols.add(col)
    return mapping


# ---------------------------------------------------------------------------
# 填充器
# ---------------------------------------------------------------------------
def _placeholder_repl(context: Dict[str, Any]):
    def _fn(m: re.Match) -> str:
        name = placeholder_name(m.group(1))
        if name in context:
            return str(context[name])
        return m.group(0)
    return _fn


def fill_docx(template: "str | Path", out: "str | Path", context: Dict[str, Any]) -> str:
    """填充 Word 模板。优先 docxtpl（Jinja2），失败时退回保留 run 格式的安全替换。"""
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    docxtpl_cls = None
    try:
        from docxtpl import DocxTemplate  # type: ignore
        docxtpl_cls = DocxTemplate
    except Exception:
        docxtpl_cls = None
    if docxtpl_cls is not None:
        try:
            tpl = docxtpl_cls(str(template))
            tpl.render(context, autoescape=True)
            tpl.save(str(out))
            return "docxtpl"
        except Exception:
            # 模板里有非 Jinja 语法的 {{...}}（如以数字开头、含空格等），走安全替换
            pass
    from docx import Document

    doc = Document(str(template))
    repl = _placeholder_repl(context)
    for para in iter_docx_paragraphs(doc):
        replace_paragraph(para, PLACEHOLDER_RE, repl)
    doc.save(str(out))
    return "fallback"


_NUMERIC_TEXT = re.compile(r"^-?(0|[1-9]\d{0,13})(\.\d+)?$")


def fill_pptx(template: "str | Path", out: "str | Path", context: Dict[str, Any]) -> str:
    """填充 PPT 模板：保留 run 格式替换文本、表格与备注中的所有占位符。"""
    from pptx import Presentation

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(template))
    repl = _placeholder_repl(context)
    for para in iter_pptx_paragraphs(prs, include_notes=True):
        replace_paragraph(para, PLACEHOLDER_RE, repl)
    prs.save(str(out))
    return "pptx"


def fill_xlsx(template: "str | Path", out: "str | Path", context: Dict[str, Any]) -> str:
    """填充 Excel 模板：保留公式与样式，逐个单元格替换占位符。"""
    from openpyxl import load_workbook

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(str(template), data_only=False)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    v = cell.value
                    if not isinstance(v, str) or "{{" not in v:
                        continue
                    if v.startswith("="):
                        # 公式里的字符串字面量也可以带占位符
                        cell.value = PLACEHOLDER_RE.sub(_placeholder_repl(context), v)
                        continue
                    full = re.fullmatch(r"\s*\{\{\s*([^{}\n]+?)\s*\}\}\s*", v)
                    new_val: Any = None
                    if full:
                        name = placeholder_name(full.group(1))
                        raw = context.get(name)
                        if isinstance(raw, str) and _NUMERIC_TEXT.match(raw.strip()):
                            txt = raw.strip()
                            new_val = int(txt) if "." not in txt else float(txt)
                    if new_val is None:
                        new_val = PLACEHOLDER_RE.sub(_placeholder_repl(context), v)
                    cell.value = new_val
        wb.save(str(out))
    finally:
        wb.close()
    return "xlsx"


FILLERS = {".docx": fill_docx, ".pptx": fill_pptx, ".xlsx": fill_xlsx}


# ---------------------------------------------------------------------------
# 文件名规则
# ---------------------------------------------------------------------------
def render_filename(pattern: Optional[str], row: Dict[str, str], template_stem: str,
                    index: int, columns: Sequence[str], ext: str,
                    warnings: Optional[set] = None) -> str:
    """按文件名规则渲染输出文件名，支持 {{列名}} 与 {{序号}}。"""
    pat = (pattern or "").strip()
    if not pat:
        pat = f"{template_stem}_{{{{序号}}}}{ext}"
    if not pat.lower().endswith(ext.lower()):
        pat = pat + ext

    def _sub(m: re.Match) -> str:
        name = placeholder_name(m.group(1))
        if name in ("序号", "编号", "index", "Index", "no", "No"):
            return str(index + 1)
        if name in columns:
            return row.get(name, "")
        if warnings is not None:
            warnings.add(f"文件名规则中的占位符 {{{{{name}}}}} 不在数据列中，已留空")
        return ""

    rendered = PLACEHOLDER_RE.sub(_sub, pat)
    stem_part = rendered[: -len(ext)] if rendered.lower().endswith(ext.lower()) else rendered
    if not re.sub(r'[\\/:*?"<>|\x00-\x1f\x7f\s_\-.;]+', '', stem_part):
        return f"{template_stem}_{index + 1}{ext}"
    name = safe_filename(rendered, fallback=f"{template_stem}_{index + 1}{ext}")
    if not name.lower().endswith(ext.lower()):
        name = name + ext
    return name


# ---------------------------------------------------------------------------
# 批量生成
# ---------------------------------------------------------------------------
def batch_fill(template_path: "str | Path", data_path: "str | Path", out_dir: "str | Path",
               mapping: Optional[Dict[str, str]] = None,
               filename_pattern: Optional[str] = None,
               sheet: Optional[str] = None,
               limit: Optional[int] = None,
               strict: bool = False,
               max_rows: int = 5000) -> Dict[str, Any]:
    """根据数据源逐行填充模板，输出 N 份文档并打包 ZIP。"""
    template = Path(template_path)
    data = Path(data_path)
    if not template.exists():
        raise ValidationError(f"模板文件不存在：{template.name}", code="file_not_found")
    if not data.exists():
        raise ValidationError(f"数据文件不存在：{data.name}", code="file_not_found")
    ext = template.suffix.lower()
    if ext not in TEMPLATE_EXT:
        raise ValidationError(f"模板仅支持 .docx / .pptx / .xlsx：{template.name}", code="unsupported_file_type")
    if data.suffix.lower() not in DATA_EXT:
        raise ValidationError(f"数据源仅支持 .xlsx / .csv：{data.name}", code="unsupported_file_type")

    placeholders = scan_placeholders(template)
    if not placeholders:
        raise ValidationError("模板中未发现 {{占位符}}，请先在模板里写上 {{列名}} 形式的占位符",
                              code="no_placeholders")

    data_info = read_data_source(data, sheet)
    columns = data_info["columns"]
    rows = list(data_info["rows"])
    if not columns:
        raise ValidationError("数据源没有表头或内容为空", code="empty_data")
    if limit is not None:
        if not isinstance(limit, int) or limit < 1:
            raise ValidationError("生成数量上限 limit 必须是正整数", code="invalid_limit")
        rows = rows[:limit]
    if not rows:
        raise ValidationError("数据源中没有可用的数据行（请检查表头与内容）", code="empty_data")
    if len(rows) > max_rows:
        raise ValidationError(f"数据行数 {len(rows)} 超过单次上限 {max_rows} 行", code="too_many_rows")

    # 映射：自动 + 手工覆盖
    final_map = auto_map(placeholders, columns)
    warnings: set = set()
    if mapping:
        for ph, col in mapping.items():
            if ph not in placeholders:
                warnings.add(f"映射中的占位符 {{{{{ph}}}}} 不在模板中，已忽略")
                continue
            col = (col or "").strip()
            if not col:
                final_map.pop(ph, None)
                continue
            if col not in columns:
                raise ValidationError(
                    f"占位符 {{{{ {ph} }}}} 映射的列「{col}」不存在（可用列：{', '.join(columns)}）",
                    code="invalid_mapping",
                )
            final_map[ph] = col
    unmapped = [ph for ph in placeholders if ph not in final_map]
    if strict and unmapped:
        raise ValidationError(
            "以下占位符没有对应的数据列：" + "、".join(f"{{{{ {p} }}}}" for p in unmapped),
            code="unmapped_placeholders",
        )
    if unmapped:
        warnings.add("未匹配到数据列的占位符会原样保留：" + "、".join(f"{{{{ {p} }}}}" for p in unmapped))

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    stem = safe_stem(template.stem, "输出", 50)
    used_names: set = set()
    generated: List[Path] = []
    filler_used = ""
    stage = AtomicDir(parent=out)
    try:
        for i, row in enumerate(rows):
            context: Dict[str, Any] = {c: row.get(c, "") for c in columns}
            for ph in placeholders:
                col = final_map.get(ph)
                if col is not None:
                    context[ph] = row.get(col, "")
                else:
                    context[ph] = "{{" + ph + "}}"
            fname = unique_name(used_names, render_filename(
                filename_pattern, row, stem, i, columns, ext, warnings))
            used_names.add(fname)
            staged = stage.path(fname)
            filler_used = FILLERS[ext](template, staged, context)
            generated.append(staged)
        n = len(generated)
        zip_name = unique_name(used_names, f"{stem}_批量生成_{n}份.zip")
        zip_staged = zip_files(generated, stage.path(zip_name), [g.name for g in generated])
        stage.commit(out)
    except Exception:
        stage.abort()
        raise

    files = [p.name for p in generated]
    return {
        "template": template.name,
        "template_kind": ext.lstrip("."),
        "data_source": data.name,
        "sheet": data_info.get("sheet"),
        "total_rows": len(rows),
        "generated": len(rows),
        "files": files,
        "out_dir": str(out),
        "zip": str(out / zip_name),
        "zip_name": zip_name,
        "placeholders": placeholders,
        "mapping": final_map,
        "unmapped_placeholders": unmapped,
        "warnings": sorted(warnings),
        "filler": filler_used,
    }
