"""Word 日常工具箱：合并、批量查找替换、提取表格、提取图片。"""
from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from docx import Document
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from .excel_tools import (
    BODY_FONT,
    CELL_BORDER,
    HEADER_FILL,
    HEADER_FONT,
    _atomic_save_wb,
    _autofit,
    _sheet_title,
    _style_header,
)
from .textops import build_pattern, iter_docx_paragraphs, make_repl_fn, replace_paragraph
from .util import (
    AtomicBatch,
    AtomicDir,
    ValidationError,
    safe_stem,
    unique_name,
    zip_files,
)


def _validate_word_inputs(inputs: "Sequence[str | Path] | str | Path") -> List[Path]:
    if isinstance(inputs, (str, Path)):
        inputs = [inputs]
    paths = [Path(p) for p in inputs]
    if not paths:
        raise ValidationError("请至少选择一个 .docx 文件", code="no_inputs")
    for p in paths:
        if not p.exists():
            raise ValidationError(f"文件不存在：{p.name}", code="file_not_found")
        if p.suffix.lower() != ".docx":
            raise ValidationError(f"仅支持 .docx 文件：{p.name}", code="unsupported_file_type")
    return paths


# ---------------------------------------------------------------------------
# 合并
# ---------------------------------------------------------------------------
def _manual_merge(master, docs: List[Any], page_break: bool) -> List[str]:
    from docx.oxml.ns import qn
    from docx.enum.text import WD_BREAK

    warnings: List[str] = []
    for d in docs:
        if page_break:
            p = master.add_paragraph()
            p.add_run().add_break(WD_BREAK.PAGE)
        if len(d.inline_shapes) > 0:
            warnings.append("基础合并模式无法复制后文图片，建议安装 docxcompose")
        sect = master.element.body.sectPr
        for el in list(d.element.body):
            if el.tag == qn("w:sectPr"):
                continue
            if sect is not None:
                sect.addprevious(deepcopy(el))
            else:
                master.element.body.append(deepcopy(el))
    return warnings


def word_merge(inputs: "Sequence[str | Path] | str | Path", out_path: "str | Path",
               page_break: bool = True) -> Dict[str, Any]:
    """把多个 .docx 合并为一个文档（文档之间可选插入分页符）。"""
    paths = _validate_word_inputs(inputs)
    out = Path(out_path)
    if out.suffix.lower() != ".docx":
        out = out.with_suffix(".docx")
    out.parent.mkdir(parents=True, exist_ok=True)
    warnings: List[str] = []

    master = Document(str(paths[0]))
    docs = [Document(str(p)) for p in paths[1:]]
    method = "docxcompose"
    try:
        from docxcompose.composer import Composer  # type: ignore

        composer = Composer(master)
        for d in docs:
            if page_break:
                master.add_page_break()
            composer.append(d)
        tmp = out.with_name(f".{out.name}.oap_tmp.docx")
        composer.save(str(tmp))
        import os
        os.replace(tmp, out)
    except ImportError:
        method = "basic"
        warnings.extend(_manual_merge(master, docs, page_break))
        master.save(str(out))
    except Exception as exc:  # docxcompose 对个别复杂文档可能失败，退回基础合并
        method = "basic"
        warnings.append(f"docxcompose 合并失败，已退回基础合并：{exc}")
        master = Document(str(paths[0]))
        warnings.extend(_manual_merge(master, docs, page_break))
        master.save(str(out))

    if len(paths) > 1:
        warnings.append("页眉/页脚与页面设置以第一个文档为准（复杂主题/编号样式可能被合并或简化）")
    return {
        "out": str(out),
        "files": [p.name for p in paths],
        "merged": len(paths),
        "page_break": bool(page_break),
        "method": method,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# 批量查找替换
# ---------------------------------------------------------------------------
def _replace_doc(doc: Any, pattern, repl_fn, max_samples: int = 3) -> Tuple[int, List[Dict[str, str]]]:
    samples: List[Dict[str, str]] = []
    count = 0
    for para in iter_docx_paragraphs(doc):
        count += replace_paragraph(para, pattern, repl_fn, samples=samples, sample_limit=max_samples)
    return count, samples


def word_replace(inputs: "Sequence[str | Path] | str | Path", find: str, replace: str,
                 output_dir: Optional["str | Path"] = None,
                 regex: bool = False, ignore_case: bool = False,
                 dry_run: bool = False, in_place: bool = False,
                 max_samples: int = 3) -> Dict[str, Any]:
    """在多个 .docx 中批量查找替换（保留行内 run 格式，支持正则与预览差异）。"""
    paths = _validate_word_inputs(inputs)
    if in_place and output_dir:
        raise ValidationError("in_place 与 output_dir 不能同时指定", code="invalid_options")
    pattern = build_pattern(find, regex, ignore_case)
    repl_fn = make_repl_fn(replace, regex)
    results: List[Dict[str, Any]] = []
    total = 0

    if dry_run:
        for p in paths:
            doc = Document(str(p))
            count, samples = _replace_doc(doc, pattern, repl_fn, max_samples)
            total += count
            results.append({"file": p.name, "path": str(p), "replacements": count, "samples": samples})
        return {"total_replacements": total, "files": results, "dry_run": True,
                "in_place": False, "outputs": [], "output_dir": None, "find": find, "replace": replace}

    outputs: List[str] = []
    if in_place:
        batch = AtomicBatch()
        try:
            for p in paths:
                staged = batch.stage(p)
                doc = Document(str(staged))
                count, samples = _replace_doc(doc, pattern, repl_fn, max_samples)
                doc.save(str(staged))
                total += count
                results.append({"file": p.name, "path": str(p), "replacements": count, "samples": samples})
            batch.commit()
        except Exception:
            batch.abort()
            raise
        outputs = [str(p) for p in paths]
        out_dir_str = None
    else:
        out = Path(output_dir) if output_dir else (paths[0].parent / "word_replaced")
        out.mkdir(parents=True, exist_ok=True)
        stage = AtomicDir(parent=out)
        used: set = set()
        try:
            for p in paths:
                name = unique_name(used, p.name)
                used.add(name)
                staged = stage.path(name)
                doc = Document(str(p))
                count, samples = _replace_doc(doc, pattern, repl_fn, max_samples)
                doc.save(str(staged))
                total += count
                results.append({"file": p.name, "output_file": name, "replacements": count, "samples": samples})
                outputs.append(str(out / name))
            stage.commit(out)
        except Exception:
            stage.abort()
            raise
        out_dir_str = str(out)

    return {
        "total_replacements": total,
        "files": results,
        "dry_run": False,
        "in_place": bool(in_place),
        "outputs": outputs,
        "output_dir": out_dir_str,
        "find": find,
        "replace": replace,
    }


# ---------------------------------------------------------------------------
# 提取表格
# ---------------------------------------------------------------------------
def _walk_tables(tables: Sequence[Any], prefix: str = "") -> List[Tuple[str, Any]]:
    found: List[Tuple[str, Any]] = []
    for i, t in enumerate(tables, 1):
        label = f"{prefix}{i}"
        found.append((label, t))
        for row in t.rows:
            for cell in row.cells:
                if cell.tables:
                    found.extend(_walk_tables(cell.tables, prefix=f"{label}-"))
    return found


def word_extract_tables(inputs: "Sequence[str | Path] | str | Path",
                        out_path: "str | Path") -> Dict[str, Any]:
    """提取一个或多个 .docx 中的所有表格，写入多工作表 .xlsx（表格保留行列结构）。"""
    paths = _validate_word_inputs(inputs)
    out = Path(out_path)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")

    wb = Workbook()
    wb.remove(wb.active)
    used_titles: set = set()
    info: List[Dict[str, Any]] = []
    for p in paths:
        doc = Document(str(p))
        tables = _walk_tables(list(doc.tables))
        stem = safe_stem(p.stem, "文档", 16)
        for idx, (label, table) in enumerate(tables, 1):
            grid: List[List[str]] = []
            for row in table.rows:
                grid.append([cell.text.strip() for cell in row.cells])
            if not grid:
                continue
            ncols = max(len(r) for r in grid)
            title = _sheet_title(f"{stem}_表{label}", used_titles)
            ws = wb.create_sheet(title)
            for r_i, r in enumerate(grid, 1):
                for c_i in range(ncols):
                    v = r[c_i] if c_i < len(r) else ""
                    cell = ws.cell(row=r_i, column=c_i + 1, value=v)
                    cell.font = BODY_FONT
                    cell.border = CELL_BORDER
            _style_header(ws, 1, ncols)
            ws.freeze_panes = "A2"
            _autofit(ws, skip_rows=(1,), max_width=40)
            info.append({"file": p.name, "table": label, "sheet": title,
                         "rows": len(grid), "cols": ncols})

    if not info:
        ws = wb.create_sheet("说明")
        ws.cell(row=1, column=1, value="未在所选 Word 文档中发现表格。")
        ws.column_dimensions["A"].width = 50
    out = _atomic_save_wb(wb, out)
    return {"out": str(out), "count": len(info), "tables": info,
            "files": [p.name for p in paths]}


# ---------------------------------------------------------------------------
# 提取图片
# ---------------------------------------------------------------------------
def word_extract_images(input_path: "str | Path", out_zip: "str | Path") -> Dict[str, Any]:
    """提取 .docx 中所有内嵌图片（含页眉/页脚媒体），打包为 zip 并附 manifest.json。"""
    p = Path(input_path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p.name}", code="file_not_found")
    if p.suffix.lower() != ".docx":
        raise ValidationError(f"仅支持 .docx 文件：{p.name}", code="unsupported_file_type")
    doc = Document(str(p))
    zp = Path(out_zip)
    if zp.suffix.lower() != ".zip":
        zp = zp.with_suffix(".zip")
    zp.parent.mkdir(parents=True, exist_ok=True)

    stage = AtomicDir(parent=zp.parent)
    images: List[Dict[str, Any]] = []
    used: set = set()
    try:
        stem = safe_stem(p.stem, "文档", 30)
        n = 0
        for part in doc.part.package.iter_parts():
            ct = getattr(part, "content_type", "") or ""
            partname = str(part.partname)
            if not ct.startswith("image/"):
                continue
            # 只取正文/页眉页脚里真正嵌入的图片（/word/media/），排除 docProps 缩略图
            if not partname.startswith("/word/media/"):
                continue
            n += 1
            base = Path(partname).name
            name = unique_name(used, f"{stem}_图{n:02d}_{base}")
            used.add(name)
            blob = part.blob
            sp = stage.path(name)
            sp.write_bytes(blob)
            images.append({"name": name, "part": partname, "content_type": ct, "bytes": len(blob)})
        manifest = {"source": p.name, "count": len(images), "images": images}
        stage.path("manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        files = sorted([f for f in stage.root.iterdir() if f.is_file() and f.name != zp.name], key=lambda f: f.name)
        zip_staged = zip_files(files, stage.path(zp.name), [f.name for f in files])
        stage.commit(zp.parent)
    except Exception:
        stage.abort()
        raise
    return {"zip": str(zp), "count": len(images), "images": images, "file": p.name}
