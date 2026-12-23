"""PPT 日常工具箱：合并、批量查找替换、提取大纲（xlsx / md）。

关于合并保真度的说明（如实告知）：
- 支持复制：文本、形状、表格、图片（含组合形状内的图片）、纯色/图片背景、
  超链接、演讲者备注文本。
- 不支持复制：SmartArt（diagram）、图表（chart）、嵌入 OLE 对象、音视频 ——
  这些元素会被跳过并在结果 warnings 中列出。
- 母版 / 主题（Theme）沿用第一个演示文稿的设定，后续演示文稿的特殊字体与
  配色可能被统一成第一个文稿的主题。
"""
from __future__ import annotations

import io
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple

from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from pptx import Presentation
from pptx.oxml.ns import qn

from .excel_tools import (
    BODY_FONT,
    CELL_BORDER,
    _atomic_save_wb,
    _autofit,
    _sheet_title,
    _style_header,
)
from .textops import build_pattern, iter_pptx_paragraphs, make_repl_fn, replace_paragraph
from .util import (
    AtomicBatch,
    AtomicDir,
    ValidationError,
    display_width,
    unique_name,
)

R_ATTRS = (qn("r:embed"), qn("r:link"), qn("r:id"), qn("r:pict"))
_NS_DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
_NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def _validate_ppt_inputs(inputs: "Sequence[str | Path] | str | Path") -> List[Path]:
    if isinstance(inputs, (str, Path)):
        inputs = [inputs]
    paths = [Path(p) for p in inputs]
    if not paths:
        raise ValidationError("请至少选择一个 .pptx 文件", code="no_inputs")
    for p in paths:
        if not p.exists():
            raise ValidationError(f"文件不存在：{p.name}", code="file_not_found")
        if p.suffix.lower() != ".pptx":
            raise ValidationError(f"仅支持 .pptx 文件：{p.name}", code="unsupported_file_type")
    return paths


def _iter_all_shapes(shapes: Any) -> Iterator[Any]:
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type == 6 or hasattr(shape, "shapes"):
                yield from _iter_all_shapes(shape.shapes)
        except Exception:
            continue


# ---------------------------------------------------------------------------
# 合并（逐页复制 spTree 元素并重映射 rId）
# ---------------------------------------------------------------------------
def _unsupported_reason(el: Any) -> Optional[str]:
    xml = etree.tostring(el, encoding="unicode")
    if _NS_DIAGRAM in xml:
        return "SmartArt 图形"
    if _NS_CHART in xml:
        return "图表"
    if "<p:oleObj" in xml or "oleObject" in xml:
        return "嵌入 OLE 对象"
    if "<p:video" in xml or "<p:audio" in xml or "media/video" in xml or "media/audio" in xml:
        return "音视频"
    return None


def _remap_new_element(new_el: Any, src_slide: Any, dest_slide: Any, warnings: set) -> None:
    for node in new_el.iter():
        for attr in R_ATTRS:
            old = node.get(attr)
            if not old:
                continue
            rel = src_slide.part.rels.get(old)
            if rel is None:
                node.attrib.pop(attr, None)
                continue
            if rel.is_external:
                try:
                    new_id = dest_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    node.set(attr, new_id)
                except Exception:
                    node.attrib.pop(attr, None)
                continue
            part = rel.target_part
            ct = getattr(part, "content_type", "") or ""
            if ct.startswith("image/"):
                try:
                    _img_part, new_id = dest_slide.part.get_or_add_image_part(io.BytesIO(part.blob))
                    node.set(attr, new_id)
                except Exception as exc:  # noqa: BLE001
                    warnings.add(f"图片复制失败，已跳过（{exc}）")
                    node.attrib.pop(attr, None)
            else:
                warnings.add(f"跳过无法复制的嵌入对象（{ct or '未知类型'}）")
                node.attrib.pop(attr, None)


def _copy_slide(src_slide: Any, dest_prs: Any, blank_layout: Any, warnings: set) -> Any:
    dest_slide = dest_prs.slides.add_slide(blank_layout)
    # 清掉版式自动带入的占位符
    for shp in list(dest_slide.shapes):
        shp._element.getparent().remove(shp._element)

    src_cSld = src_slide._element.cSld
    dest_cSld = dest_slide._element.cSld
    src_bg = src_cSld.find(qn("p:bg"))
    if src_bg is not None:
        old_bg = dest_cSld.find(qn("p:bg"))
        if old_bg is not None:
            dest_cSld.remove(old_bg)
        dest_cSld.insert(0, deepcopy(src_bg))

    src_tree = src_slide.shapes._spTree
    dest_tree = dest_slide.shapes._spTree
    for el in list(src_tree):
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        reason = _unsupported_reason(el)
        if reason:
            warnings.add(f"已跳过无法复制的内容：{reason}")
            continue
        new_el = deepcopy(el)
        dest_tree.append(new_el)
        _remap_new_element(new_el, src_slide, dest_slide, warnings)

    # 演讲者备注（纯文本）
    try:
        if src_slide.has_notes_slide:
            notes_tf = src_slide.notes_slide.notes_text_frame
            notes_text = notes_tf.text if notes_tf is not None else ""
            if notes_text.strip():
                dest_slide.notes_slide.notes_text_frame.text = notes_text
    except Exception as exc:  # noqa: BLE001
        warnings.add(f"备注复制失败，已跳过（{exc}）")
    return dest_slide


def ppt_merge(inputs: "Sequence[str | Path] | str | Path", out_path: "str | Path") -> Dict[str, Any]:
    """把多个 .pptx 合并为一个演示文稿。"""
    paths = _validate_ppt_inputs(inputs)
    out = Path(out_path)
    if out.suffix.lower() != ".pptx":
        out = out.with_suffix(".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)

    dest = Presentation(str(paths[0]))
    layouts = list(dest.slide_layouts)
    blank = layouts[6] if len(layouts) > 6 else layouts[-1]
    warnings: set = set()
    per_file = []
    for p in paths[1:]:
        src = Presentation(str(p))
        for slide in src.slides:
            _copy_slide(slide, dest, blank, warnings)
        per_file.append({"file": p.name, "slides": len(src.slides)})

    tmp = out.with_name(f".{out.name}.oap_tmp.pptx")
    dest.save(str(tmp))
    import os
    os.replace(tmp, out)
    if len(paths) > 1:
        warnings.add("母版/主题沿用第一个演示文稿的设定，后续文稿的特殊字体与配色可能被统一")
    return {
        "out": str(out),
        "files": [p.name for p in paths],
        "merged": len(paths),
        "slides": len(dest.slides),
        "per_file": per_file,
        "warnings": sorted(warnings),
    }


# ---------------------------------------------------------------------------
# 批量查找替换
# ---------------------------------------------------------------------------
def _replace_ppt(prs: Any, pattern, repl_fn, max_samples: int = 3) -> Tuple[int, List[Dict[str, str]]]:
    samples: List[Dict[str, str]] = []
    count = 0
    for para in iter_pptx_paragraphs(prs, include_notes=True):
        count += replace_paragraph(para, pattern, repl_fn, samples=samples, sample_limit=max_samples)
    return count, samples


def ppt_replace(inputs: "Sequence[str | Path] | str | Path", find: str, replace: str,
                output_dir: Optional["str | Path"] = None,
                regex: bool = False, ignore_case: bool = False,
                dry_run: bool = False, in_place: bool = False,
                max_samples: int = 3) -> Dict[str, Any]:
    """在多个 .pptx 中批量查找替换（文本框、表格、备注；保留 run 格式）。"""
    paths = _validate_ppt_inputs(inputs)
    if in_place and output_dir:
        raise ValidationError("in_place 与 output_dir 不能同时指定", code="invalid_options")
    pattern = build_pattern(find, regex, ignore_case)
    repl_fn = make_repl_fn(replace, regex)
    results: List[Dict[str, Any]] = []
    total = 0

    if dry_run:
        for p in paths:
            prs = Presentation(str(p))
            count, samples = _replace_ppt(prs, pattern, repl_fn, max_samples)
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
                prs = Presentation(str(staged))
                count, samples = _replace_ppt(prs, pattern, repl_fn, max_samples)
                prs.save(str(staged))
                total += count
                results.append({"file": p.name, "path": str(p), "replacements": count, "samples": samples})
            batch.commit()
        except Exception:
            batch.abort()
            raise
        outputs = [str(p) for p in paths]
        out_dir_str = None
    else:
        out = Path(output_dir) if output_dir else (paths[0].parent / "ppt_replaced")
        out.mkdir(parents=True, exist_ok=True)
        stage = AtomicDir(parent=out)
        used: set = set()
        try:
            for p in paths:
                name = unique_name(used, p.name)
                used.add(name)
                staged = stage.path(name)
                prs = Presentation(str(p))
                count, samples = _replace_ppt(prs, pattern, repl_fn, max_samples)
                prs.save(str(staged))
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
# 提取大纲
# ---------------------------------------------------------------------------
def _collect_deck(path: Path) -> Dict[str, Any]:
    prs = Presentation(str(path))
    slides: List[Dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, 1):
        title_shape = slide.shapes.title
        title = ""
        if title_shape is not None:
            title = (title_shape.text or "").strip()
        title_el = title_shape._element if title_shape is not None else None
        text_entries: List[Tuple[str, float, float]] = []  # (文本, 最大字号 pt, 距顶英寸)
        tables: List[List[List[str]]] = []
        for shape in _iter_all_shapes(slide.shapes):
            try:
                if title_el is not None and shape._element is title_el:
                    continue
                if getattr(shape, "has_text_frame", False):
                    try:
                        top_in = float(shape.top) / 914400.0
                    except Exception:
                        top_in = 99.0
                    for para in shape.text_frame.paragraphs:
                        txt = (para.text or "").strip()
                        if txt:
                            sizes = []
                            for run in para.runs:
                                try:
                                    if run.font.size is not None:
                                        sizes.append(run.font.size.pt)
                                except Exception:
                                    pass
                            text_entries.append((txt, max(sizes) if sizes else 0.0, top_in))
                if getattr(shape, "has_table", False):
                    grid = [[c.text.strip() for c in row.cells] for row in shape.table.rows]
                    tables.append(grid)
            except Exception:
                continue
        notes = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        # 没有标题占位符时：按「字号大且靠上」评分选主标题（如文本框版式的模板/蓝图）
        if not title and text_entries:
            best_idx = max(range(len(text_entries)),
                           key=lambda i: (text_entries[i][1] - 8.0 * text_entries[i][2]))
            title = text_entries[best_idx][0]
            text_entries.pop(best_idx)
        body = [t for t, _s, _top in text_entries]
        slides.append({"index": idx, "title": title, "body": body, "tables": tables, "notes": notes})
    return {"file": path.name, "slides": slides}


def ppt_extract(inputs: "Sequence[str | Path] | str | Path",
                out_xlsx: Optional["str | Path"] = None,
                out_md: Optional["str | Path"] = None) -> Dict[str, Any]:
    """提取一个或多个 .pptx 的标题、正文、表格、备注，输出 .xlsx 与/或 .md 大纲。"""
    paths = _validate_ppt_inputs(inputs)
    if not out_xlsx and not out_md:
        raise ValidationError("请至少指定一个输出（out_xlsx 或 out_md）", code="missing_output")
    decks = [_collect_deck(p) for p in paths]
    slides_total = sum(len(d["slides"]) for d in decks)
    result: Dict[str, Any] = {"files": [p.name for p in paths], "slides_count": slides_total,
                              "decks": decks, "xlsx": None, "md": None}

    if out_xlsx:
        out = Path(out_xlsx)
        if out.suffix.lower() != ".xlsx":
            out = out.with_suffix(".xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "幻灯片清单"
        headers = ["文件", "页码", "标题", "正文", "表格数", "备注"]
        for c, h in enumerate(headers, 1):
            ws.cell(row=1, column=c, value=h)
        _style_header(ws, 1, len(headers))
        r = 2
        max_cols = 0
        table_records: List[Tuple[str, int, int, List[str]]] = []
        for d in decks:
            for s in d["slides"]:
                body_text = "\n".join(s["body"])
                ws.cell(row=r, column=1, value=d["file"]).font = BODY_FONT
                ws.cell(row=r, column=2, value=s["index"]).font = BODY_FONT
                ws.cell(row=r, column=3, value=s["title"]).font = BODY_FONT
                ws.cell(row=r, column=4, value=body_text).font = BODY_FONT
                ws.cell(row=r, column=5, value=len(s["tables"])).font = BODY_FONT
                ws.cell(row=r, column=6, value=s["notes"]).font = BODY_FONT
                for c in range(1, 7):
                    cell = ws.cell(row=r, column=c)
                    cell.border = CELL_BORDER
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                for t_i, grid in enumerate(s["tables"], 1):
                    for row_i, row_vals in enumerate(grid, 1):
                        table_records.append((d["file"], s["index"], t_i, row_vals))
                        max_cols = max(max_cols, len(row_vals))
                r += 1
        ws.freeze_panes = "A2"
        widths = {"A": 22, "B": 7, "C": 26, "D": 48, "E": 8, "F": 32}
        for col, w in widths.items():
            ws.column_dimensions[col].width = w

        ws2 = wb.create_sheet("表格明细")
        h2 = ["文件", "页码", "表格", "行号"] + [f"列{i}" for i in range(1, max_cols + 1)]
        for c, h in enumerate(h2, 1):
            ws2.cell(row=1, column=c, value=h)
        _style_header(ws2, 1, len(h2))
        for r_i, (fname, page, t_i, vals) in enumerate(table_records, 2):
            row_out = [fname, page, t_i, r_i - 1] + vals + [""] * (max_cols - len(vals))
            for c, v in enumerate(row_out, 1):
                cell = ws2.cell(row=r_i, column=c, value=v)
                cell.font = BODY_FONT
                cell.border = CELL_BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws2.freeze_panes = "A2"
        _autofit(ws2, skip_rows=(1,), max_width=36)
        if not table_records:
            ws2.cell(row=1, column=1)
        res_x = _atomic_save_wb(wb, out)
        result["xlsx"] = str(res_x)

    if out_md:
        out = Path(out_md)
        if out.suffix.lower() != ".md":
            out = out.with_suffix(".md")
        lines: List[str] = ["# 演示文稿大纲", ""]
        for d in decks:
            lines.append(f"## 文件：{d['file']}（{len(d['slides'])} 页）")
            lines.append("")
            for s in d["slides"]:
                title = s["title"] or "（无标题）"
                lines.append(f"### 第 {s['index']} 页 · {title}")
                for b in s["body"]:
                    lines.append(f"- {b}")
                for t_i, grid in enumerate(s["tables"], 1):
                    lines.append(f"- 表格 {t_i}（{len(grid)} 行 × {len(grid[0]) if grid else 0} 列）：")
                    if grid:
                        lines.append("")
                        lines.append("  | " + " | ".join(str(c) for c in grid[0]) + " |")
                        lines.append("  | " + " | ".join("---" for _ in grid[0]) + " |")
                        for row in grid[1:]:
                            lines.append("  | " + " | ".join(str(c) for c in row) + " |")
                        lines.append("")
                if s["notes"]:
                    lines.append(f"- 备注：{s['notes'].replace(chr(10), ' / ')}")
                lines.append("")
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text("\n".join(lines).strip() + "\n", encoding="utf-8")
        result["md"] = str(out)

    return result
