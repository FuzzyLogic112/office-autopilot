"""Word 提取内嵌图片与 PPT 提取大纲（移植自 office-autopilot v1.1.2，输出风格统一为冰雾浅色）。"""
from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pptx import Presentation

from office_autopilot.core.util import ValidationError, safe_stem, unique_name

_HEADER_FILL = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
_HEADER_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="1E3A5F")
_BODY_FONT = Font(name="Microsoft YaHei", size=10, color="1F2937")
_ALT_FILL = PatternFill(start_color="F5F7FA", end_color="F5F7FA", fill_type="solid")


def _autofit(ws, skip_rows: tuple[int, ...] = (), max_width: int = 40) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.row in skip_rows or cell.value is None:
                continue
            txt = str(cell.value)
            w = max(len(line) for line in txt.split("\n")) + 3 if txt else 0
            widths[cell.column] = max(widths.get(cell.column, 0), w)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(8, min(max_width, w))


def _style_header(ws, row: int, ncols: int) -> None:
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 24


def word_extract_images(input_path: str | Path, out_zip: str | Path) -> dict[str, Any]:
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

    images: list[dict[str, Any]] = []
    used: set[str] = set()
    stem = safe_stem(p.stem, "文档", 30)
    blobs: list[tuple[str, bytes]] = []
    n = 0
    for part in doc.part.package.iter_parts():
        ct = getattr(part, "content_type", "") or ""
        partname = str(part.partname)
        if not ct.startswith("image/"):
            continue
        if not partname.startswith("/word/media/"):
            continue
        n += 1
        base = Path(partname).name
        name = unique_name(used, f"{stem}_图{n:02d}_{base}")
        used.add(name)
        blob = part.blob
        blobs.append((name, blob))
        images.append({"name": name, "part": partname, "content_type": ct, "bytes": len(blob)})

    manifest = {"source": p.name, "count": len(images), "images": images}
    tmp = zp.with_name(f".{zp.name}.part")
    try:
        with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name, blob in blobs:
                zf.writestr(name, blob)
            zf.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
        import os

        os.replace(tmp, zp)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
    return {"zip": str(zp), "count": len(images), "images": images, "file": p.name}


def _iter_all_shapes(shapes: Any):
    for shape in shapes:
        yield shape
        try:
            if getattr(shape, "shape_type", None) == 6 or hasattr(shape, "shapes"):
                yield from _iter_all_shapes(shape.shapes)
        except Exception:
            continue


def _collect_deck(path: Path) -> dict[str, Any]:
    prs = Presentation(str(path))
    slides: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, 1):
        title_shape = slide.shapes.title
        title = ""
        if title_shape is not None:
            title = (title_shape.text or "").strip()
        title_el = title_shape._element if title_shape is not None else None
        text_entries: list[tuple[str, float, float]] = []
        tables: list[list[list[str]]] = []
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
        if not title and text_entries:
            best_idx = max(range(len(text_entries)), key=lambda i: (text_entries[i][1] - 8.0 * text_entries[i][2]))
            title = text_entries[best_idx][0]
            text_entries.pop(best_idx)
        body = [t for t, _s, _top in text_entries]
        slides.append({"index": idx, "title": title, "body": body, "tables": tables, "notes": notes})
    return {"file": path.name, "slides": slides}


def ppt_extract(
    inputs: list[str | Path] | str | Path,
    out_xlsx: str | Path | None = None,
    out_md: str | Path | None = None,
) -> dict[str, Any]:
    """提取一个或多个 .pptx 的标题、正文、表格、备注，输出 .xlsx 与/或 .md 大纲。"""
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
    if not out_xlsx and not out_md:
        raise ValidationError("请至少指定一个输出（xlsx 或 md）", code="missing_output")
    decks = [_collect_deck(p) for p in paths]
    slides_total = sum(len(d["slides"]) for d in decks)
    result: dict[str, Any] = {
        "files": [p.name for p in paths],
        "slides_count": slides_total,
        "decks": decks,
        "xlsx": None,
        "md": None,
    }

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
        table_records: list[tuple[str, int, int, list[str]]] = []
        for d in decks:
            for s in d["slides"]:
                body_text = "\n".join(s["body"])
                ws.cell(row=r, column=1, value=d["file"]).font = _BODY_FONT
                ws.cell(row=r, column=2, value=s["index"]).font = _BODY_FONT
                ws.cell(row=r, column=3, value=s["title"]).font = _BODY_FONT
                ws.cell(row=r, column=4, value=body_text).font = _BODY_FONT
                ws.cell(row=r, column=5, value=len(s["tables"])).font = _BODY_FONT
                ws.cell(row=r, column=6, value=s["notes"]).font = _BODY_FONT
                for c in range(1, 7):
                    cell = ws.cell(row=r, column=c)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                for t_i, grid in enumerate(s["tables"], 1):
                    for row_vals in grid:
                        table_records.append((d["file"], s["index"], t_i, row_vals))
                        max_cols = max(max_cols, len(row_vals))
                r += 1
        ws.freeze_panes = "A2"
        for col, w in {"A": 22, "B": 7, "C": 26, "D": 48, "E": 8, "F": 32}.items():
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
                cell.font = _BODY_FONT
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws2.freeze_panes = "A2"
        _autofit(ws2, skip_rows=(1,), max_width=36)
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(out))
        result["xlsx"] = str(out)

    if out_md:
        out = Path(out_md)
        if out.suffix.lower() != ".md":
            out = out.with_suffix(".md")
        lines: list[str] = ["# 演示文稿大纲", ""]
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
