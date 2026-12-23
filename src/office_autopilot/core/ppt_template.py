from __future__ import annotations

import copy
import io
import re
import time
from pathlib import Path
from typing import Any, Callable

import matplotlib
import openpyxl
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from office_autopilot.core.converter import (
    convert_to_pdf_via_libreoffice,
    detect_libreoffice,
    render_pdf_to_pngs,
)
from office_autopilot.core.excel_ops import (
    _is_empty,
    _read_sheet_table,
    _read_sheet_table_with_rows,
    _try_parse_numeric,
    get_tabular_sheet_names,
)
from office_autopilot.core.fonts import configure_matplotlib_cjk
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import (
    FileResult,
    PptTargetInventory,
    PreflightResult,
    RunReport,
    WarningItem,
    utc_now_iso,
)
from office_autopilot.models.template import ChartBinding, PptRenderParams, TableBinding

matplotlib.use("Agg")

_PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_IMG_TAG_RE = re.compile(r"^\{\{\s*img\s*:\s*([^{}]+?)\s*\}\}$")
_CHART_TAG_RE = re.compile(r"^\{\{\s*chart\s*:\s*([^{}]+?)\s*\}\}$")

_CHART_COLORS = ("#1E3A5F", "#3B82F6", "#0D9488", "#D97706", "#64748B", "#DC2626")
_SUMMARY_ROW_LABELS = frozenset({"总计", "合计", "total", "grand total"})


def replace_runs_preserve_style(
    runs: list[Any],
    replacements: list[tuple[re.Pattern[str], Callable[[re.Match[str]], str]]],
) -> int:
    """Replace regex matches across split XML runs while preserving the starting run's style."""
    if not runs:
        return 0

    total_hits = 0
    for pattern, repl_fn in replacements:
        spans: list[tuple[int, int, int]] = []
        cursor = 0
        parts: list[str] = []
        for idx, run in enumerate(runs):
            txt = run.text or ""
            spans.append((idx, cursor, cursor + len(txt)))
            parts.append(txt)
            cursor += len(txt)

        full_text = "".join(parts)
        if not full_text:
            continue

        matches = list(pattern.finditer(full_text))
        if not matches:
            continue

        # Apply from right to left so run-internal character offsets never shift earlier matches
        for m in reversed(matches):
            m_start, m_end = m.start(), m.end()
            new_str = repl_fn(m)
            if new_str == m.group(0):
                continue

            overlapping = [
                (r_idx, r_s, r_e)
                for (r_idx, r_s, r_e) in spans
                if r_e > m_start and r_s < m_end
            ]
            if not overlapping:
                continue
            total_hits += 1

            first_idx, first_s, first_e = overlapping[0]
            first_text = runs[first_idx].text or ""
            local_start = max(0, m_start - first_s)
            local_end = min(len(first_text), m_end - first_s)
            runs[first_idx].text = first_text[:local_start] + new_str + first_text[local_end:]

            for r_idx, r_s, r_e in overlapping[1:]:
                t = runs[r_idx].text or ""
                ls = max(0, m_start - r_s)
                le = min(len(t), m_end - r_s)
                runs[r_idx].text = t[:ls] + t[le:]

    return total_hits


def _iter_all_shapes(shapes: Any):
    for shape in list(shapes):
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_all_shapes(shape.shapes)


def _iter_slide_paragraphs(slide: Any):
    for shape in _iter_all_shapes(slide.shapes):
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                yield p
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        yield p
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        for p in slide.notes_slide.notes_text_frame.paragraphs:
            yield p


def _format_scalar(val: Any, empty_fallback: str) -> str:
    if _is_empty(val):
        return empty_fallback
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def _replace_text_placeholders_on_slide(slide: Any, context: dict[str, Any], empty_fallback: str) -> int:
    def _lookup(m: re.Match[str]) -> str:
        key = m.group(1).strip()
        if key.startswith("img:") or key.startswith("chart:"):
            return m.group(0)
        if key in context:
            return _format_scalar(context[key], empty_fallback)
        return m.group(0)

    hits = 0
    for p in _iter_slide_paragraphs(slide):
        if p.runs:
            hits += replace_runs_preserve_style(list(p.runs), [(_PLACEHOLDER_RE, _lookup)])
        elif p.text and "{{" in p.text:
            new_t = _PLACEHOLDER_RE.sub(_lookup, p.text)
            if new_t != p.text:
                p.text = new_t
                hits += 1
    return hits


def _replace_shape_with_fitted_image(slide: Any, shape: Any, img_path: Path) -> None:
    with Image.open(img_path) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return
    box_w, box_h = int(shape.width), int(shape.height)
    scale = min(box_w / iw, box_h / ih)
    w = max(1, int(iw * scale))
    h = max(1, int(ih * scale))
    left = int(shape.left) + (box_w - w) // 2
    top = int(shape.top) + (box_h - h) // 2
    slide.shapes.add_picture(str(img_path), left, top, width=w, height=h)
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _process_img_placeholders_on_slide(
    slide: Any,
    context: dict[str, Any],
    sandbox: RunSandbox,
    warnings: list[WarningItem],
    *,
    assets_dir: Path | None,
    allow_local_image_paths: bool,
    row_label: str,
) -> None:
    for shape in list(slide.shapes):
        tag_text = ""
        if shape.has_text_frame:
            tag_text = shape.text_frame.text.strip()
        if not tag_text:
            tag_text = (shape.name or "").strip()
        m = _IMG_TAG_RE.match(tag_text)
        if not m:
            continue
        field_name = m.group(1).strip()
        raw_val = context.get(field_name)
        if _is_empty(raw_val):
            if shape.has_text_frame:
                shape.text_frame.text = ""
            continue
        resolved = sandbox.resolve_asset_image(
            str(raw_val),
            assets_dir=assets_dir,
            allow_local_image_paths=allow_local_image_paths,
        )
        if resolved is None:
            warnings.append(
                WarningItem(
                    code="IMAGE_NOT_FOUND_OR_BLOCKED",
                    message=f"{row_label} 图片占位符「{field_name}」值「{raw_val}」未找到或被安全拦截",
                )
            )
            if shape.has_text_frame:
                shape.text_frame.text = ""
            continue
        _replace_shape_with_fitted_image(slide, shape, resolved)


_NS_DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
_NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def _unsupported_reason(el: Any) -> str | None:
    """Detect slide XML elements that cannot be safely copied across presentation packages."""
    try:
        from lxml import etree

        xml = etree.tostring(el, encoding="unicode")
    except Exception:
        return None
    if _NS_DIAGRAM in xml or "diagram" in xml and "dgm:" in xml:
        return "SmartArt 图形"
    if _NS_CHART in xml or "<c:chart" in xml:
        return "图表（PowerPoint 原生图表）"
    if "<p:oleObj" in xml or "oleObject" in xml:
        return "嵌入 OLE 对象"
    if "<p:video" in xml or "<p:audio" in xml or "media/video" in xml or "media/audio" in xml:
        return "音视频"
    return None


def clone_slide_shapes(src_slide: Any, dst_slide: Any, warnings: list[str] | None = None) -> list[str]:
    """Copy shapes and relationships from src_slide into dst_slide safely.

    Returns a list of human-readable warning strings for anything that could not be
    copied. Cross-package merges never leave dangling r:embed / r:id references:
    unknown or foreign relationship ids are stripped and reported instead of
    producing a corrupt .pptx that PowerPoint asks to repair.
    """
    warns = warnings if warnings is not None else []

    # Remove default empty layout placeholders from dst_slide to avoid ghosts
    for ph in list(dst_slide.shapes):
        el = ph._element
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)

    same_package = False
    try:
        same_package = src_slide.part.package is dst_slide.part.package
    except Exception:
        same_package = False

    def _resolve_attr(attr_name: str, old_val: str, node: Any) -> None:
        rel = src_slide.part.rels.get(old_val)
        if rel is None:
            node.attrib.pop(attr_name, None)
            return
        if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
            node.attrib.pop(attr_name, None)
            return
        if rel.is_external:
            try:
                node.attrib[attr_name] = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            except Exception:
                node.attrib.pop(attr_name, None)
            return
        try:
            part = rel.target_part
        except Exception:
            node.attrib.pop(attr_name, None)
            return
        ct = getattr(part, "content_type", "") or ""
        if ct.startswith("image/") or "image" in rel.reltype:
            try:
                _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(part.blob))
                node.attrib[attr_name] = new_rid
            except Exception as exc:  # noqa: BLE001
                msg = f"图片复制失败，已跳过（{exc}）"
                if msg not in warns:
                    warns.append(msg)
                node.attrib.pop(attr_name, None)
            return
        if same_package:
            try:
                node.attrib[attr_name] = dst_slide.part.relate_to(part, rel.reltype)
                return
            except Exception:
                pass
        msg = f"已跳过无法跨演示文稿复制的内容（{ct or rel.reltype.rsplit('/', 1)[-1] or '未知类型'}）"
        if msg not in warns:
            warns.append(msg)
        node.attrib.pop(attr_name, None)

    # Preserve slide background fill / color / background image (<p:bg> under <p:cSld>)
    bg_tag = qn("p:bg")
    src_bg = src_slide._element.cSld.find(bg_tag)
    if src_bg is not None:
        dst_csld = dst_slide._element.cSld
        existing_bg = dst_csld.find(bg_tag)
        if existing_bg is not None:
            dst_csld.remove(existing_bg)
        new_bg = copy.deepcopy(src_bg)
        for node in new_bg.iter():
            for attr_name in list(node.attrib.keys()):
                if attr_name.endswith("}embed") or attr_name.endswith("}link") or attr_name.endswith("}id"):
                    _resolve_attr(attr_name, node.attrib[attr_name], node)
        dst_csld.insert(0, new_bg)

    skip_tags = {qn("p:nvGrpSpPr"), qn("p:grpSpPr")}
    for child in list(src_slide.shapes._spTree):
        if child.tag in skip_tags:
            continue
        if not same_package:
            reason = _unsupported_reason(child)
            if reason:
                msg = f"已跳过无法复制的内容：{reason}"
                if msg not in warns:
                    warns.append(msg)
                continue
        new_el = copy.deepcopy(child)
        # Remap r:embed / r:link / r:id attributes inside cloned XML; strip dangling ids.
        for node in new_el.iter():
            for attr_name in list(node.attrib.keys()):
                if attr_name.endswith("}embed") or attr_name.endswith("}link") or attr_name.endswith("}id"):
                    old_val = node.attrib[attr_name]
                    _resolve_attr(attr_name, old_val, node)
        dst_slide.shapes._spTree.append(new_el)

    # Copy speaker notes text (placeholders in notes are processed later like other text)
    try:
        if src_slide.has_notes_slide and src_slide.notes_slide.notes_text_frame is not None:
            notes_text = src_slide.notes_slide.notes_text_frame.text or ""
            if notes_text.strip():
                dst_slide.notes_slide.notes_text_frame.text = notes_text
    except Exception as exc:  # noqa: BLE001
        msg = f"备注复制失败，已跳过（{exc}）"
        if msg not in warns:
            warns.append(msg)

    return warns


def inspect_ppt_template(
    template_path: Path,
    excel_path: Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 1,
    column_mapping: dict[str, str] | None = None,
    filename_pattern: str = "{_row_index}",
) -> PreflightResult:
    template_path, excel_path = Path(template_path), Path(excel_path)
    mapping = column_mapping or {}
    prs = Presentation(str(template_path))

    text_vars: set[str] = set()
    img_placeholders: list[str] = []
    chart_placeholders: list[str] = []
    native_tables: list[dict[str, Any]] = []
    native_charts: list[dict[str, Any]] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        tbl_idx = 0
        ch_idx = 0
        for shape in _iter_all_shapes(slide.shapes):
            shape_name = (shape.name or "").strip()
            name_im = _IMG_TAG_RE.match(shape_name)
            name_ch = _CHART_TAG_RE.match(shape_name)
            if name_im and name_im.group(1).strip() not in img_placeholders:
                img_placeholders.append(name_im.group(1).strip())
            if name_ch and name_ch.group(1).strip() not in chart_placeholders:
                chart_placeholders.append(name_ch.group(1).strip())

            if shape.has_text_frame:
                raw_t = shape.text_frame.text.strip()
                im_m = _IMG_TAG_RE.match(raw_t)
                ch_m = _CHART_TAG_RE.match(raw_t)
                if im_m:
                    if im_m.group(1).strip() not in img_placeholders:
                        img_placeholders.append(im_m.group(1).strip())
                elif ch_m:
                    if ch_m.group(1).strip() not in chart_placeholders:
                        chart_placeholders.append(ch_m.group(1).strip())
                else:
                    for m in _PLACEHOLDER_RE.finditer(shape.text_frame.text):
                        key = m.group(1).strip()
                        if key.startswith("img:"):
                            name = key[4:].strip()
                            if name not in img_placeholders:
                                img_placeholders.append(name)
                        elif key.startswith("chart:"):
                            name = key[6:].strip()
                            if name not in chart_placeholders:
                                chart_placeholders.append(name)
                        else:
                            text_vars.add(key)
            if shape.has_table:
                native_tables.append(
                    {
                        "slide_index": s_idx,
                        "shape_index": tbl_idx,
                        "shape_name": shape.name,
                        "rows": len(shape.table.rows),
                        "cols": len(shape.table.columns),
                    }
                )
                tbl_idx += 1
                for row in shape.table.rows:
                    for cell in row.cells:
                        for m in _PLACEHOLDER_RE.finditer(cell.text):
                            key = m.group(1).strip()
                            if not key.startswith(("img:", "chart:")):
                                text_vars.add(key)
            if shape.has_chart:
                native_charts.append(
                    {
                        "slide_index": s_idx,
                        "shape_index": ch_idx,
                        "shape_name": shape.name,
                        "chart_type": str(shape.chart.chart_type),
                    }
                )
                ch_idx += 1
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            for m in _PLACEHOLDER_RE.finditer(slide.notes_slide.notes_text_frame.text):
                key = m.group(1).strip()
                if not key.startswith(("img:", "chart:")):
                    text_vars.add(key)

    sheet_names = get_tabular_sheet_names(excel_path)

    selected, headers, indexed_rows, _ = _read_sheet_table_with_rows(
        excel_path, sheet_name=sheet_name, header_row=header_row
    )
    rows = [r for _, r in indexed_rows]
    header_set = set(headers)

    sorted_vars = sorted(text_vars)
    matched: list[str] = []
    missing: list[str] = []
    suggested: dict[str, str] = {}
    for var in sorted_vars:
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
        ctx = {k: ("" if v is None else str(v)) for k, v in row_dict.items()}
        for t_var, col in suggested.items():
            if col in ctx:
                ctx[t_var] = ctx[col]
        ctx["_row_index"] = str(idx)

        raw = RunSandbox.safe_format_template(filename_pattern, ctx).strip(" _-") or f"slide_{idx}"
        if not raw.lower().endswith(".pptx"):
            raw = f"{raw}.pptx"
        preview_names.append(RunSandbox.sanitize_filename(raw))

    return PreflightResult(
        template_type="pptx",
        sheet_names=sheet_names,
        selected_sheet=selected,
        excel_columns=headers,
        sample_rows=sample_rows,
        template_vars=sorted_vars,
        matched_vars=matched,
        missing_vars=missing,
        suggested_mapping=suggested,
        empty_cell_warnings=empty_warnings,
        total_rows=len(rows),
        estimated_outputs=len(rows),
        preview_filenames=preview_names,
        ppt_targets=PptTargetInventory(
            img_placeholders=img_placeholders,
            chart_placeholders=chart_placeholders,
            native_tables=native_tables,
            native_charts=native_charts,
        ),
    )


def _set_cell_text_preserve_style(cell: Any, text: str) -> None:
    tf = cell.text_frame
    if tf.paragraphs and tf.paragraphs[0].runs:
        tf.paragraphs[0].runs[0].text = text
        for extra_r in tf.paragraphs[0].runs[1:]:
            extra_r.text = ""
        for extra_p in tf.paragraphs[1:]:
            for r in extra_p.runs:
                r.text = ""
    else:
        cell.text = text


def _apply_table_binding(
    prs: Presentation,
    excel_path: Path,
    binding: TableBinding,
    default_sheet: str | None,
    header_row: int,
    empty_fallback: str,
    warnings: list[WarningItem],
) -> None:
    if binding.slide_index > len(prs.slides):
        warnings.append(WarningItem(code="TABLE_BINDING_SKIPPED", message=f"表格绑定指向不存在的第 {binding.slide_index} 页"))
        return
    slide = prs.slides[binding.slide_index - 1]
    table_shapes = [sh for sh in _iter_all_shapes(slide.shapes) if sh.has_table]
    target_shape = None
    if isinstance(binding.shape_name_or_index, int):
        if 0 <= binding.shape_name_or_index < len(table_shapes):
            target_shape = table_shapes[binding.shape_name_or_index]
    else:
        for sh in table_shapes:
            if sh.name == binding.shape_name_or_index:
                target_shape = sh
                break
    if target_shape is None:
        warnings.append(
            WarningItem(
                code="TABLE_BINDING_NOT_FOUND",
                message=f"第 {binding.slide_index} 页未找到表格目标「{binding.shape_name_or_index}」",
            )
        )
        return

    _, headers, rows, _ = _read_sheet_table(
        excel_path, sheet_name=binding.sheet_name or default_sheet, header_row=header_row
    )
    data_rows = rows[: binding.max_rows] if binding.max_rows else rows
    if binding.include_header:
        write_rows = [headers] + data_rows
        start_row = 0
    else:
        write_rows = data_rows
        start_row = 1

    tbl = target_shape.table
    needed_rows = start_row + len(write_rows)
    while len(tbl.rows) < needed_rows:
        new_tr = copy.deepcopy(tbl._tbl.tr_lst[-1])
        tbl._tbl.append(new_tr)

    col_limit = len(tbl.columns)
    for offset, r_vals in enumerate(write_rows):
        r_idx = start_row + offset
        for c_idx in range(col_limit):
            val = r_vals[c_idx] if c_idx < len(r_vals) else ""
            _set_cell_text_preserve_style(tbl.cell(r_idx, c_idx), _format_scalar(val, empty_fallback))

    # Clear stale rows if template had more pre-existing rows than new data
    for r_idx in range(needed_rows, len(tbl.rows)):
        for c_idx in range(col_limit):
            _set_cell_text_preserve_style(tbl.cell(r_idx, c_idx), "")


def _render_matplotlib_chart(
    categories: list[str],
    series_map: dict[str, list[float]],
    chart_type: str,
    title: str,
    out_png: Path,
) -> Path:
    """Thread-safe OO Figure/FigureCanvasAgg rendering (no global pyplot state)."""
    configure_matplotlib_cjk()
    fig = Figure(figsize=(7.2, 4.2), dpi=300, facecolor="white")
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    ax.set_facecolor("white")

    if chart_type == "pie":
        first_series = next(iter(series_map.values()), [])
        vals = [max(0.0, v) for v in first_series]
        if sum(vals) > 0:
            ax.pie(
                vals,
                labels=categories,
                autopct="%1.1f%%",
                colors=list(_CHART_COLORS[: max(1, len(categories))]),
                startangle=90,
            )
            ax.axis("equal")
    elif chart_type == "line":
        x = list(range(len(categories)))
        for idx, (s_name, vals) in enumerate(series_map.items()):
            color = _CHART_COLORS[idx % len(_CHART_COLORS)]
            ax.plot(x, vals, marker="o", linewidth=2.2, label=s_name, color=color)
        ax.set_xticks(x)
        ax.set_xticklabels(categories, rotation=15 if len(categories) > 5 else 0)
        ax.grid(axis="y", linestyle="--", alpha=0.35)
        if len(series_map) > 1:
            ax.legend(frameon=False)
    else:
        n_series = max(1, len(series_map))
        x = list(range(len(categories)))
        width = 0.72 / n_series
        for idx, (s_name, vals) in enumerate(series_map.items()):
            color = _CHART_COLORS[idx % len(_CHART_COLORS)]
            offset = (idx - (n_series - 1) / 2.0) * width
            bars = ax.bar([xi + offset for xi in x], vals, width=width * 0.92, label=s_name, color=color)
            for bar in bars:
                h = bar.get_height()
                ax.annotate(
                    f"{int(h) if float(h).is_integer() else round(h, 1)}",
                    xy=(bar.get_x() + bar.get_width() / 2, h),
                    xytext=(0, 3),
                    textcoords="offset points",
                    ha="center",
                    va="bottom",
                    fontsize=8,
                    color="#1F2937",
                )
        ax.set_xticks(x)
        ax.set_xticklabels(categories, rotation=15 if len(categories) > 5 else 0)
        ax.grid(axis="y", linestyle="--", alpha=0.35)
        if n_series > 1:
            ax.legend(frameon=False)

    if title:
        ax.set_title(title, fontsize=13, fontweight="bold", color="#1E3A5F", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(str(out_png), dpi=300, facecolor="white")
    return out_png


def _apply_chart_binding(
    prs: Presentation,
    excel_path: Path,
    binding: ChartBinding,
    default_sheet: str | None,
    header_row: int,
    sandbox: RunSandbox,
    warnings: list[WarningItem],
) -> None:
    _, headers, rows, _ = _read_sheet_table(
        excel_path, sheet_name=binding.sheet_name or default_sheet, header_row=header_row
    )
    if binding.category_column not in headers:
        warnings.append(
            WarningItem(code="CHART_COLUMN_MISSING", message=f"图表分类列「{binding.category_column}」不存在")
        )
        return
    cat_idx = headers.index(binding.category_column)

    # Filter out trailing summary row ("总计"/"合计") so charts stay accurate
    chart_rows = [
        r for r in rows if not _is_empty(r[cat_idx]) and str(r[cat_idx]).strip().lower() not in _SUMMARY_ROW_LABELS
    ]
    categories = [str(r[cat_idx]).strip() for r in chart_rows]
    series_map: dict[str, list[float]] = {}
    for scol in binding.series_columns:
        if scol not in headers:
            warnings.append(WarningItem(code="CHART_COLUMN_MISSING", message=f"图表数值列「{scol}」不存在"))
            continue
        si = headers.index(scol)
        vals: list[float] = []
        for r in chart_rows:
            ok, num = _try_parse_numeric(r[si])
            vals.append(float(num) if (ok and num is not None) else 0.0)
        series_map[scol] = vals

    if not categories or not series_map:
        warnings.append(WarningItem(code="CHART_EMPTY_DATA", message="图表绑定未提取到有效分类或数值数据"))
        return

    if binding.target_type == "native_chart":
        s_idx = binding.slide_index or 1
        if s_idx > len(prs.slides):
            warnings.append(WarningItem(code="CHART_NOT_FOUND", message=f"图表绑定指向不存在的第 {s_idx} 页"))
            return
        slide = prs.slides[s_idx - 1]
        chart_shapes = [sh for sh in _iter_all_shapes(slide.shapes) if sh.has_chart]
        target = None
        selector = binding.shape_name_or_index if binding.shape_name_or_index is not None else 0
        if isinstance(selector, int):
            if 0 <= selector < len(chart_shapes):
                target = chart_shapes[selector]
        else:
            for sh in chart_shapes:
                if sh.name == selector:
                    target = sh
                    break
        if target is None:
            warnings.append(WarningItem(code="CHART_NOT_FOUND", message=f"第 {s_idx} 页未找到原生图表「{selector}」"))
            return
        cdata = CategoryChartData()
        cdata.categories = categories
        for s_name, vals in series_map.items():
            cdata.add_series(s_name, vals)
        target.chart.replace_data(cdata)
    else:
        placeholder = (binding.placeholder_name or "").strip()
        if not placeholder:
            warnings.append(WarningItem(code="CHART_PLACEHOLDER_EMPTY", message="placeholder_chart 缺少 placeholder_name"))
            return
        found = False
        for slide in prs.slides:
            for shape in list(slide.shapes):
                txt = shape.text_frame.text.strip() if shape.has_text_frame else ""
                m = _CHART_TAG_RE.match(txt) or _CHART_TAG_RE.match((shape.name or "").strip())
                if m and m.group(1).strip() == placeholder:
                    png_path = sandbox.temp_dir / f"chart_{RunSandbox.sanitize_filename(placeholder)}.png"
                    _render_matplotlib_chart(categories, series_map, binding.chart_type, binding.title, png_path)
                    _replace_shape_with_fitted_image(slide, shape, png_path)
                    found = True
                    break
            if found:
                break
        if not found:
            warnings.append(
                WarningItem(code="CHART_PLACEHOLDER_NOT_FOUND", message=f"未找到图表占位框 {{{{chart:{placeholder}}}}}")
            )


def _build_dashboard_scalars(
    excel_path: Path,
    sheet_name: str | None,
    header_row: int,
    extra_context: dict[str, Any],
) -> dict[str, Any]:
    scalars: dict[str, Any] = {}
    _, headers, rows, _ = _read_sheet_table(excel_path, sheet_name=sheet_name, header_row=header_row)

    # Separate optional trailing summary row from normal rows for auto-aggregation
    summary_row: list[Any] | None = None
    data_rows: list[list[Any]] = []
    for r in rows:
        first_val = str(r[0]).strip().lower() if r and not _is_empty(r[0]) else ""
        if first_val in _SUMMARY_ROW_LABELS:
            summary_row = r
        else:
            data_rows.append(r)

    scalars["总行数"] = len(data_rows)
    for c_idx, col in enumerate(headers):
        nums: list[float] = []
        for r in data_rows:
            ok, n = _try_parse_numeric(r[c_idx])
            if ok and n is not None:
                nums.append(float(n))
        if nums:
            total = sum(nums)
            avg = total / len(nums)
            scalars[f"{col}_合计"] = int(total) if total.is_integer() else round(total, 2)
            scalars[f"{col}_均值"] = round(avg, 2)
            scalars[f"{col}_最大"] = int(max(nums)) if max(nums).is_integer() else round(max(nums), 2)
            scalars[f"{col}_最小"] = int(min(nums)) if min(nums).is_integer() else round(min(nums), 2)

    if summary_row is not None:
        for col, val in zip(headers, summary_row):
            if not _is_empty(val):
                scalars[col] = val
    elif len(data_rows) == 1:
        for col, val in zip(headers, data_rows[0]):
            if not _is_empty(val):
                scalars[col] = val

    # Priority 2: KPI / 指标 / summary two-column sheet (for multi-sheet Excel workbooks)
    sheet_names = get_tabular_sheet_names(excel_path)
    for cand in ("KPI", "kpi", "指标", "summary", "Summary"):
        if cand in sheet_names:
            _, _, kv_rows, _ = _read_sheet_table(excel_path, sheet_name=cand, header_row=1)
            for r in kv_rows:
                if len(r) >= 2 and not _is_empty(r[0]):
                    scalars[str(r[0]).strip()] = r[1]
            break

    # Priority 1 (highest): extra_context
    scalars.update(extra_context)
    return scalars


def render_ppt_batch(
    template_path: Path,
    excel_path: Path,
    params: PptRenderParams,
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
            action="template.render_ppt",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"读取数据源 Excel 失败：{exc}",
        )
        sandbox.save_report(report)
        return report

    def _row_ctx(rec: dict[str, Any], idx: int) -> dict[str, Any]:
        ctx = dict(rec)
        for tpl_var, src_col in params.column_mapping.items():
            if src_col in rec:
                ctx[tpl_var] = rec[src_col]
        ctx.update(params.extra_context)
        ctx["_row_index"] = idx
        return ctx

    produced_decks: list[Path] = []

    if params.mode == "per_row_files":
        if not rows:
            report = RunReport(
                run_id=sandbox.run_id,
                action="template.render_ppt",
                status="failed",
                finished_at=utc_now_iso(),
                duration_ms=int((time.perf_counter() - t0) * 1000),
                params=params.model_dump(),
                error="数据源 Excel 不含数据行",
            )
            sandbox.save_report(report)
            return report

        for idx, r in enumerate(rows, start=1):
            try:
                rec = dict(zip(headers, r))
                ctx = _row_ctx(rec, idx)
                prs = Presentation(str(template_path))
                for slide in prs.slides:
                    _replace_text_placeholders_on_slide(slide, ctx, params.empty_value_fallback)
                    _process_img_placeholders_on_slide(
                        slide,
                        ctx,
                        sandbox,
                        warnings,
                        assets_dir=assets_dir,
                        allow_local_image_paths=allow_local_image_paths,
                        row_label=f"第 {idx} 行",
                    )

                safe_ctx = {k: _format_scalar(v, "") for k, v in ctx.items()}
                raw_name = RunSandbox.safe_format_template(params.filename_pattern, safe_ctx).strip(" _-") or f"deck_{idx}"
                if not raw_name.lower().endswith(".pptx"):
                    raw_name = f"{raw_name}.pptx"
                out_path = sandbox.unique_output_path(raw_name)
                prs.save(str(out_path))
                produced_decks.append(out_path)
                outputs.append(out_path)
                file_results.append(FileResult(input_name=f"row_{idx}", status="success", output_path=str(out_path)))
            except Exception as exc:
                file_results.append(FileResult(input_name=f"row_{idx}", status="failed", error=str(exc)))
                warnings.append(WarningItem(code="PPT_ROW_FAILED", message=f"第 {idx} 行生成 PPT 失败：{exc}", row=idx))

    elif params.mode == "per_row_slides":
        if not rows:
            report = RunReport(
                run_id=sandbox.run_id,
                action="template.render_ppt",
                status="failed",
                finished_at=utc_now_iso(),
                duration_ms=int((time.perf_counter() - t0) * 1000),
                params=params.model_dump(),
                error="数据源 Excel 不含数据行",
            )
            sandbox.save_report(report)
            return report

        try:
            prs = Presentation(str(template_path))
            if params.template_slide_index > len(prs.slides):
                raise ValueError(f"模板页索引 {params.template_slide_index} 超出总页数 {len(prs.slides)}")
            base_slide = prs.slides[params.template_slide_index - 1]

            # Clone N-1 additional slides first while base_slide still holds pristine placeholders
            target_slides = [base_slide]
            for _ in range(1, len(rows)):
                new_slide = prs.slides.add_slide(base_slide.slide_layout)
                for _w in clone_slide_shapes(base_slide, new_slide):
                    warnings.append(WarningItem(code="PPT_CLONE_WARNING", message=str(_w)))
                target_slides.append(new_slide)

            for idx, (r, slide) in enumerate(zip(rows, target_slides), start=1):
                rec = dict(zip(headers, r))
                ctx = _row_ctx(rec, idx)
                _replace_text_placeholders_on_slide(slide, ctx, params.empty_value_fallback)
                _process_img_placeholders_on_slide(
                    slide,
                    ctx,
                    sandbox,
                    warnings,
                    assets_dir=assets_dir,
                    allow_local_image_paths=allow_local_image_paths,
                    row_label=f"第 {idx} 页",
                )

            out_name = params.output_name if params.output_name.lower().endswith(".pptx") else f"{params.output_name}.pptx"
            out_path = sandbox.unique_output_path(out_name)
            prs.save(str(out_path))
            produced_decks.append(out_path)
            outputs.append(out_path)
            file_results.append(
                FileResult(input_name=template_path.name, status="success", output_path=str(out_path), meta={"slides": len(rows)})
            )
        except Exception as exc:
            file_results.append(FileResult(input_name=template_path.name, status="failed", error=str(exc)))
            warnings.append(WarningItem(code="PPT_SLIDES_FAILED", message=f"多页合集生成失败：{exc}"))

    else:
        # dashboard_refresh mode
        try:
            prs = Presentation(str(template_path))
            scalars = _build_dashboard_scalars(excel_path, params.sheet_name, params.header_row, params.extra_context)
            for tpl_var, src_col in params.column_mapping.items():
                if src_col in scalars:
                    scalars[tpl_var] = scalars[src_col]

            for s_idx, slide in enumerate(prs.slides, start=1):
                _replace_text_placeholders_on_slide(slide, scalars, params.empty_value_fallback)
                _process_img_placeholders_on_slide(
                    slide,
                    scalars,
                    sandbox,
                    warnings,
                    assets_dir=assets_dir,
                    allow_local_image_paths=allow_local_image_paths,
                    row_label=f"看板第 {s_idx} 页",
                )

            for tb in params.table_bindings:
                _apply_table_binding(
                    prs,
                    excel_path,
                    tb,
                    params.sheet_name,
                    params.header_row,
                    params.empty_value_fallback,
                    warnings,
                )

            for cb in params.chart_bindings:
                _apply_chart_binding(
                    prs,
                    excel_path,
                    cb,
                    params.sheet_name,
                    params.header_row,
                    sandbox,
                    warnings,
                )

            out_name = params.output_name if params.output_name.lower().endswith(".pptx") else f"{params.output_name}.pptx"
            out_path = sandbox.unique_output_path(out_name)
            prs.save(str(out_path))
            produced_decks.append(out_path)
            outputs.append(out_path)
            file_results.append(FileResult(input_name=template_path.name, status="success", output_path=str(out_path)))
        except Exception as exc:
            file_results.append(FileResult(input_name=template_path.name, status="failed", error=str(exc)))
            warnings.append(WarningItem(code="PPT_DASHBOARD_FAILED", message=f"看板刷新失败：{exc}"))

    # Scan produced decks for unresolved {{var}} placeholders so pipeline anomaly gates work on PPT too
    unresolved_vars: set[str] = set()
    for deck in produced_decks:
        try:
            check_prs = Presentation(str(deck))
            for slide in check_prs.slides:
                for p in _iter_slide_paragraphs(slide):
                    for m in _PLACEHOLDER_RE.finditer(p.text or ""):
                        key = m.group(1).strip()
                        if not key.startswith(("img:", "chart:")):
                            unresolved_vars.add(key)
        except Exception:
            continue
    for uv in sorted(unresolved_vars):
        warnings.append(
            WarningItem(code="MISSING_TEMPLATE_VAR", message=f"PPT 模板变量「{uv}」未能匹配数据源，已保留原占位符")
        )

    # Optional LibreOffice PDF / PNG export (never leak intermediate PDF into outputs when export_pdf=False)
    if (params.export_pdf or params.export_images) and produced_decks:
        soffice = detect_libreoffice()
        if soffice is None:
            warnings.append(
                WarningItem(code="LIBREOFFICE_MISSING", message="未检测到 LibreOffice，已跳过 PPT 导出 PDF/图片")
            )
        else:
            for deck in produced_decks:
                try:
                    pdf_dir = sandbox.outputs_dir if params.export_pdf else sandbox.temp_dir
                    pdf_p = convert_to_pdf_via_libreoffice(deck, pdf_dir, soffice_path=soffice)
                    if params.export_pdf:
                        outputs.append(pdf_p)
                    if params.export_images:
                        imgs = render_pdf_to_pngs(
                            pdf_p,
                            sandbox.outputs_dir,
                            dpi=180,
                            stitch_long_image=params.stitch_long_image,
                            prefix=deck.stem,
                        )
                        outputs.extend(imgs)
                except Exception as exc:
                    warnings.append(WarningItem(code="EXPORT_FAILED", message=f"导出 {deck.name} 失败：{exc}", file=deck.name))

    success_cnt = sum(1 for fr in file_results if fr.status == "success")
    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "failed" if success_cnt == 0 else ("partial_success" if failed_cnt > 0 else "success")

    primary: Path | None = outputs[0] if outputs else None
    if params.bundle_zip and len(outputs) > 1:
        bundle = sandbox.create_zip_bundle(outputs, zip_name="ppt_batch.zip")
        outputs.append(bundle)
        primary = bundle

    report = RunReport(
        run_id=sandbox.run_id,
        action="template.render_ppt",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary) if primary else None,
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={
            "generated_decks": len(produced_decks),
            "failed": failed_cnt,
            "anomaly_count": len(unresolved_vars),
        },
        error=None if success_cnt > 0 else "未能生成任何 PPT 文件",
    )
    sandbox.save_report(report)
    return report
