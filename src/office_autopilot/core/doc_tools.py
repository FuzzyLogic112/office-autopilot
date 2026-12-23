from __future__ import annotations

import copy
import io
import re
import time
from pathlib import Path
from typing import Any, Callable

import docx
import openpyxl
from docx.oxml.ns import qn as w_qn
from docx.text.run import Run as DocxRun
from pptx import Presentation

from office_autopilot.core.excel_ops import _is_empty, style_worksheet
from office_autopilot.core.ppt_template import (
    _iter_slide_paragraphs,
    clone_slide_shapes,
    replace_runs_preserve_style,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, RunReport, WarningItem, utc_now_iso
from office_autopilot.models.docs import (
    BatchReplaceParams,
    MergePptParams,
    MergeWordParams,
    WordExtractTablesParams,
)


def _norm_label(text: str) -> str:
    return re.sub(r"[\s：:*＊]+", "", (text or "").strip())


def _extract_kv_from_doc(
    doc: docx.Document,
    field_labels: list[str],
    direction: str = "right",
) -> tuple[dict[str, str], list[str]]:
    result: dict[str, str] = {}
    discovered_order: list[str] = list(field_labels)

    if field_labels:
        target_map = {_norm_label(lbl): lbl for lbl in field_labels}
        for table in doc.tables:
            n_rows = len(table.rows)
            for r_i, row in enumerate(table.rows):
                cells = row.cells
                n_cols = len(cells)
                for c_i, cell in enumerate(cells):
                    key_norm = _norm_label(cell.text)
                    if key_norm not in target_map:
                        continue
                    orig_label = target_map[key_norm]
                    if orig_label in result and result[orig_label]:
                        continue
                    val = ""
                    if direction == "below":
                        for rr in range(r_i + 1, n_rows):
                            below_cells = table.rows[rr].cells
                            if c_i >= len(below_cells):
                                continue
                            below_cell = below_cells[c_i]
                            if below_cell._tc is not cell._tc:
                                val = below_cell.text.strip()
                                break
                    else:
                        for cc in range(c_i + 1, n_cols):
                            right_cell = cells[cc]
                            if right_cell._tc is not cell._tc:
                                val = right_cell.text.strip()
                                break
                    result[orig_label] = val
    else:
        for table in doc.tables:
            for row in table.rows:
                # Deduplicate horizontally merged cells in row order
                unique_cells = []
                seen_tc = set()
                for c in row.cells:
                    if c._tc not in seen_tc:
                        seen_tc.add(c._tc)
                        unique_cells.append(c.text.strip())
                if len(unique_cells) >= 2 and len(unique_cells) % 2 == 0:
                    for i in range(0, len(unique_cells), 2):
                        k = unique_cells[i].strip(" ：:")
                        v = unique_cells[i + 1]
                        if k:
                            if k not in discovered_order:
                                discovered_order.append(k)
                            if k not in result:
                                result[k] = v

    return result, discovered_order


def extract_word_tables(
    files: list[Path],
    params: WordExtractTablesParams,
    sandbox: RunSandbox,
) -> RunReport:
    t0 = time.perf_counter()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    records: list[dict[str, Any]] = []
    ordered_cols: list[str] = list(params.field_labels)
    missing_issues: list[list[Any]] = []

    for fpath in files:
        fpath = Path(fpath)
        try:
            doc = docx.Document(str(fpath))
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=f"读取 Word 失败：{exc}"))
            warnings.append(WarningItem(code="DOCX_READ_FAILED", message=f"无法读取 {fpath.name}：{exc}", file=fpath.name))
            continue

        if not doc.tables:
            file_results.append(FileResult(input_name=fpath.name, status="skipped", error="文档不包含表格"))
            warnings.append(WarningItem(code="NO_TABLES", message=f"文档 {fpath.name} 不包含表格", file=fpath.name))
            continue

        if params.mode == "kv_form":
            kv, discovered = _extract_kv_from_doc(doc, params.field_labels, direction=params.label_direction)
            for col in discovered:
                if col not in ordered_cols:
                    ordered_cols.append(col)
            rec: dict[str, Any] = {"_来源文件": fpath.name}
            for col in ordered_cols:
                rec[col] = kv.get(col, "")
            records.append(rec)

            for req in params.required_fields:
                if _is_empty(rec.get(req)):
                    missing_issues.append([fpath.name, req, "必填字段缺失或为空"])
                    warnings.append(
                        WarningItem(
                            code="MISSING_REQUIRED_FIELD",
                            message=f"文件 {fpath.name} 漏填必填项「{req}」",
                            file=fpath.name,
                        )
                    )
            file_results.append(FileResult(input_name=fpath.name, status="success"))
        else:
            if params.table_index >= len(doc.tables):
                file_results.append(
                    FileResult(
                        input_name=fpath.name,
                        status="skipped",
                        error=f"表格索引 {params.table_index} 超出范围（共 {len(doc.tables)} 个表格）",
                    )
                )
                continue
            tbl = doc.tables[params.table_index]
            if len(tbl.rows) < 2:
                file_results.append(FileResult(input_name=fpath.name, status="skipped", error="表格无数据行"))
                continue
            # Deduplicate horizontally merged header cells & disambiguate duplicate header names
            raw_hdr_cells = []
            seen_hdr_tc: set[Any] = set()
            for c in tbl.rows[0].cells:
                if c._tc not in seen_hdr_tc:
                    seen_hdr_tc.add(c._tc)
                    raw_hdr_cells.append(c.text.strip())
            hdrs: list[str] = []
            used_hdrs: set[str] = set()
            for i, h_raw in enumerate(raw_hdr_cells):
                base = h_raw or f"列_{i + 1}"
                if base in used_hdrs:
                    n = 2
                    cand = f"{base}_{n}"
                    while cand in used_hdrs:
                        n += 1
                        cand = f"{base}_{n}"
                    used_hdrs.add(cand)
                    hdrs.append(cand)
                else:
                    used_hdrs.add(base)
                    hdrs.append(base)
            for h in hdrs:
                if h not in ordered_cols:
                    ordered_cols.append(h)
            row_count = 0
            for r_idx, row in enumerate(tbl.rows[1:], start=2):
                vals = []
                seen_val_tc: set[Any] = set()
                for c in row.cells:
                    if c._tc not in seen_val_tc:
                        seen_val_tc.add(c._tc)
                        vals.append(c.text.strip())
                if all(_is_empty(v) for v in vals):
                    continue
                rec = {"_来源文件": fpath.name}
                for h, v in zip(hdrs, vals):
                    rec[h] = v
                records.append(rec)
                row_count += 1
                for req in params.required_fields:
                    if _is_empty(rec.get(req)):
                        missing_issues.append([fpath.name, f"{req}（第{r_idx}行）", "必填字段缺失或为空"])
            file_results.append(FileResult(input_name=fpath.name, status="success", meta={"rows": row_count}))

    if not records:
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.extract_word_tables",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=file_results,
            warnings=warnings,
            error="未从输入 Word 文档中提取到有效表格数据",
        )
        sandbox.save_report(report)
        return report

    final_headers = ["_来源文件"] + [c for c in ordered_cols if c != "_来源文件"]
    out_path = sandbox.unique_output_path(params.output_name)
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "汇总数据"
    ws_data.append(final_headers)
    for rec in records:
        ws_data.append([rec.get(h, "") for h in final_headers])
    style_worksheet(ws_data)

    ws_miss = wb.create_sheet("缺漏汇总")
    ws_miss.append(["来源文件", "漏填字段", "说明"])
    for item in missing_issues:
        ws_miss.append(item)
    style_worksheet(ws_miss)
    wb.save(out_path)

    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "partial_success" if failed_cnt > 0 else "success"
    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.extract_word_tables",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=file_results,
        warnings=warnings,
        metrics={
            "extracted_rows": len(records),
            "missing_field_issues": len(missing_issues),
            "anomaly_count": len(missing_issues),
            "failed_files": failed_cnt,
        },
    )
    sandbox.save_report(report)
    return report


def _iter_word_tables_recursive(tables: Any):
    for tbl in tables:
        yield tbl
        for row in tbl.rows:
            seen = set()
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                yield from _iter_word_tables_recursive(cell.tables)


def _iter_word_paragraphs(doc: docx.Document):
    seen_p = set()

    def _emit(paragraphs):
        for p in paragraphs:
            if p._p not in seen_p:
                seen_p.add(p._p)
                yield p

    yield from _emit(doc.paragraphs)
    for tbl in _iter_word_tables_recursive(doc.tables):
        for row in tbl.rows:
            seen_tc = set()
            for cell in row.cells:
                if cell._tc in seen_tc:
                    continue
                seen_tc.add(cell._tc)
                yield from _emit(cell.paragraphs)

    for sec in doc.sections:
        for hf in (
            sec.header,
            sec.first_page_header,
            sec.even_page_header,
            sec.footer,
            sec.first_page_footer,
            sec.even_page_footer,
        ):
            if hf is None:
                continue
            yield from _emit(hf.paragraphs)
            for tbl in _iter_word_tables_recursive(hf.tables):
                for row in tbl.rows:
                    for cell in row.cells:
                        yield from _emit(cell.paragraphs)


def _paragraph_all_runs(paragraph: Any) -> list[Any]:
    """Return both direct runs and runs nested inside <w:hyperlink> so dry-run and apply match."""
    runs: list[Any] = []
    for child in paragraph._p:
        if child.tag == w_qn("w:r"):
            runs.append(DocxRun(child, paragraph))
        elif child.tag == w_qn("w:hyperlink"):
            for sub in child:
                if sub.tag == w_qn("w:r"):
                    runs.append(DocxRun(sub, paragraph))
    return runs


def _compile_replace_rules(
    params: BatchReplaceParams,
) -> list[tuple[re.Pattern[str], Callable[[re.Match[str]], str]]]:
    compiled: list[tuple[re.Pattern[str], Callable[[re.Match[str]], str]]] = []
    for rule in params.rules:
        flags = 0 if rule.case_sensitive else re.IGNORECASE
        if rule.use_regex:
            pat = re.compile(rule.find, flags)
            compiled.append((pat, lambda m, rep=rule.replace: m.expand(rep)))
        else:
            pat = re.compile(re.escape(rule.find), flags)
            compiled.append((pat, lambda _m, rep=rule.replace: rep))
    return compiled


def batch_replace_docs(
    files: list[Path],
    params: BatchReplaceParams,
    sandbox: RunSandbox,
) -> RunReport:
    t0 = time.perf_counter()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    outputs: list[Path] = []
    total_hits = 0

    try:
        compiled = _compile_replace_rules(params)
    except re.error as exc:
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.batch_replace",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=f"正则表达式语法错误：{exc}",
        )
        sandbox.save_report(report)
        return report

    for fpath in files:
        fpath = Path(fpath)
        ext = fpath.suffix.lower()
        file_hits = 0
        snippets: list[str] = []

        try:
            if ext == ".docx":
                doc = docx.Document(str(fpath))
                for p in _iter_word_paragraphs(doc):
                    all_runs = _paragraph_all_runs(p)
                    text = "".join(r.text or "" for r in all_runs) if all_runs else (p.text or "")
                    if not text:
                        continue
                    if params.dry_run:
                        for pat, _ in compiled:
                            for m in pat.finditer(text):
                                file_hits += 1
                                if len(snippets) < 10:
                                    s0 = max(0, m.start() - 12)
                                    s1 = min(len(text), m.end() + 12)
                                    snippets.append(text[s0:s1])
                    else:
                        if all_runs:
                            file_hits += replace_runs_preserve_style(all_runs, compiled)
                        else:
                            new_t = text
                            for pat, fn in compiled:
                                new_t, cnt = pat.subn(fn, new_t)
                                file_hits += cnt
                            if new_t != text:
                                p.text = new_t
                if not params.dry_run:
                    out_path = sandbox.unique_output_path(fpath.name)
                    doc.save(str(out_path))
                    outputs.append(out_path)
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(out_path),
                            meta={"hits": file_hits},
                        )
                    )
                else:
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            meta={"hits": file_hits, "snippets": snippets},
                        )
                    )

            elif ext == ".pptx":
                prs = Presentation(str(fpath))
                for slide in prs.slides:
                    for p in _iter_slide_paragraphs(slide):
                        text = p.text or ""
                        if not text:
                            continue
                        if params.dry_run:
                            for pat, _ in compiled:
                                for m in pat.finditer(text):
                                    file_hits += 1
                                    if len(snippets) < 10:
                                        s0 = max(0, m.start() - 12)
                                        s1 = min(len(text), m.end() + 12)
                                        snippets.append(text[s0:s1])
                        else:
                            if p.runs:
                                file_hits += replace_runs_preserve_style(list(p.runs), compiled)
                            else:
                                new_t = text
                                for pat, fn in compiled:
                                    new_t, cnt = pat.subn(fn, new_t)
                                    file_hits += cnt
                                if new_t != text:
                                    p.text = new_t
                if not params.dry_run:
                    out_path = sandbox.unique_output_path(fpath.name)
                    prs.save(str(out_path))
                    outputs.append(out_path)
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(out_path),
                            meta={"hits": file_hits},
                        )
                    )
                else:
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            meta={"hits": file_hits, "snippets": snippets},
                        )
                    )
            else:
                file_results.append(
                    FileResult(input_name=fpath.name, status="skipped", error=f"批量替换仅支持 .docx 与 .pptx（收到 {ext}）")
                )
                continue

            total_hits += file_hits
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=str(exc)))
            warnings.append(WarningItem(code="REPLACE_FAILED", message=f"处理 {fpath.name} 失败：{exc}", file=fpath.name))

    success_cnt = sum(1 for fr in file_results if fr.status == "success")
    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "failed" if success_cnt == 0 else ("partial_success" if failed_cnt > 0 else "success")

    primary: Path | None = outputs[0] if outputs else None
    if not params.dry_run and params.bundle_zip and len(outputs) > 1:
        bundle = sandbox.create_zip_bundle(outputs, zip_name="replaced_docs.zip")
        outputs.append(bundle)
        primary = bundle

    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.batch_replace",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary) if primary else None,
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={"dry_run": params.dry_run, "total_hits": total_hits, "processed_files": success_cnt, "failed_files": failed_cnt},
    )
    sandbox.save_report(report)
    return report


def _manual_merge_word_docs(
    valid_docs: list[tuple[Path, docx.Document]],
    params: MergeWordParams,
    warnings: list[WarningItem],
) -> docx.Document:
    """Fallback merger: copy body XML and remap image / hyperlink relationships."""
    base_doc = valid_docs[0][1]
    base_header_text = ""
    if base_doc.sections:
        base_header_text = " ".join(p.text.strip() for p in base_doc.sections[0].header.paragraphs).strip()

    for fpath, sub_doc in valid_docs[1:]:
        sub_header = (
            " ".join(p.text.strip() for p in sub_doc.sections[0].header.paragraphs).strip()
            if sub_doc.sections
            else ""
        )
        if sub_header and sub_header != base_header_text:
            warnings.append(
                WarningItem(
                    code="HEADER_DIFFERENCE",
                    message=f"文档 {fpath.name} 页眉与首文档不同，合并后沿用首文档页眉",
                    file=fpath.name,
                )
            )
        if params.page_break_between:
            base_doc.add_page_break()

        rid_map: dict[str, str] = {}
        for r_id, rel in sub_doc.part.rels.items():
            if "image" in rel.reltype:
                try:
                    blob = rel.target_part.blob
                    new_rid, _ = base_doc.part.get_or_add_image(io.BytesIO(blob))
                    rid_map[r_id] = new_rid
                except Exception:
                    continue
            elif rel.is_external and "hyperlink" in rel.reltype:
                try:
                    rid_map[r_id] = base_doc.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                except Exception:
                    continue

        base_body = base_doc.element.body
        sect_pr = base_body.find(w_qn("w:sectPr"))
        for child in list(sub_doc.element.body):
            if child.tag == w_qn("w:sectPr"):
                continue
            new_el = copy.deepcopy(child)
            for node in new_el.iter():
                for attr_name in list(node.attrib.keys()):
                    if attr_name.endswith("}embed") or attr_name.endswith("}link") or attr_name.endswith("}id"):
                        old_rid = node.attrib[attr_name]
                        if old_rid in rid_map:
                            node.attrib[attr_name] = rid_map[old_rid]
            if sect_pr is not None:
                sect_pr.addprevious(new_el)
            else:
                base_body.append(new_el)
    return base_doc


def merge_word_docs(files: list[Path], params: MergeWordParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    valid_docs: list[tuple[Path, docx.Document]] = []

    for fpath in files:
        fpath = Path(fpath)
        try:
            doc = docx.Document(str(fpath))
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=f"读取失败：{exc}"))
            warnings.append(WarningItem(code="DOCX_READ_FAILED", message=f"跳过损坏文档 {fpath.name}：{exc}", file=fpath.name))
            continue
        valid_docs.append((fpath, doc))
        file_results.append(FileResult(input_name=fpath.name, status="success"))

    if not valid_docs:
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.merge_word",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=file_results,
            warnings=warnings,
            error="未能读取到任何有效 Word 文档",
        )
        sandbox.save_report(report)
        return report

    base_header_text = ""
    if valid_docs[0][1].sections:
        base_header_text = " ".join(p.text.strip() for p in valid_docs[0][1].sections[0].header.paragraphs).strip()
    for fpath, sub_doc in valid_docs[1:]:
        sub_header = (
            " ".join(p.text.strip() for p in sub_doc.sections[0].header.paragraphs).strip()
            if sub_doc.sections
            else ""
        )
        if sub_header and sub_header != base_header_text:
            warnings.append(
                WarningItem(
                    code="HEADER_DIFFERENCE",
                    message=f"文档 {fpath.name} 页眉与首文档不同，合并后沿用首文档页眉",
                    file=fpath.name,
                )
            )

    out_name = params.output_name if params.output_name.lower().endswith(".docx") else f"{params.output_name}.docx"
    out_path = sandbox.unique_output_path(out_name)
    method = "docxcompose"
    try:
        from docxcompose.composer import Composer  # type: ignore

        master = docx.Document(str(valid_docs[0][0]))
        composer = Composer(master)
        for fpath, sub_doc in valid_docs[1:]:
            if params.page_break_between:
                master.add_page_break()
            composer.append(sub_doc)
        composer.save(str(out_path))
    except Exception as exc:  # ImportError or docxcompose failure on complex documents
        method = "basic"
        warnings.append(
            WarningItem(
                code="DOCXCOMPOSE_FALLBACK",
                message=f"docxcompose 合并不可用或失败，已退回基础合并（可能丢失图表/脚注/批注）：{exc}",
            )
        )
        base_doc = _manual_merge_word_docs(valid_docs, params, warnings)
        base_doc.save(str(out_path))
        # 已在手动路径里对每个后续文档分别告警过页眉差异，去重
        seen_msg: set[str] = set()
        deduped: list[WarningItem] = []
        for w in warnings:
            if w.code == "HEADER_DIFFERENCE":
                if w.message in seen_msg:
                    continue
                seen_msg.add(w.message)
            deduped.append(w)
        warnings = deduped

    if len(valid_docs) > 1:
        warnings.append(
            WarningItem(
                code="MERGE_HEADER_FOOTER",
                message="页眉/页脚与页面设置以第一个文档为准（复杂主题/编号样式可能被合并或简化）",
            )
        )

    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "partial_success" if failed_cnt > 0 else "success"
    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.merge_word",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=file_results,
        warnings=warnings,
        metrics={
            "merged_files": len(valid_docs),
            "failed_files": failed_cnt,
            "method": method,
        },
    )
    sandbox.save_report(report)
    return report


def merge_ppt_decks(files: list[Path], params: MergePptParams, sandbox: RunSandbox) -> RunReport:
    t0 = time.perf_counter()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    base_prs: Presentation | None = None
    blank_layout = None

    for fpath in files:
        fpath = Path(fpath)
        try:
            sub_prs = Presentation(str(fpath))
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=f"读取失败：{exc}"))
            warnings.append(WarningItem(code="PPTX_READ_FAILED", message=f"跳过损坏 PPT {fpath.name}：{exc}", file=fpath.name))
            continue

        if base_prs is None:
            base_prs = sub_prs
            blank_layout = base_prs.slide_layouts[6] if len(base_prs.slide_layouts) > 6 else base_prs.slide_layouts[-1]
            file_results.append(FileResult(input_name=fpath.name, status="success", meta={"slides": len(sub_prs.slides)}))
            continue

        base_ratio = round(base_prs.slide_width / max(1, base_prs.slide_height), 3)
        sub_ratio = round(sub_prs.slide_width / max(1, sub_prs.slide_height), 3)
        if abs(base_ratio - sub_ratio) > 0.02:
            warnings.append(
                WarningItem(
                    code="ASPECT_RATIO_MISMATCH",
                    message=f"文件 {fpath.name} 幻灯片宽高比（{sub_ratio}）与首份 PPT（{base_ratio}）不一致，已按首份尺寸合并",
                    file=fpath.name,
                )
            )

        merge_warnings_seen: set[str] = set()
        for src_slide in sub_prs.slides:
            dst_slide = base_prs.slides.add_slide(blank_layout)
            for w_msg in clone_slide_shapes(src_slide, dst_slide):
                if w_msg in merge_warnings_seen:
                    continue
                merge_warnings_seen.add(w_msg)
                warnings.append(
                    WarningItem(
                        code="PPT_MERGE_SKIPPED",
                        message=f"合并 {fpath.name} 时{w_msg}",
                        file=fpath.name,
                    )
                )

        file_results.append(FileResult(input_name=fpath.name, status="success", meta={"slides": len(sub_prs.slides)}))

    if base_prs is None:
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.merge_ppt",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            files=file_results,
            warnings=warnings,
            error="未能读取到任何有效 PPT 文件",
        )
        sandbox.save_report(report)
        return report

    out_name = params.output_name if params.output_name.lower().endswith(".pptx") else f"{params.output_name}.pptx"
    out_path = sandbox.unique_output_path(out_name)
    base_prs.save(str(out_path))

    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    status = "partial_success" if failed_cnt > 0 else "success"
    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.merge_ppt",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(out_path),
        outputs=[str(out_path)],
        files=file_results,
        warnings=warnings,
        metrics={"total_slides": len(base_prs.slides), "failed_files": failed_cnt},
    )
    sandbox.save_report(report)
    return report
