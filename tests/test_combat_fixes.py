from __future__ import annotations

import zipfile
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

from office_autopilot.core.doc_tools import batch_replace_docs
from office_autopilot.core.ppt_template import render_ppt_batch
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.docs import BatchReplaceParams, ReplaceRule
from office_autopilot.models.template import PptRenderParams


def _add_hyperlink(paragraph, url: str, text: str) -> None:
    r_id = paragraph.part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def test_word_batch_replace_all_table_cells_and_hyperlink_only_paragraph(tmp_path: Path):
    src = tmp_path / "contract.docx"
    doc = docx.Document()
    doc.add_paragraph("甲方：星河旧科技，2025年协议。")
    # Paragraph containing ONLY a hyperlink (no direct <w:r> text!)
    p_hl_only = doc.add_paragraph()
    _add_hyperlink(p_hl_only, "https://example.invalid/old", "星河旧科技-2025年链接")
    # Multi-row table that triggers lxml proxy GC reuse if seen_p stores id(p._p)
    tbl = doc.add_table(rows=6, cols=2)
    for i in range(6):
        tbl.cell(i, 0).text = f"条款{i + 1}"
        tbl.cell(i, 1).text = f"星河旧科技 2025年 第{i + 1}期"
    doc.save(src)

    rules = [
        ReplaceRule(find="星河旧科技", replace="星河数智科技"),
        ReplaceRule(find="2025年", replace="2026年"),
    ]

    sb_dry = RunSandbox(tmp_path / "runs", run_id="dry", action="docs.batch_replace")
    rep_dry = batch_replace_docs([src], BatchReplaceParams(rules=rules, dry_run=True, bundle_zip=False), sb_dry)
    assert rep_dry.status == "success"

    sb_apply = RunSandbox(tmp_path / "runs", run_id="apply", action="docs.batch_replace")
    rep_apply = batch_replace_docs([src], BatchReplaceParams(rules=rules, dry_run=False, bundle_zip=False), sb_apply)
    assert rep_apply.status == "success"

    # 1 body + 1 hyperlink-only + 6 table cells = 8 paragraphs * 2 rules = 16 hits
    assert rep_dry.metrics["total_hits"] == 16
    assert rep_apply.metrics["total_hits"] == 16

    out_docx = Path(rep_apply.primary_output)
    with zipfile.ZipFile(out_docx) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
    assert "星河旧科技" not in xml
    assert "2025年" not in xml
    assert "星河数智科技-2026年链接" in xml


def test_ppt_per_row_slides_preserves_slide_background_color(tmp_path: Path):
    tpl = tmp_path / "cert.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor(0xFD, 0xFA, 0xF2)
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text_frame.text = "授予 {{姓名}}"
    prs.save(tpl)

    xls = tmp_path / "people.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["姓名"])
    ws.append(["张三"])
    ws.append(["李四"])
    ws.append(["王五"])
    wb.save(xls)

    sb = RunSandbox(tmp_path / "runs", run_id="cert_bg", action="template.render_ppt")
    rep = render_ppt_batch(
        tpl,
        xls,
        PptRenderParams(mode="per_row_slides", output_name="certs.pptx", bundle_zip=False),
        sb,
    )
    assert rep.status == "success"

    out_prs = Presentation(rep.primary_output)
    assert len(out_prs.slides) == 3
    for idx, slide in enumerate(out_prs.slides):
        bg_xml = slide._element.cSld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
        assert bg_xml is not None, f"Slide {idx + 1} lost <p:bg> background element!"
        assert "FDFAF2" in str(bg_xml.xml).upper()
