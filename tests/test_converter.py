from __future__ import annotations

import subprocess
from pathlib import Path

import docx
from PIL import Image
from pypdf import PdfReader

from office_autopilot.core import converter
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.docs import ConvertParams


def test_libreoffice_command_uses_isolated_user_profile(tmp_path: Path, monkeypatch):
    src = tmp_path / "sample.docx"
    d = docx.Document()
    d.add_paragraph("测试隔离配置")
    d.save(src)

    captured_cmd: list[str] = []

    def fake_run(cmd, **kwargs):
        captured_cmd.extend(cmd)
        out_dir = Path(cmd[cmd.index("--outdir") + 1])
        (out_dir / "sample.pdf").write_bytes(b"%PDF-1.4\n%fake\n")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: Path("C:/Fake/soffice.com"))
    monkeypatch.setattr(subprocess, "run", fake_run)

    pdf = converter.convert_to_pdf_via_libreoffice(src, tmp_path / "out")
    assert pdf.exists()
    assert "--headless" in captured_cmd
    assert "--convert-to" in captured_cmd
    assert any(arg.startswith("-env:UserInstallation=file:///") for arg in captured_cmd)


def test_convert_gracefully_fails_when_libreoffice_missing(tmp_path: Path, monkeypatch):
    src = tmp_path / "sample.docx"
    d = docx.Document()
    d.add_paragraph("无 LibreOffice 测试")
    d.save(src)

    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: None)
    caps = converter.get_capabilities()
    assert caps["libreoffice_available"] is False

    sb = RunSandbox.create(tmp_path / "runs", "docs.convert")
    report = converter.convert_documents([src], ConvertParams(target_format="pdf"), sb)
    assert report.status == "failed"
    assert "LibreOffice" in (report.error or "")


def test_real_docx_to_pdf_and_png_and_long_image(tmp_path: Path):
    if converter.detect_libreoffice() is None:
        return  # environment without LibreOffice covered by mock test above

    src = tmp_path / "two_pages.docx"
    d = docx.Document()
    d.add_heading("第一页标题", level=1)
    d.add_paragraph("这是中文离线转换测试第一页。")
    d.add_page_break()
    d.add_heading("第二页标题", level=1)
    d.add_paragraph("这是第二页正文内容。")
    d.save(src)

    sb_pdf = RunSandbox.create(tmp_path / "runs_pdf", "docs.convert")
    rep_pdf = converter.convert_documents([src], ConvertParams(target_format="pdf", bundle_zip=False), sb_pdf)
    assert rep_pdf.status == "success"
    pdf_path = Path(rep_pdf.primary_output)
    assert pdf_path.exists()
    assert len(PdfReader(str(pdf_path)).pages) == 2

    sb_png = RunSandbox.create(tmp_path / "runs_png", "docs.convert")
    rep_png = converter.convert_documents(
        [pdf_path], ConvertParams(target_format="long_png", dpi=150, bundle_zip=False), sb_png
    )
    assert rep_png.status == "success"
    long_img_path = Path(rep_png.primary_output)
    assert long_img_path.exists()
    with Image.open(long_img_path) as im:
        assert im.width > 500
        assert im.height > 1000
