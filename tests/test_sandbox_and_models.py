from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from office_autopilot.config import AppConfig, get_config
from office_autopilot.core.fonts import configure_matplotlib_cjk, detect_cjk_font
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, PreflightResult, RunReport, WarningItem
from office_autopilot.models.excel import ExcelMergeParams
from office_autopilot.models.pipeline import RecipeSpec


def test_sanitize_filename_strips_illegal_chars_and_traversal():
    assert RunSandbox.sanitize_filename("../../销售:2026/12*汇报?.xlsx") == "销售_2026_12_汇报_.xlsx"
    assert RunSandbox.sanitize_filename("C:\\Users\\evil\\..\\a<b|c>.docx") == "a_b_c_.docx"
    assert RunSandbox.sanitize_filename("   ") == "unnamed"


def test_unique_output_path_avoids_collision(tmp_path: Path):
    sb = RunSandbox.create(tmp_path, "test.action")
    p1 = sb.unique_output_path("报告.docx")
    p1.write_bytes(b"a")
    p2 = sb.unique_output_path("报告.docx")
    p2.write_bytes(b"b")
    p3 = sb.unique_output_path("报告.docx")
    assert p1.name == "报告.docx"
    assert p2.name == "报告_2.docx"
    assert p3.name == "报告_3.docx"


def test_stage_upload_enforces_extension_whitelist(tmp_path: Path):
    sb = RunSandbox.create(tmp_path, "test.upload")
    ok = sb.stage_upload("data.xlsx", b"PK\x03\x04")
    assert ok.exists()
    with pytest.raises(ValueError, match="不支持的文件类型"):
        sb.stage_upload("malware.exe", b"MZ")


def test_extract_assets_zip_blocks_zip_slip_and_keeps_valid_images(tmp_path: Path):
    sb = RunSandbox.create(tmp_path, "template.render_word")
    zpath = tmp_path / "assets.zip"
    with zipfile.ZipFile(zpath, "w") as zf:
        zf.writestr("../escape.png", b"\x89PNG\r\n\x1a\n")
        zf.writestr("nested/ok_badge.png", b"\x89PNG\r\n\x1a\n")
        zf.writestr("ignore.txt", b"not an image")

    extracted, warnings = sb.extract_assets_zip(zpath)
    assert not (sb.run_dir / "escape.png").exists()
    assert not (tmp_path / "escape.png").exists()
    assert [p.name for p in extracted] == ["ok_badge.png"]
    assert any("路径" in w.message or "安全" in w.message for w in warnings)


def test_resolve_asset_image_blocks_host_path_in_sandbox_mode(tmp_path: Path):
    sb = RunSandbox.create(tmp_path, "template.render_word")
    host_img = tmp_path / "secret.png"
    host_img.write_bytes(b"\x89PNG\r\n\x1a\n")

    assert sb.resolve_asset_image(str(host_img), allow_local_image_paths=False) is None
    assert sb.resolve_asset_image("../secret.png", allow_local_image_paths=False) is None

    staged = sb.assets_dir / "photo.png"
    staged.write_bytes(b"\x89PNG\r\n\x1a\n")
    assert sb.resolve_asset_image("photo.png", allow_local_image_paths=False) == staged
    assert sb.resolve_asset_image(str(host_img), allow_local_image_paths=True) == host_img


def test_save_report_and_bundle_zip(tmp_path: Path):
    sb = RunSandbox.create(tmp_path, "excel.merge")
    f1 = sb.unique_output_path("merged.xlsx")
    f1.write_bytes(b"fake-xlsx")
    bundle = sb.create_zip_bundle([f1], "outputs.zip")
    assert bundle.exists()
    with zipfile.ZipFile(bundle, "r") as zf:
        assert "merged.xlsx" in zf.namelist()

    report = RunReport(
        run_id=sb.run_id,
        action="excel.merge",
        status="success",
        primary_output=str(f1),
        outputs=[str(f1), str(bundle)],
        files=[FileResult(input_name="a.xlsx", status="success", output_path=str(f1))],
        warnings=[WarningItem(code="TEST", message="sample warning")],
    )
    report_path = sb.save_report(report)
    assert report_path.exists()
    loaded = RunReport.model_validate_json(report_path.read_text(encoding="utf-8"))
    assert loaded.run_id == sb.run_id
    assert loaded.status == "success"


def test_models_and_config_defaults():
    cfg = get_config()
    assert isinstance(cfg, AppConfig)
    p = ExcelMergeParams()
    assert p.align == "union"
    assert p.header_row == 1
    pf = PreflightResult(template_type="docx", matched_vars=["姓名"], missing_vars=[])
    assert pf.matched_vars == ["姓名"]
    spec = RecipeSpec(id="demo", name="示例", steps=[])
    assert spec.version == "1.0"


def test_detect_cjk_font_returns_usable_font_on_windows():
    font = detect_cjk_font()
    configured = configure_matplotlib_cjk()
    assert font == configured
    assert font is None or isinstance(font, str)
