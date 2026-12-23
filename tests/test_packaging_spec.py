"""打包配置单元测试（v1.1.2）：确保冻结版不会遗漏运行所需的数据文件。"""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def test_pyinstaller_spec_collects_docxcompose_templates():
    """D1：docxcompose 的 templates/*.xml 必须打进 _MEIPASS，否则冻结版 word merge 会回退并丢图。"""
    spec = (ROOT / "packaging" / "office-autopilot.spec").read_text(encoding="utf-8")
    m = re.search(r"for\s+_pkg\s+in\s*\(([^)]*)\)\s*:\s*\n\s*try\s*:\s*\n\s*datas\s*\+=\s*collect_data_files", spec)
    assert m is not None, "spec 中找不到 collect_data_files 的包列表"
    packages = [p.strip().strip('"').strip("'") for p in m.group(1).split(",") if p.strip()]
    assert "docxcompose" in packages, f"collect_data_files 缺少 docxcompose：{packages}"
    assert "pdfminer" in packages and "reportlab" in packages
    # hiddenimports 里也仍然保留 docxcompose
    assert '"docxcompose"' in spec.split("hiddenimports = [", 1)[1]


def test_pyinstaller_spec_bundles_font_and_assets():
    spec = (ROOT / "packaging" / "office-autopilot.spec").read_text(encoding="utf-8")
    assert '_tree(os.path.join(PROJECT_ROOT, "assets"), "assets")' in spec
    assert '"使用说明-打开即用.txt"' in spec
