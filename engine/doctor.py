"""环境自检：Python 版本、依赖库、LibreOffice 可选组件、零 AI / 离线声明。"""
from __future__ import annotations

import importlib
import importlib.metadata
import platform
import sys
from typing import Any, Dict, List

from . import APP_NAME, APP_NAME_CN, __version__
from .convert import get_libreoffice_status

# (展示名, import 模块, 发行包名, 是否必需, 用途)
REQUIRED_PACKAGES = [
    ("python-docx", "docx", "python-docx", True, "Word .docx 读写"),
    ("openpyxl", "openpyxl", "openpyxl", True, "Excel .xlsx 读写与报表"),
    ("python-pptx", "pptx", "python-pptx", True, "PowerPoint .pptx 读写"),
    ("Jinja2", "jinja2", "Jinja2", True, "Word 模板渲染（docxtpl 依赖）"),
    ("docxtpl", "docxtpl", "docxtpl", True, "Word 模板 Jinja2 渲染（占位符填充）"),
    ("lxml", "lxml", "lxml", True, "Office XML 处理"),
    ("Flask", "flask", "Flask", True, "本地 Web 工作台服务"),
    ("docxcompose", "docxcompose", "docxcompose", False, "Word 合并（缺失时退回基础合并）"),
    ("Pillow", "PIL", "pillow", False, "生成示例 Logo 图片"),
    ("pypdf", "pypdf", "pypdf", True, "PDF 合并 / 拆分 / 加密解密"),
    ("reportlab", "reportlab", "reportlab", True, "PDF 中文水印叠加层生成"),
    ("pdfplumber", "pdfplumber", "pdfplumber", True, "PDF 逐页文字与表格提取"),
]


def doctor_report() -> Dict[str, Any]:
    packages: List[Dict[str, Any]] = []
    for display, module, dist, required, purpose in REQUIRED_PACKAGES:
        installed = True
        version = None
        error = None
        try:
            importlib.import_module(module)
        except Exception as exc:  # noqa: BLE001
            installed = False
            error = str(exc)
        if installed:
            try:
                version = importlib.metadata.version(dist)
            except Exception:
                version = None
        packages.append({
            "name": display, "module": module, "installed": installed, "version": version,
            "required": required, "purpose": purpose, "error": error,
        })

    required_ok = all(p["installed"] for p in packages if p["required"])
    optional_missing = [p["name"] for p in packages if not p["required"] and not p["installed"]]
    lo = get_libreoffice_status()
    try:
        from .pdf_tools import cjk_font_status

        pdf_font = cjk_font_status()
    except Exception as exc:  # noqa: BLE001
        pdf_font = {"name": None, "embedded": False, "path": None, "source": None,
                    "bundled": False, "warning": str(exc)}

    return {
        "app": APP_NAME,
        "app_cn": APP_NAME_CN,
        "version": __version__,
        "python": {
            "version": sys.version.split()[0],
            "executable": sys.executable,
            "ok": sys.version_info >= (3, 9),
        },
        "platform": {
            "system": platform.system(),
            "release": platform.release(),
            "machine": platform.machine(),
        },
        "packages": packages,
        "all_required_ok": required_ok,
        "optional_missing": optional_missing,
        "libreoffice": lo,
        "pdf": {
            "watermark_font": pdf_font,
            "cjk_embedded": bool(pdf_font.get("embedded")),
            "font_bundled": bool(pdf_font.get("bundled")),
            "note": "PDF 工具箱无需 LibreOffice；中文水印优先嵌入随程序内置的文泉驿正黑字体（assets/fonts/wqy-zenhei.ttc），"
                    "开箱即用、无需系统字体；也可用环境变量 OAP_CJK_FONT 指定其它 .ttf/.ttc 字体。",
        },
        "zero_ai": True,
        "offline": True,
        "zero_ai_statement": "本程序 100% 本地运行：不调用任何 AI / LLM 接口，不上传任何文件，不加载任何外部 CDN 资源。所有填充、替换、合并、拆分、清洗、汇总、PDF 处理、图表与蓝图排版均由确定性规则完成。",
    }


def doctor_text(report: Dict[str, Any] | None = None) -> str:
    r = report or doctor_report()
    lines: List[str] = []
    lines.append(f"{r['app']}（{r['app_cn']}）v{r['version']} · 环境自检")
    lines.append("=" * 56)
    py = r["python"]
    lines.append(f"Python   {py['version']}  {py['executable']}  [{'OK' if py['ok'] else '需要 3.9+'}]")
    plat = r["platform"]
    lines.append(f"系统     {plat['system']} {plat['release']} ({plat['machine']})")
    lines.append("-" * 56)
    lines.append("依赖库：")
    for p in r["packages"]:
        mark = "✓" if p["installed"] else ("✗ 必需" if p["required"] else "○ 可选")
        ver = p["version"] or "-"
        tag = "" if p["required"] else "（可选）"
        lines.append(f"  [{mark}] {p['name']:<13} {ver:<10} {p['purpose']}{tag}")
    lines.append("-" * 56)
    lo = r["libreoffice"]
    if lo["available"] and lo.get("bundled"):
        lines.append(f"LibreOffice  ✓ 内置便携版（开箱即用，无需安装）  {lo['path']}  {lo['version'] or ''}")
    elif lo["available"] and lo.get("source") == "env":
        lines.append(f"LibreOffice  ✓ 环境变量指定  {lo['path']}  {lo['version'] or ''}")
    elif lo["available"]:
        lines.append(f"LibreOffice  ✓ 系统已安装  {lo['path']}  {lo['version'] or ''}")
    else:
        lines.append("LibreOffice  ○ 未内置 / 未安装（仅「Word/Excel/PPT → PDF 转换」需要；其余功能全部正常）")
    lines.append(f"  {lo['note']}")
    lines.append("-" * 56)
    pf = (r.get("pdf") or {}).get("watermark_font") or {}
    if pf.get("embedded") and pf.get("bundled"):
        lines.append(f"PDF 中文水印  ✓ 已内置中文字体（随程序打包，无需系统字体）  {pf.get('path')}")
    elif pf.get("embedded"):
        lines.append(f"PDF 中文水印  ✓ 嵌入系统字体  {pf.get('path')}")
    elif pf.get("name"):
        lines.append(f"PDF 中文水印  ○ 内置 CID 字体 {pf['name']}（不嵌入字形，可设置 OAP_CJK_FONT 指定 .ttf/.ttc）")
    else:
        lines.append(f"PDF 中文水印  ✗ 字体初始化失败：{pf.get('warning')}")
    lines.append("-" * 56)
    lines.append("零 AI / 离线：✓ " + r["zero_ai_statement"])
    lines.append("=" * 56)
    lines.append("结论：" + ("全部必需依赖就绪，可以开始使用。" if r["all_required_ok"] else "有必需依赖缺失，请先运行 pip install -r requirements.txt"))
    return "\n".join(lines)
