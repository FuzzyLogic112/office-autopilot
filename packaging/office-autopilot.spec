# -*- mode: python ; coding: utf-8 -*-
"""OfficeAutoPilot 跨平台 PyInstaller 打包配置（Windows / macOS / Linux）。

用法（在项目根目录执行）::

    python -m PyInstaller packaging/office-autopilot.spec --noconfirm --clean

产物：
    dist/OfficeAutoPilot        （macOS / Linux，单文件可执行）
    dist/OfficeAutoPilot.exe    （Windows，单文件可执行）

说明：
- 采用 onefile 单文件模式，把 Python 解释器、依赖库与 web/ sample_data/ recipes/
  officekit/ README/LICENSE/THIRD_PARTY_NOTICES.md 一并打入可执行文件。
- 运行时会自动解压到系统临时目录（sys._MEIPASS），launcher.py 负责把用户数据
  （上传 / 输出 / 配方 / 日志）写到持久化的用户数据目录（OAP_DATA_DIR）。
- 100% 本地运行、零 AI、零外部 CDN，不收集任何外部链接。
"""
import os

# SPECPATH 是 PyInstaller 提供给 spec 的全局变量（本文件所在目录）
PROJECT_ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))


def _tree(src_dir, dest_dir):
    """收集目录下的数据文件（跳过 __pycache__ / *.pyc / .DS_Store）。"""
    out = []
    if not os.path.isdir(src_dir):
        return out
    for root, dirs, files in os.walk(src_dir):
        dirs[:] = sorted(
            d for d in dirs if d not in ("__pycache__", ".pytest_cache", ".git")
        )
        for fn in sorted(files):
            if fn.endswith((".pyc", ".pyo")) or fn in (".DS_Store", "Thumbs.db"):
                continue
            full = os.path.join(root, fn)
            rel = os.path.relpath(root, src_dir)
            target = dest_dir if rel == "." else os.path.join(dest_dir, rel)
            out.append((full, target))
    return out


datas = []
# 前端静态资源、示例数据、配方、原样收录的 officekit（含其 MIT LICENSE 与 README）
datas += _tree(os.path.join(PROJECT_ROOT, "web"), "web")
datas += _tree(os.path.join(PROJECT_ROOT, "sample_data"), "sample_data")
datas += _tree(os.path.join(PROJECT_ROOT, "recipes"), "recipes")
datas += _tree(os.path.join(PROJECT_ROOT, "officekit"), "officekit")
# 内置开源 CJK 字体（文泉驿正黑，GPLv2 + 字体嵌入例外 / M+ FONTS License）
# 让裸系统无需安装任何中文字体也能正确渲染 PDF 中文水印
datas += _tree(os.path.join(PROJECT_ROOT, "assets"), "assets")
# 许可证与说明文档
for _doc in ("LICENSE", "THIRD_PARTY_NOTICES.md", "README.md", "使用说明-打开即用.txt"):
    _p = os.path.join(PROJECT_ROOT, _doc)
    if os.path.isfile(_p):
        datas.append((_p, "."))

# python-docx / python-pptx 会通过 <包裹子目录>/../templates/... 定位内置模板：
#   docx/parts/../templates/...
#   pptx/oxml/../templates/...
#   pptx/shapes/../templates/...
# 冻结后这些子目录（仅含 .py 源码，不会作为数据解压）不存在，POSIX 路径解析会报 ENOENT。
# 放置占位文件确保这些目录在 _MEIPASS 中被创建。
_placeholder = os.path.join(PROJECT_ROOT, "packaging", "_docx_parts_placeholder.txt")
if os.path.isfile(_placeholder):
    for _dest in ("docx/parts", "pptx/oxml", "pptx/shapes"):
        datas.append((_placeholder, _dest))

# 让打包后的 doctor 也能读到依赖库版本号（importlib.metadata）
try:
    from PyInstaller.utils.hooks import collect_data_files, copy_metadata

    for _dist in (
        "python-docx",
        "openpyxl",
        "python-pptx",
        "Jinja2",
        "docxtpl",
        "docxcompose",
        "lxml",
        "Flask",
        "werkzeug",
        "pillow",
        "markupsafe",
        "itsdangerous",
        "click",
        "blinker",
        "pypdf",
        "reportlab",
        "pdfplumber",
        "pdfminer.six",
        "cryptography",
    ):
        try:
            datas += copy_metadata(_dist)
        except Exception:
            pass
    # PDF 工具箱需要的数据文件（pdfminer 的 CMap、reportlab 的 CID 字体数据）
    # docxcompose 需要 templates/*.xml（footer/header/custom/numbering/footnotes），
    # 否则冻结版 word merge 会因缺少模板回退到基础合并并丢失后续文档的图片。
    for _pkg in ("pdfminer", "reportlab", "docxcompose"):
        try:
            datas += collect_data_files(_pkg)
        except Exception:
            pass
except Exception:
    pass

hiddenimports = [
    # 本地模块（launcher 通过函数内 import 加载，显式列出更稳妥）
    "cli",
    "server",
    "engine",
    "engine.batch_fill",
    "engine.blueprint",
    "engine.convert",
    "engine.doctor",
    "engine.excel_tools",
    "engine.inspect",
    "engine.jobs",
    "engine.pdf_tools",
    "engine.chart_ppt",
    "engine.ppt_tools",
    "engine.samples",
    "engine.textops",
    "engine.util",
    "engine.watcher",
    "engine.word_tools",
    "engine.workflow",
    "officekit",
    "officekit.core",
    "officekit.view",
    "officekit.ops",
    # Web 后端与模板
    "flask",
    "flask.json",
    "werkzeug",
    "werkzeug.serving",
    "jinja2",
    "markupsafe",
    # Office 文档处理
    "docx",
    "docxtpl",
    "docxcompose",
    "docxcompose.composer",
    "openpyxl",
    "pptx",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
    # 可选：示例 Logo 图片生成
    "PIL",
    "PIL.Image",
    "PIL.ImageDraw",
    "PIL.ImageFont",
    # PDF 工具箱（v1.1）
    "pypdf",
    "pypdf._crypt_providers",
    "pypdf._crypt_providers._cryptography",
    "reportlab",
    "reportlab.pdfgen",
    "reportlab.pdfgen.canvas",
    "reportlab.pdfbase",
    "reportlab.pdfbase.ttfonts",
    "reportlab.pdfbase.cidfonts",
    "reportlab.pdfbase.pdfmetrics",
    "reportlab.platypus",
    "reportlab.lib",
    "reportlab.lib.colors",
    "reportlab.lib.styles",
    "reportlab.lib.pagesizes",
    "reportlab.lib.units",
    "pdfplumber",
    "pdfminer",
    "pdfminer.high_level",
    "pdfminer.pdfpage",
    "pdfminer.pdfinterp",
    "pdfminer.layout",
    "pdfminer.converter",
    "pdfminer.cmapdb",
    "cryptography",
    "cryptography.hazmat",
    "cryptography.hazmat.bindings._rust",
    "cryptography.hazmat.primitives.ciphers",
    "cryptography.hazmat.primitives.padding",
    "cryptography.hazmat.primitives.hashes",
]

excludes = [
    "pytest",
    "playwright",
    "tkinter",
    "_tkinter",
    "numpy",
    "pandas",
    "matplotlib",
    "scipy",
    "IPython",
    "notebook",
]

a = Analysis(
    [os.path.join(PROJECT_ROOT, "packaging", "launcher.py")],
    pathex=[PROJECT_ROOT],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="OfficeAutoPilot",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
