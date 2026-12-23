# -*- mode: python ; coding: utf-8 -*-
"""OfficeAutoPilot v2.0.0 跨平台 PyInstaller 打包配置（Windows / macOS / Linux）。

用法（在项目根目录执行）::

    python -m PyInstaller packaging/office-autopilot.spec --noconfirm --clean

产物：
    dist/OfficeAutoPilot        （macOS / Linux，单文件可执行）
    dist/OfficeAutoPilot.exe    （Windows，单文件可执行）

说明：
- onefile 单文件模式：Python 解释器、依赖库与 office_autopilot/resources/
  （static/ 前端、recipes/ 内置配方、fonts/ 文泉驿正黑与许可、sample_data/ 示例数据）
  一并打进可执行文件，运行时解压到 sys._MEIPASS。
- 便携版 LibreOffice 不进入可执行文件：由 release workflow 解压到
  dist/vendor/libreoffice（macOS 为 dist/vendor/LibreOffice.app），
  runtime.get_bundled_libreoffice_candidates() 会在可执行文件旁或 _MEIPASS 里找到它。
- 100% 本地运行、零 AI、零外部 CDN。
"""
import os

# SPECPATH 是 PyInstaller 提供给 spec 的全局变量（本文件所在目录）
PROJECT_ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))
SRC_ROOT = os.path.join(PROJECT_ROOT, "src")


def _tree(src_dir, dest_dir):
    """收集目录下的数据文件（跳过 __pycache__ / *.pyc / .DS_Store）。"""
    out = []
    if not os.path.isdir(src_dir):
        return out
    for root, dirs, files in os.walk(src_dir):
        dirs[:] = sorted(d for d in dirs if d not in ("__pycache__", ".pytest_cache", ".git"))
        for fn in sorted(files):
            if fn.endswith((".pyc", ".pyo")) or fn in (".DS_Store", "Thumbs.db"):
                continue
            full = os.path.join(root, fn)
            rel = os.path.relpath(root, src_dir)
            target = dest_dir if rel == "." else os.path.join(dest_dir, rel)
            out.append((full, target))
    return out


datas = []
# 前端静态资源、内置配方、内置中文字体、示例数据
datas += _tree(os.path.join(SRC_ROOT, "office_autopilot", "resources"), os.path.join("office_autopilot", "resources"))
# 许可证与说明文档（解压到 _MEIPASS 根目录，可读）
for _doc in ("LICENSE", "THIRD_PARTY_NOTICES.md", "README.md", "QUICKSTART-zh-CN.txt"):
    _p = os.path.join(PROJECT_ROOT, _doc)
    if os.path.isfile(_p):
        datas.append((_p, "."))

# python-docx / python-pptx 会通过 <包裹子目录>/../templates/... 定位内置模板：
#   docx/parts/../templates/...
#   pptx/oxml/../templates/...
# 冻结后这些子目录（仅含 .py 源码，不会作为数据解压）不存在，POSIX 路径解析会报 ENOENT。
_placeholder = os.path.join(PROJECT_ROOT, "packaging", "_docx_parts_placeholder.txt")
if os.path.isfile(_placeholder):
    for _dest in ("docx/parts", "pptx/oxml", "pptx/shapes"):
        datas.append((_placeholder, _dest))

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
        "fastapi",
        "starlette",
        "pydantic",
        "pydantic_core",
        "uvicorn",
        "click",
        "PyYAML",
        "pillow",
        "pandas",
        "numpy",
        "matplotlib",
        "pypdf",
        "reportlab",
        "pdfplumber",
        "pdfminer.six",
        "cryptography",
        "pypdfium2",
        "python-multipart",
    ):
        try:
            datas += copy_metadata(_dist)
        except Exception:
            pass
    # PDF 工具箱 / docxcompose 需要的数据文件（pdfminer CMap、reportlab CID 字体、
    # docxcompose templates/*.xml：缺失会导致冻结版 Word 合并退回基础合并并丢失图片）
    for _pkg in ("pdfminer", "reportlab", "docxcompose"):
        try:
            datas += collect_data_files(_pkg)
        except Exception:
            pass
except Exception:
    pass

hiddenimports = [
    # 本地包
    "office_autopilot",
    "office_autopilot.launcher",
    "office_autopilot.cli",
    "office_autopilot.cli.main",
    "office_autopilot.config",
    "office_autopilot.runtime",
    "office_autopilot.samples",
    "office_autopilot.core",
    "office_autopilot.core.action_registry",
    "office_autopilot.core.converter",
    "office_autopilot.core.doc_tools",
    "office_autopilot.core.excel_ops",
    "office_autopilot.core.fonts",
    "office_autopilot.core.pipeline_engine",
    "office_autopilot.core.ppt_template",
    "office_autopilot.core.word_template",
    "office_autopilot.core.sandbox",
    "office_autopilot.core.pdf_tools",
    "office_autopilot.core.blueprint",
    "office_autopilot.core.chart_ppt",
    "office_autopilot.core.inspect_tools",
    "office_autopilot.core.watcher",
    "office_autopilot.core.ported_actions",
    "office_autopilot.core.oap_extract",
    "office_autopilot.core.table_source",
    "office_autopilot.core.textops",
    "office_autopilot.core.util",
    "office_autopilot.models",
    "office_autopilot.models.common",
    "office_autopilot.models.docs",
    "office_autopilot.models.excel",
    "office_autopilot.models.pdf",
    "office_autopilot.models.pipeline",
    "office_autopilot.models.ppt",
    "office_autopilot.models.template",
    "office_autopilot.web",
    "office_autopilot.web.app",
    "office_autopilot.web.jobs",
    "office_autopilot.web.api_docs",
    "office_autopilot.web.api_excel",
    "office_autopilot.web.api_pdf",
    "office_autopilot.web.api_pipeline",
    "office_autopilot.web.api_ppt",
    "office_autopilot.web.api_runs",
    "office_autopilot.web.api_template",
    "office_autopilot.web.api_watch",
    "office_autopilot._vendor.officekit",
    "office_autopilot._vendor.officekit.core",
    "office_autopilot._vendor.officekit.view",
    "office_autopilot._vendor.officekit.ops",
    # Web 后端
    "fastapi",
    "starlette",
    "uvicorn",
    "uvicorn.logging",
    "uvicorn.loops",
    "uvicorn.loops.auto",
    "uvicorn.protocols",
    "uvicorn.protocols.http",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.websockets",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan",
    "uvicorn.lifespan.on",
    "pydantic",
    "anyio",
    "multipart",
    "python_multipart",
    "click",
    "yaml",
    "markupsafe",
    "jinja2",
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
    "PIL",
    "PIL.Image",
    "PIL.ImageDraw",
    "PIL.ImageFont",
    "pandas",
    "numpy",
    "matplotlib",
    "matplotlib.backends.backend_agg",
    # PDF 工具箱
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
    "pypdfium2",
]

excludes = [
    "pytest",
    "playwright",
    "tkinter",
    "_tkinter",
    "scipy",
    "IPython",
    "notebook",
]

a = Analysis(
    [os.path.join(PROJECT_ROOT, "packaging", "launcher.py")],
    pathex=[PROJECT_ROOT, SRC_ROOT],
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
