"""PDF 工具箱（纯 Python，本地运行，无需 LibreOffice）。

复用成熟开源库：
- pypdf（BSD-3-Clause）：合并、拆分抽页、加密（AES-256）/解密、水印叠加；
- reportlab（BSD-3-Clause）：生成水印透明叠加层（支持嵌入系统 CJK 字体）；
- pdfplumber（MIT）：逐页文字提取与表格识别。

零 AI、零网络。所有输出先写临时文件再原子替换目标文件，失败不会留下半成品。
"""
from __future__ import annotations

import io
import os
import re
import shutil
import sys
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pypdf import PdfReader, PdfWriter

from office_autopilot import runtime

from .util import (
    ValidationError,
    display_width,
    human_size,
    safe_stem,
    unique_name,
    zip_files,
)

PDF_EXT = ".pdf"

# 本地样式常量（与 excel_ops 的冰雾浅色表格风格保持一致，避免跨模块依赖私有函数）
def _style_consts():
    from openpyxl.styles import Border, Font, PatternFill, Side

    thin = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )
    return {
        "BODY_FONT": Font(name="Microsoft YaHei", size=10, color="1F2937"),
        "HEADER_FONT": Font(name="Microsoft YaHei", size=11, bold=True, color="1E3A5F"),
        "HEADER_FILL": PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid"),
        "TITLE_FONT": Font(name="Microsoft YaHei", size=13, bold=True, color="1E3A5F"),
        "CELL_BORDER": thin,
    }


def _autofit(ws, skip_rows: Sequence[int] = (), max_width: int = 40) -> None:
    from openpyxl.utils import get_column_letter

    widths: Dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.row in skip_rows or cell.value is None:
                continue
            txt = str(cell.value)
            w = max(display_width(line) for line in txt.split("\n")) + 3 if txt else 0
            widths[cell.column] = max(widths.get(cell.column, 0), w)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(8, min(max_width, w))


# ---------------------------------------------------------------------------
# CJK 字体定位（水印使用）
#
# 优先级：
#   1. 环境变量 OAP_CJK_FONT（用户显式指定）
#   2. 随程序打包的内置字体 assets/fonts/wqy-zenhei.ttc
#      （仓库开发模式与 PyInstaller 冻结后的 _MEIPASS 模式都能找到）
#   3. 系统 CJK 字体
#   4. reportlab 内置 CID 字体 STSong-Light（不嵌入字形）
#
# 内置字体让裸露的 Windows / macOS / Linux 机器无需安装任何系统字体，
# 中文水印也能稳定渲染并嵌入 PDF。
# ---------------------------------------------------------------------------
_BUNDLED_CJK_FONTS: List[Tuple[str, int]] = [
    ("wqy-zenhei.ttc", 0),
]

_CJK_FONT_CANDIDATES: List[Tuple[str, int]] = [
    # Linux（Debian/Ubuntu/Fedora/Arch 常见路径 + 本项目自检环境）
    ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
    ("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc", 2),
    ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2),
    ("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc", 2),
    ("/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf", 0),
    ("/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf", 0),
    # macOS
    ("/System/Library/Fonts/PingFang.ttc", 0),
    ("/System/Library/Fonts/STHeiti Light.ttc", 0),
    ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
    ("/Library/Fonts/Arial Unicode.ttf", 0),
    # Windows
    ("C:/Windows/Fonts/msyh.ttc", 0),
    ("C:/Windows/Fonts/msyh.ttf", 0),
    ("C:/Windows/Fonts/simhei.ttf", 0),
    ("C:/Windows/Fonts/simsun.ttc", 0),
]

_FONT_STATE: Optional[Dict[str, Any]] = None


def _bundled_assets_dir() -> Optional[Path]:
    """返回随程序分发的字体资源目录（兼容 wheel 安装、PyInstaller _MEIPASS 与源码运行）。"""
    fonts_dir = runtime.get_fonts_dir()
    if fonts_dir.is_dir():
        return fonts_dir
    for root in (runtime.get_app_dir(), runtime.get_bundle_dir()):
        assets = root / "assets"
        if (assets / "fonts").is_dir():
            return assets / "fonts"
    return None


def bundled_cjk_fonts() -> List[Tuple[str, int]]:
    """返回随程序打包的内置 CJK 字体列表（按优先级排序）。"""
    fonts_dir = _bundled_assets_dir()
    if not fonts_dir:
        return []
    out: List[Tuple[str, int]] = []
    for fname, idx in _BUNDLED_CJK_FONTS:
        p = fonts_dir / fname
        if p.is_file():
            out.append((str(p), idx))
    if not out and fonts_dir.is_dir():
        for p in sorted(fonts_dir.iterdir()):
            if p.is_file() and p.suffix.lower() in (".ttf", ".ttc"):
                out.append((str(p), 0))
    return out


def find_cjk_font() -> Optional[str]:
    """返回可用的 CJK 字体文件路径（优先内置字体，其次系统字体；找不到返回 None）。"""
    for path, _idx, _source in _font_candidates():
        if Path(path).is_file():
            return path
    return None


def _font_candidates() -> List[Tuple[str, int, str]]:
    """返回 (字体路径, 子字体序号, 来源) 候选列表：环境变量 → 内置 → 系统。"""
    out: List[Tuple[str, int, str]] = []
    env = os.environ.get("OAP_CJK_FONT")
    if env and Path(env).is_file():
        out.append((env, 0, "env"))
    for path, idx in bundled_cjk_fonts():
        out.append((path, idx, "bundled"))
    for path, idx in _CJK_FONT_CANDIDATES:
        out.append((path, idx, "system"))
    return out


def register_watermark_font() -> Dict[str, Any]:
    """注册水印字体并返回 ``{name, embedded, path, source, bundled, warning}``（结果缓存）。"""
    global _FONT_STATE
    if _FONT_STATE is not None:
        return _FONT_STATE
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfbase.ttfonts import TTFont

    for path, idx, source in _font_candidates():
        if not Path(path).is_file():
            continue
        name = "OAPCJK"
        try:
            if name not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(name, path, subfontIndex=idx))
            _FONT_STATE = {
                "name": name, "embedded": True, "path": path, "source": source,
                "bundled": source == "bundled", "warning": None,
            }
            return _FONT_STATE
        except Exception:
            continue
    # 兜底：reportlab 内置简体中文 CID 字体（不嵌入字形，依赖阅读器自带字体）
    name = "STSong-Light"
    try:
        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(UnicodeCIDFont(name))
        _FONT_STATE = {
            "name": name, "embedded": False, "path": None, "source": "cid", "bundled": False,
            "warning": "未找到内置或系统 CJK 字体，已使用内置 CID 字体（不嵌入字形，中文显示依赖阅读器字体回退；"
                       "可设置环境变量 OAP_CJK_FONT 指向 .ttf/.ttc 字体文件）",
        }
    except Exception as exc:  # pragma: no cover - reportlab 必然带 CID 字体
        raise ValidationError(f"无法初始化中文字体：{exc}", code="font_error")
    return _FONT_STATE


def cjk_font_status() -> Dict[str, Any]:
    """给 doctor 用的水印字体状态（不产生副作用之外的文件）。"""
    st = register_watermark_font()
    return {
        "name": st["name"], "embedded": st["embedded"], "path": st["path"],
        "source": st.get("source"), "bundled": bool(st.get("bundled")), "warning": st["warning"],
    }


# ---------------------------------------------------------------------------
# 基础校验与读写辅助
# ---------------------------------------------------------------------------
def _check_pdf(path: "str | Path") -> Path:
    p = Path(path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p}", code="file_not_found")
    if p.suffix.lower() != PDF_EXT:
        raise ValidationError(f"仅支持 .pdf 文件：{p.name}", code="unsupported_file_type")
    return p


def _write_atomic(writer: PdfWriter, out_path: "str | Path") -> Path:
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.part_{os.getpid()}")
    try:
        with open(tmp, "wb") as fh:
            writer.write(fh)
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
    return out


def _read_pdf(path: "str | Path", password: Optional[str] = None) -> Tuple[Path, PdfReader]:
    """打开 PDF；若已加密则尝试用 password（或空密码）解密，否则给出明确中文错误。"""
    p = _check_pdf(path)
    try:
        reader = PdfReader(str(p))
    except Exception as exc:  # noqa: BLE001
        raise ValidationError(f"无法读取 PDF（文件可能损坏）：{p.name} —— {exc}", code="invalid_pdf")
    if reader.is_encrypted:
        ok = 0
        try:
            ok = reader.decrypt(password or "")
        except Exception:
            ok = 0
        if not ok:
            raise ValidationError(
                f"PDF 已加密，需要提供正确密码：{p.name}", code="pdf_encrypted",
            )
    return p, reader


def _page_size(page: Any) -> Tuple[float, float]:
    try:
        box = page.mediabox
        w = float(box.width)
        h = float(box.height)
    except Exception:
        w, h = 595.28, 841.89
    if w <= 0 or h <= 0:
        w, h = 595.28, 841.89
    return w, h


# ---------------------------------------------------------------------------
# 1) 合并
# ---------------------------------------------------------------------------
def pdf_merge(inputs: "Sequence[str | Path] | str | Path", out_path: "str | Path",
              password: Optional[str] = None) -> Dict[str, Any]:
    """按顺序合并多个 PDF 为一个文件。"""
    if isinstance(inputs, (str, Path)):
        inputs = [inputs]
    paths = [Path(p) for p in inputs]
    if len(paths) < 1:
        raise ValidationError("请至少提供 1 个 PDF 文件", code="no_inputs")
    if len(paths) > 100:
        raise ValidationError("单次最多合并 100 个 PDF 文件", code="too_many_files")

    writer = PdfWriter()
    details: List[Dict[str, Any]] = []
    total = 0
    for p in paths:
        p, reader = _read_pdf(p, password)
        n = len(reader.pages)
        for page in reader.pages:
            writer.add_page(page)
        details.append({"file": p.name, "pages": n, "size": p.stat().st_size,
                        "size_human": human_size(p.stat().st_size)})
        total += n
    if total == 0:
        raise ValidationError("输入 PDF 没有任何页面，无法合并", code="empty_pdf")
    out = _write_atomic(writer, out_path)
    return {
        "out": str(out), "files": details, "pages": total,
        "merged": len(details), "size": out.stat().st_size,
        "size_human": human_size(out.stat().st_size), "warnings": [],
    }


# ---------------------------------------------------------------------------
# 2) 拆分 / 抽取页码
# ---------------------------------------------------------------------------
def parse_page_ranges(spec: str, total_pages: int) -> List[Tuple[int, int]]:
    """解析 ``1-3,5,8-10`` 形式的页码范围（1 起，含首尾）。"""
    if total_pages <= 0:
        raise ValidationError("PDF 没有任何页面", code="empty_pdf")
    raw = unicodedata.normalize("NFKC", str(spec or "")).strip()
    if not raw:
        raise ValidationError("请输入页码范围，例如 1-3,5,8-10", code="invalid_ranges")
    raw = raw.replace("，", ",").replace("、", ",").replace("；", ",").replace(";", ",")
    raw = raw.replace("–", "-").replace("—", "-").replace("~", "-").replace("～", "-").replace("至", "-")
    out: List[Tuple[int, int]] = []
    for part in raw.split(","):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a < 1 or b < 1 or a > total_pages or b > total_pages:
                raise ValidationError(
                    f"页码 {part} 超出范围（该 PDF 共 {total_pages} 页）", code="invalid_ranges")
            if a > b:
                raise ValidationError(f"页码范围起始页不能大于结束页：{part}", code="invalid_ranges")
            out.append((a, b))
            continue
        if re.fullmatch(r"\d+", part):
            n = int(part)
            if n < 1 or n > total_pages:
                raise ValidationError(
                    f"页码 {part} 超出范围（该 PDF 共 {total_pages} 页）", code="invalid_ranges")
            out.append((n, n))
            continue
        raise ValidationError(f"无法识别的页码范围：{part}（示例：1-3,5,8-10）", code="invalid_ranges")
    if not out:
        raise ValidationError("请输入有效的页码范围，例如 1-3,5,8-10", code="invalid_ranges")
    return out


def _range_label(a: int, b: int) -> str:
    return f"第{a}页" if a == b else f"第{a}-{b}页"


def pdf_split(path: "str | Path", out_dir: "str | Path", mode: str = "single",
              ranges: Optional[str] = None, chunk_size: Optional[int] = None,
              password: Optional[str] = None) -> Dict[str, Any]:
    """拆分 PDF。

    - ``mode="single"``：每页一个 PDF；
    - ``mode="ranges"``：按 ``ranges``（如 ``1-3,5,8-10``）每段一个 PDF；
    - ``mode="chunks"``：每 ``chunk_size`` 页一个 PDF。
    产出多于 1 个文件时自动打包 ZIP。
    """
    mode = str(mode or "single").lower()
    if mode not in ("single", "ranges", "chunks"):
        raise ValidationError("拆分模式仅支持 single / ranges / chunks", code="invalid_options")
    p, reader = _read_pdf(path, password)
    total = len(reader.pages)
    if total == 0:
        raise ValidationError("PDF 没有任何页面，无法拆分", code="empty_pdf")

    if mode == "single":
        groups = [(i, i) for i in range(1, total + 1)]
    elif mode == "ranges":
        groups = parse_page_ranges(ranges or "", total)
    else:
        try:
            size = int(chunk_size if chunk_size not in (None, "") else 1)
        except (TypeError, ValueError):
            raise ValidationError("每组页数 chunk_size 必须是正整数", code="invalid_options")
        if size < 1:
            raise ValidationError("每组页数 chunk_size 必须 ≥ 1", code="invalid_options")
        groups = []
        start = 1
        while start <= total:
            end = min(total, start + size - 1)
            groups.append((start, end))
            start = end + 1

    out_root = Path(out_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    stem = safe_stem(p.stem, "PDF", 50)
    used: set = set()
    files: List[Dict[str, Any]] = []
    for a, b in groups:
        label = _range_label(a, b)
        fname = unique_name(used, f"{stem}_{label}.pdf")
        used.add(fname)
        w = PdfWriter()
        for idx in range(a, b + 1):
            w.add_page(reader.pages[idx - 1])
        fp = _write_atomic(w, out_root / fname)
        files.append({"name": fname, "page_range": label, "start": a, "end": b,
                      "pages": b - a + 1, "path": str(fp),
                      "size": fp.stat().st_size, "size_human": human_size(fp.stat().st_size)})

    zip_path: Optional[Path] = None
    if len(files) > 1:
        zip_path = zip_files([Path(f["path"]) for f in files],
                             out_root / f"{stem}_拆分_{len(files)}个文件.zip",
                             [f["name"] for f in files])
    out_file = zip_path if zip_path is not None else Path(files[0]["path"])
    return {
        "out": str(out_file), "out_dir": str(out_root), "mode": mode,
        "total_pages": total, "count": len(files),
        "files": files, "zip": str(zip_path) if zip_path is not None else None,
        "zip_name": zip_path.name if zip_path is not None else None,
        "size": out_file.stat().st_size, "size_human": human_size(out_file.stat().st_size),
        "warnings": [],
    }


# ---------------------------------------------------------------------------
# 3) 文字水印
# ---------------------------------------------------------------------------
_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{6})$")


def _parse_color(color: str) -> Tuple[float, float, float]:
    s = str(color or "#6B6A63").strip()
    m = _HEX_RE.match(s)
    if not m:
        raise ValidationError(f"颜色格式应为 #RRGGBB：{color}", code="invalid_options")
    h = m.group(1)
    return tuple(int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))  # type: ignore[return-value]


def _overlay_bytes(width: float, height: float, text: str, font_name: str,
                   font_size: float, opacity: float, angle: float,
                   color: Tuple[float, float, float]) -> bytes:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfgen import canvas

    # 计算等比缩放，保证斜向文字不超出页面
    sw = pdfmetrics.stringWidth(text, font_name, font_size) or 1.0
    max_w = min(width, height) * 1.30
    size = font_size if sw <= max_w else max(8.0, font_size * max_w / sw)

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(width, height))
    c.saveState()
    try:
        c.setFillAlpha(opacity)
    except Exception:
        pass
    c.setFillColorRGB(*color)
    c.translate(width / 2.0, height / 2.0)
    c.rotate(float(angle))
    c.setFont(font_name, size)
    c.drawCentredString(0, -size * 0.35, text)
    c.restoreState()
    c.showPage()
    c.save()
    return buf.getvalue()


def pdf_watermark(path: "str | Path", out_path: "str | Path", text: str,
                  font_size: float = 48, opacity: float = 0.15, angle: float = 45,
                  color: str = "#6B6A63", password: Optional[str] = None) -> Dict[str, Any]:
    """为所有页面添加对角半透明文字水印（支持中文 / 英文）。"""
    text = str(text or "").strip()
    if not text:
        raise ValidationError("请输入水印文字", code="missing_field")
    if len(text) > 200:
        raise ValidationError("水印文字过长（最多 200 字）", code="invalid_options")
    try:
        font_size = float(font_size)
        opacity = float(opacity)
        angle = float(angle)
    except (TypeError, ValueError):
        raise ValidationError("字号 / 透明度 / 角度必须是数字", code="invalid_options")
    if font_size < 8 or font_size > 300:
        raise ValidationError("水印字号需在 8–300 之间", code="invalid_options")
    if not (0 < opacity <= 1):
        raise ValidationError("水印透明度需在 0–1 之间（如 0.15）", code="invalid_options")
    if angle < -90 or angle > 90:
        raise ValidationError("水印角度需在 -90 到 90 度之间", code="invalid_options")
    rgb = _parse_color(color)

    p, reader = _read_pdf(path, password)
    total = len(reader.pages)
    if total == 0:
        raise ValidationError("PDF 没有任何页面", code="empty_pdf")
    font = register_watermark_font()
    font_name = font["name"]

    writer = PdfWriter()
    cache: Dict[Tuple[float, float], PdfReader] = {}
    for page_no, page in enumerate(reader.pages, start=1):
        w, h = _page_size(page)
        key = (round(w, 2), round(h, 2))
        if key not in cache:
            data = _overlay_bytes(w, h, text, font_name, font_size, opacity, angle, rgb)
            cache[key] = PdfReader(io.BytesIO(data))
        try:
            # pypdf 7+ 禁止对尚未挂到 PdfWriter 上的页面执行 merge_page，
            # 因此先 add_page 拿到 writer 所属页面，再叠加水印（pypdf 5/6/7 行为一致）。
            added_page = writer.add_page(page)
            added_page.merge_page(cache[key].pages[0])
        except Exception as exc:  # noqa: BLE001
            raise ValidationError(f"叠加水印失败（第 {page_no} 页）：{exc}", code="watermark_failed")

    out = _write_atomic(writer, out_path)
    warnings: List[str] = []
    if not font["embedded"] and font.get("warning"):
        warnings.append(font["warning"])
    return {
        "out": str(out), "pages": total, "text": text,
        "font": {"name": font_name, "embedded": bool(font["embedded"]), "path": font["path"],
                 "source": font.get("source"), "bundled": bool(font.get("bundled"))},
        "font_embedded": bool(font["embedded"]),
        "font_path": font["path"],
        "font_bundled": bool(font.get("bundled")),
        "opacity": opacity, "font_size": font_size, "angle": angle, "color": color,
        "size": out.stat().st_size, "size_human": human_size(out.stat().st_size),
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# 4) 加密 / 解密
# ---------------------------------------------------------------------------
def pdf_encrypt(path: "str | Path", out_path: "str | Path", password: str,
                owner_password: Optional[str] = None,
                algorithm: str = "AES-256") -> Dict[str, Any]:
    """为 PDF 设置打开密码（默认 AES-256）。"""
    password = str(password or "")
    if len(password) < 1:
        raise ValidationError("请设置打开密码", code="missing_field")
    if len(password) < 4:
        raise ValidationError("密码至少 4 位", code="invalid_options")
    p, reader = _read_pdf(path, None)
    if reader.is_encrypted:
        raise ValidationError("该 PDF 已加密，请先解密后再重新加密", code="already_encrypted")
    total = len(reader.pages)
    if total == 0:
        raise ValidationError("PDF 没有任何页面", code="empty_pdf")
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    owner = owner_password or password
    used_algo = algorithm
    try:
        writer.encrypt(user_password=password, owner_password=owner, algorithm=algorithm)
    except Exception:
        used_algo = "AES-128"
        try:
            writer.encrypt(user_password=password, owner_password=owner, algorithm=used_algo)
        except Exception as exc:  # noqa: BLE001
            raise ValidationError(f"加密失败：{exc}", code="encrypt_failed")
    out = _write_atomic(writer, out_path)
    # 自检：确认写入后的文件确实需要密码
    check = PdfReader(str(out))
    if not check.is_encrypted:  # pragma: no cover - 理论上不会发生
        raise ValidationError("加密后校验失败：输出文件未处于加密状态", code="encrypt_failed")
    return {
        "out": str(out), "pages": total, "encrypted": True, "algorithm": used_algo,
        "size": out.stat().st_size, "size_human": human_size(out.stat().st_size),
        "warnings": [],
    }


def pdf_decrypt(path: "str | Path", out_path: "str | Path", password: str = "") -> Dict[str, Any]:
    """用正确密码解除 PDF 密码保护（输出无密码版本）。"""
    p = _check_pdf(path)
    try:
        reader = PdfReader(str(p))
    except Exception as exc:  # noqa: BLE001
        raise ValidationError(f"无法读取 PDF（文件可能损坏）：{p.name} —— {exc}", code="invalid_pdf")
    warnings: List[str] = []
    if not reader.is_encrypted:
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        if p.resolve() != out.resolve():
            shutil.copy2(p, out)
        warnings.append("该 PDF 未加密，已原样另存")
        n = len(reader.pages)
        return {"out": str(out), "pages": n, "was_encrypted": False, "encrypted": False,
                "size": out.stat().st_size, "size_human": human_size(out.stat().st_size),
                "warnings": warnings}
    ok = 0
    try:
        ok = reader.decrypt(str(password or ""))
    except Exception:
        ok = 0
    if not ok:
        raise ValidationError("密码错误，无法解密该 PDF", code="wrong_password")
    total = len(reader.pages)
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    out = _write_atomic(writer, out_path)
    return {
        "out": str(out), "pages": total, "was_encrypted": True, "encrypted": False,
        "size": out.stat().st_size, "size_human": human_size(out.stat().st_size),
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# 5) 提取文字 / 表格
# ---------------------------------------------------------------------------
def _open_plumber(path: "str | Path", password: Optional[str] = None):
    import pdfplumber
    from pdfminer.pdfdocument import PDFPasswordIncorrect

    p = _check_pdf(path)
    try:
        return pdfplumber.open(str(p), password=password or "")
    except Exception as exc:  # noqa: BLE001
        msg = str(exc)
        # PDFPasswordIncorrect can have an empty message. Recent pdfplumber
        # releases wrap it in PdfminerException instead of raising it directly.
        causes = (exc, exc.__cause__, exc.__context__, *exc.args)
        if any(isinstance(e, PDFPasswordIncorrect) for e in causes) or any(
            hint in msg.lower() for hint in ("password", "encrypt", "decrypt")
        ):
            raise ValidationError(f"PDF 已加密或密码错误：{p.name}", code="pdf_encrypted")
        raise ValidationError(f"无法读取 PDF（文件可能损坏）：{p.name} —— {exc}", code="invalid_pdf")


def pdf_extract_text(path: "str | Path", out_path: Optional["str | Path"] = None,
                     fmt: str = "txt", password: Optional[str] = None) -> Dict[str, Any]:
    """逐页提取文字，输出 ``.txt`` 或 ``.md``（不给 out_path 时仅返回内容摘要）。"""
    fmt = str(fmt or "txt").lower().lstrip(".")
    if fmt not in ("txt", "md"):
        raise ValidationError("文字提取格式仅支持 txt / md", code="invalid_options")
    p = _check_pdf(path)
    pages_text: List[str] = []
    with _open_plumber(p, password) as pdf:
        for page in pdf.pages:
            pages_text.append((page.extract_text() or "").strip())
    total_pages = len(pages_text)
    if total_pages == 0:
        raise ValidationError("PDF 没有任何页面", code="empty_pdf")
    parts: List[str] = []
    if fmt == "md":
        parts.append(f"# {p.stem} — 文字提取\n")
        for i, txt in enumerate(pages_text, 1):
            parts.append(f"## 第 {i} 页\n\n{txt or '（本页无文字）'}\n")
    else:
        parts.append(f"文字提取：{p.name}\n")
        for i, txt in enumerate(pages_text, 1):
            parts.append(f"===== 第 {i} 页 =====\n{txt or '（本页无文字）'}\n")
    content = "\n".join(parts).rstrip() + "\n"
    warnings: List[str] = []
    total_chars = sum(len(t) for t in pages_text)
    if total_chars == 0:
        warnings.append("未提取到任何文字（可能是扫描件或图片型 PDF）")
    out_str: Optional[str] = None
    size = 0
    if out_path:
        out = Path(out_path)
        if out.suffix.lower() != f".{fmt}":
            out = out.with_suffix(f".{fmt}")
        out.parent.mkdir(parents=True, exist_ok=True)
        tmp = out.with_name(f".{out.name}.part_{os.getpid()}")
        tmp.write_text(content, encoding="utf-8")
        os.replace(tmp, out)
        out_str = str(out)
        size = out.stat().st_size
    return {
        "out": out_str, "format": fmt, "pages": total_pages,
        "total_chars": total_chars, "per_page_chars": [len(t) for t in pages_text],
        "preview": content[:400], "size": size, "size_human": human_size(size),
        "warnings": warnings,
    }


_NUM_CELL_RE = re.compile(r"^-?(0|[1-9]\d{0,2}(,\d{3})*)(\.\d+)?$")


def _clean_cell(cell: Any) -> Any:
    if cell is None:
        return ""
    s = str(cell).replace("\r", "\n").strip()
    s = re.sub(r"[ \t]*\n[ \t]*", "\n", s)
    s = re.sub(r"\n{2,}", "\n", s)
    if s == "":
        return ""
    if _NUM_CELL_RE.match(s):
        try:
            return float(s.replace(",", "")) if ("." in s) else int(s.replace(",", ""))
        except ValueError:
            return s
    return s


def _normalize_table(rows: Any) -> List[List[Any]]:
    out: List[List[Any]] = []
    for row in rows or []:
        if row is None:
            continue
        cleaned = [_clean_cell(c) for c in row]
        if any(str(c).strip() for c in cleaned):
            out.append(cleaned)
    return out


def _style_table_sheet(ws, start_row: int, header: List[Any], body: List[List[Any]]) -> int:
    """把一张表写入（从 start_row 起）：表头深绿 + 隔行浅色 + 边框；返回下一空行行号。"""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    st = _style_consts()
    BODY_FONT, CELL_BORDER, HEADER_FILL, HEADER_FONT = (
        st["BODY_FONT"], st["CELL_BORDER"], st["HEADER_FILL"], st["HEADER_FONT"]
    )

    ncols = max([len(header)] + [len(r) for r in body]) if (header or body) else 0
    if ncols == 0:
        return start_row
    # 写入表头（openpyxl 列号从 1 开始）
    for c in range(1, ncols + 1):
        cell = ws.cell(row=start_row, column=c, value=header[c - 1] if c - 1 < len(header) else "")
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = start_row + 1
    alt_fill = PatternFill("solid", fgColor="F5F7F5")
    for i, row in enumerate(body):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c, value=row[c - 1] if c - 1 < len(row) else "")
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if i % 2 == 1:
                cell.fill = alt_fill
        r += 1
    # 自适应列宽（当前区域）
    widths: Dict[int, int] = {}
    for row in ws.iter_rows(min_row=start_row, max_row=r - 1):
        for cell in row:
            v = cell.value
            if v is None:
                continue
            txt = str(v)
            w = max(display_width(line) for line in txt.split("\n")) + 3 if txt else 0
            widths[cell.column] = max(widths.get(cell.column, 0), w)
    for col, w in widths.items():
        if ws.column_dimensions[get_column_letter(col)].width in (None, 0) or \
                (ws.column_dimensions[get_column_letter(col)].width or 0) < w:
            ws.column_dimensions[get_column_letter(col)].width = max(8, min(46, w))
    return r


def pdf_extract_tables(path: "str | Path", out_path: "str | Path",
                       mode: str = "per_table", password: Optional[str] = None) -> Dict[str, Any]:
    """识别 PDF 中的表格并导出为带样式的 ``.xlsx``。

    ``mode="per_table"``：每张表一个工作表（另附「目录」表）；
    ``mode="merged"``：所有表格依次写入同一个工作表。
    """
    mode = str(mode or "per_table").lower()
    if mode not in ("per_table", "merged"):
        raise ValidationError("表格导出模式仅支持 per_table / merged", code="invalid_options")
    p = _check_pdf(path)
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    st = _style_consts()
    BODY_FONT, CELL_BORDER, TITLE_FONT = st["BODY_FONT"], st["CELL_BORDER"], st["TITLE_FONT"]

    tables: List[Dict[str, Any]] = []
    with _open_plumber(p, password) as pdf:
        total_pages = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, 1):
            try:
                found = page.extract_tables() or []
            except Exception:
                found = []
            for tno, raw in enumerate(found, 1):
                rows = _normalize_table(raw)
                if not rows:
                    continue
                tables.append({"page": pno, "table": tno, "rows": rows})

    wb = Workbook()
    used_titles: set = set()
    details: List[Dict[str, Any]] = []
    warnings: List[str] = []

    def _sheet_title(name: str) -> str:
        base = re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "表格"
        cand = base
        i = 2
        while cand in used_titles:
            suffix = f"_{i}"
            cand = base[: 31 - len(suffix)] + suffix
            i += 1
        used_titles.add(cand)
        return cand

    if mode == "merged":
        ws = wb.active
        ws.title = _sheet_title("全部表格")
        cur = 1
        for idx, t in enumerate(tables, 1):
            header = t["rows"][0]
            body = t["rows"][1:]
            ncols = max(len(r) for r in t["rows"])
            # 标题行
            cell = ws.cell(row=cur, column=1, value=f"第 {t['page']} 页 · 表 {t['table']}（{len(t['rows'])} 行 × {ncols} 列）")
            cell.font = TITLE_FONT
            cur += 1
            cur = _style_table_sheet(ws, cur, header, body) + 1  # 空一行
            details.append({"page": t["page"], "table": t["table"], "rows": len(t["rows"]),
                            "cols": ncols, "sheet": ws.title})
        if not tables:
            ws.cell(row=1, column=1, value="未在 PDF 中检测到可提取的表格（需要由线条或对齐形成的表格结构）。")
            warnings.append("未检测到表格")
    else:
        index_ws = wb.active
        index_ws.title = _sheet_title("目录")
        headers = ["页码", "表序号", "行数", "列数", "工作表"]
        for c, h in enumerate(headers, 1):
            cell = index_ws.cell(row=1, column=c, value=h)
            cell.fill = PatternFill("solid", fgColor="1B4332")
            cell.font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=11)
            cell.border = CELL_BORDER
        for i, t in enumerate(tables, 1):
            ncols = max(len(r) for r in t["rows"])
            sheet_name = _sheet_title(f"第{t['page']}页_表{t['table']}")
            ws = wb.create_sheet(sheet_name)
            _style_table_sheet(ws, 1, t["rows"][0], t["rows"][1:])
            ws.freeze_panes = "A2"
            for c, v in enumerate([t["page"], t["table"], len(t["rows"]), ncols, sheet_name], 1):
                cell = index_ws.cell(row=i + 1, column=c, value=v)
                cell.font = BODY_FONT
                cell.border = CELL_BORDER
            details.append({"page": t["page"], "table": t["table"], "rows": len(t["rows"]),
                            "cols": ncols, "sheet": sheet_name})
        if not tables:
            ws = wb.create_sheet(_sheet_title("说明"))
            ws.cell(row=1, column=1, value="未在 PDF 中检测到可提取的表格（需要由线条或对齐形成的表格结构）。")
            warnings.append("未检测到表格")
        for col, w in zip("ABCDE", (8, 8, 10, 10, 24)):
            index_ws.column_dimensions[col].width = w

    out = Path(out_path)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.part_{os.getpid()}")
    wb.save(str(tmp))
    os.replace(tmp, out)
    if not tables:
        warnings = ["未在 PDF 中检测到可提取的表格"]
    return {
        "out": str(out), "tables": len(tables), "pages": total_pages, "mode": mode,
        "details": details, "size": out.stat().st_size,
        "size_human": human_size(out.stat().st_size), "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# 6) 检查 PDF（供 inspect / doctor / Web 使用）
# ---------------------------------------------------------------------------
def _meta_str(meta: Any, key: str) -> str:
    if meta is None:
        return ""
    try:
        v = meta.get(key)
    except Exception:
        v = getattr(meta, key, None)
    if v is None:
        return ""
    return str(v).strip()


def _meta_date(meta: Any, attr: str) -> str:
    if meta is None:
        return ""
    try:
        v = getattr(meta, attr, None)
        if v is not None:
            return v.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        pass
    return ""


def inspect_pdf(path: "str | Path", password: Optional[str] = None) -> Dict[str, Any]:
    """检查 PDF：页数、元数据、加密状态、逐页文字长度与问题列表。"""
    p = _check_pdf(path)
    issues: List[Dict[str, Any]] = []
    valid = True
    encrypted = False
    accessible = True
    page_count: Optional[int] = None
    metadata: Dict[str, str] = {}
    page_sizes: List[Dict[str, float]] = []
    per_page_chars: List[int] = []
    page_previews: List[str] = []

    try:
        reader = PdfReader(str(p))
    except Exception as exc:  # noqa: BLE001
        return {
            "valid": False, "kind": "pdf", "pages": None, "encrypted": False,
            "metadata": {}, "page_sizes": [], "page_text_lengths": [],
            "total_text_chars": 0, "outline": {"kind": "pdf", "pages": []},
            "stats": {}, "issues": [{"code": "cannot_open", "severity": "error",
                                     "message": f"无法读取 PDF（文件可能损坏）：{exc}"}],
            "warnings": 1, "errors": 1,
        }

    encrypted = bool(reader.is_encrypted)
    if encrypted:
        ok = 0
        try:
            ok = reader.decrypt(password or "")
        except Exception:
            ok = 0
        accessible = bool(ok)
        meta = None
        try:
            meta = reader.metadata
        except Exception:
            meta = None
    else:
        try:
            meta = reader.metadata
        except Exception:
            meta = None

    metadata = {
        "title": _meta_str(meta, "/Title"),
        "author": _meta_str(meta, "/Author"),
        "subject": _meta_str(meta, "/Subject"),
        "creator": _meta_str(meta, "/Creator"),
        "producer": _meta_str(meta, "/Producer"),
        "creation_date": _meta_date(meta, "creation_date"),
        "mod_date": _meta_date(meta, "mod_date"),
    }
    metadata = {k: v for k, v in metadata.items() if v}

    if accessible:
        try:
            page_count = len(reader.pages)
        except Exception:
            page_count = None
        if page_count:
            sizes: List[Tuple[float, float]] = []
            for page in reader.pages:
                sizes.append(_page_size(page))
            page_sizes = [{"index": i + 1, "width": round(w, 1), "height": round(h, 1)}
                          for i, (w, h) in enumerate(sizes)]
            # 逐页文字长度（pdfplumber 更贴近版面；最多扫描 300 页防止超大文件拖慢）
            try:
                with _open_plumber(p, password) as pdf:
                    for i, page in enumerate(pdf.pages):
                        if i >= 300:
                            break
                        txt = (page.extract_text() or "").strip()
                        per_page_chars.append(len(txt))
                        page_previews.append(re.sub(r"\s+", " ", txt)[:60])
            except Exception as exc:  # noqa: BLE001
                issues.append({"code": "text_extract_failed", "severity": "warning",
                               "message": f"逐页文字提取失败：{exc}"})
    if encrypted and not accessible:
        issues.append({"code": "pdf_encrypted", "severity": "warning",
                       "message": "PDF 已加密，需要密码才能读取页面内容（可在「PDF 工具 → 加密解密」中解锁）"})
    elif encrypted:
        issues.append({"code": "pdf_encrypted", "severity": "warning",
                       "message": "PDF 已加密（已用空密码打开）"})
    if accessible:
        if page_count == 0:
            issues.append({"code": "empty", "severity": "error", "message": "PDF 没有任何页面"})
            valid = False
        elif page_count and not per_page_chars:
            if not any(i["code"] == "text_extract_failed" for i in issues):
                issues.append({"code": "no_text", "severity": "warning",
                               "message": "未提取到文字内容（可能是扫描件或图片型 PDF）"})
        elif page_count and sum(per_page_chars) == 0:
            issues.append({"code": "no_text", "severity": "warning",
                           "message": "未提取到文字内容（可能是扫描件或图片型 PDF）"})

    outline = {
        "kind": "pdf",
        "pages": [
            {"index": i + 1, "chars": per_page_chars[i] if i < len(per_page_chars) else None,
             "preview": page_previews[i] if i < len(page_previews) else ""}
            for i in range(page_count or 0)
        ],
    }
    stats = {
        "pages": page_count,
        "encrypted": encrypted,
        "total_text_chars": sum(per_page_chars),
        "page_text_lengths": per_page_chars,
        "metadata": metadata,
        "has_text": sum(per_page_chars) > 0,
    }
    return {
        "valid": valid, "kind": "pdf", "pages": page_count, "encrypted": encrypted,
        "accessible": accessible, "metadata": metadata,
        "page_sizes": page_sizes[:50],
        "page_text_lengths": per_page_chars,
        "total_text_chars": sum(per_page_chars),
        "outline": outline, "stats": stats, "issues": issues,
        "warnings": sum(1 for i in issues if i["severity"] == "warning"),
        "errors": sum(1 for i in issues if i["severity"] == "error"),
    }
