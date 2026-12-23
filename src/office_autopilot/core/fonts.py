from __future__ import annotations

from functools import lru_cache
from pathlib import Path

from office_autopilot import runtime

CJK_FONT_CANDIDATES: tuple[str, ...] = (
    "WenQuanYi Zen Hei",
    "Microsoft YaHei",
    "SimHei",
    "SimSun",
    "DengXian",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "PingFang SC",
    "AR PL UMing CN",
)


@lru_cache(maxsize=1)
def get_bundled_font_path() -> Path | None:
    """随程序分发的文泉驿正黑字体路径（如存在）。"""
    return runtime.get_bundled_font_path("wqy-zenhei.ttc")


@lru_cache(maxsize=1)
def register_bundled_cjk_font() -> str | None:
    """把内置 wqy-zenhei.ttc 注册进 matplotlib 字体表，返回字体族名。"""
    path = get_bundled_font_path()
    if path is None:
        return None
    try:
        from matplotlib import font_manager

        font_manager.fontManager.addfont(str(path))
        try:
            from matplotlib.ft2font import FT2Font

            return FT2Font(str(path)).family_name
        except Exception:
            return "WenQuanYi Zen Hei"
    except Exception:
        return None


@lru_cache(maxsize=1)
def detect_cjk_font() -> str | None:
    bundled_name = register_bundled_cjk_font()
    try:
        from matplotlib import font_manager

        available = {f.name for f in font_manager.fontManager.ttflist}
        if bundled_name and bundled_name in available:
            return bundled_name
        for name in CJK_FONT_CANDIDATES:
            if name in available:
                return name
        for name in available:
            lower = name.lower()
            if any(tag in lower for tag in ("wqy", "yahei", "simhei", "simsun", "noto sans cjk", "pingfang", "han sans", "wenquanyi")):
                return name
    except Exception:
        return bundled_name
    return bundled_name


def cjk_font_info() -> dict[str, object]:
    name = detect_cjk_font()
    path = get_bundled_font_path()
    bundled = bool(path and name == register_bundled_cjk_font())
    return {"name": name, "bundled": bundled, "bundled_path": str(path) if path else None}


def configure_matplotlib_cjk() -> str | None:
    font = detect_cjk_font()
    try:
        import matplotlib

        matplotlib.use("Agg", force=False)
        import matplotlib.pyplot as plt

        if font:
            plt.rcParams["font.sans-serif"] = [font, "DejaVu Sans"]
        plt.rcParams["axes.unicode_minus"] = False
    except Exception:
        return font
    return font
