from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as _xml_escape

import pypdfium2 as pdfium
from PIL import Image

from office_autopilot import runtime
from office_autopilot.config import AppConfig, get_config
from office_autopilot.core.fonts import cjk_font_info, detect_cjk_font, get_bundled_font_path
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.common import FileResult, RunReport, WarningItem, utc_now_iso
from office_autopilot.models.docs import ConvertParams

_SOFFICE_LOCK = threading.Lock()

# macOS headless LibreOffice 常见的中文字体名（Windows / Office 文档常用）
_DARWIN_CJK_FONT_SUBSTITUTES = (
    "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "NSimSun", "新宋体",
    "SimHei", "黑体", "DengXian", "等线", "KaiTi", "楷体", "FangSong", "仿宋",
    "Microsoft JhengHei", "微软正黑体",
)
_CJK_FONT_FAMILY = "WenQuanYi Zen Hei"

_WINDOWS_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path(r"C:\Program Files\LibreOffice\program\soffice.com"),
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.com"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
)

_MACOS_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    Path("/opt/homebrew/bin/soffice"),
    Path("/usr/local/bin/soffice"),
)

_LINUX_SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path("/usr/bin/soffice"),
    Path("/usr/bin/libreoffice"),
    Path("/snap/bin/libreoffice"),
    Path("/opt/libreoffice/program/soffice"),
)


def detect_libreoffice(configured_path: str | None = None) -> Path | None:
    if configured_path:
        p = Path(configured_path)
        if p.is_file():
            return p
    for env_name in ("OFFICEAUTOPILOT_SOFFICE_PATH", "OAP_SOFFICE"):
        env_p = os.environ.get(env_name)
        if env_p and Path(env_p).is_file():
            return Path(env_p)
    # Prioritize bundled portable LibreOffice inside the standalone release folder
    for cand in runtime.get_bundled_libreoffice_candidates():
        try:
            if cand.is_file():
                return cand
        except OSError:
            continue
    for cmd in ("soffice.com", "soffice", "libreoffice"):
        found = shutil.which(cmd)
        if found:
            return Path(found)
    if sys.platform.startswith("win"):
        platform_candidates = _WINDOWS_SOFFICE_CANDIDATES
    elif sys.platform == "darwin":
        platform_candidates = _MACOS_SOFFICE_CANDIDATES
    else:
        platform_candidates = _LINUX_SOFFICE_CANDIDATES
    for cand in platform_candidates:
        if cand.is_file():
            return cand
    return None


def _is_bundled_libreoffice(soffice: Path | None) -> bool:
    if soffice is None:
        return False
    try:
        resolved = soffice.resolve()
    except OSError:
        resolved = soffice
    for cand in runtime.get_bundled_libreoffice_candidates():
        try:
            if cand.resolve() == resolved:
                return True
        except OSError:
            continue
    return False


def _soffice_source(soffice: Path) -> str:
    if _is_bundled_libreoffice(soffice):
        return "bundled"
    for env_name in ("OFFICEAUTOPILOT_SOFFICE_PATH", "OAP_SOFFICE"):
        env_p = os.environ.get(env_name)
        if env_p:
            try:
                if Path(env_p).resolve() == soffice.resolve():
                    return "env"
            except OSError:
                pass
    return "system"


def get_capabilities(config: AppConfig | None = None) -> dict[str, Any]:
    cfg = config or get_config()
    soffice = detect_libreoffice(cfg.soffice_path)
    cjk_font = detect_cjk_font()
    font_info = cjk_font_info()
    source = _soffice_source(soffice) if soffice else None
    return {
        "app_name": "OfficeAutoPilot",
        "version": _app_version(),
        "python_version": sys.version.split()[0],
        "libreoffice_available": soffice is not None,
        "libreoffice_bundled": _is_bundled_libreoffice(soffice),
        "libreoffice_source": source,
        "libreoffice_path": str(soffice) if soffice else None,
        "cjk_font": cjk_font,
        "cjk_font_bundled": bool(font_info.get("bundled")),
        "cjk_font_path": font_info.get("bundled_path"),
        "pdf_toolbox": True,
        "pdf_renderer": "pypdfium2",
        "ai_enabled": False,
        "offline_mode": True,
        "standalone_bundle": runtime.is_frozen(),
        "supported_formats": ["xlsx", "csv", "docx", "pptx", "pdf", "png"]
        + (["doc", "xls", "ppt"] if soffice else []),
    }


def _app_version() -> str:
    try:
        from office_autopilot import __version__

        return __version__
    except Exception:
        return "2.0.0"


def _path_to_file_uri(path: Path) -> str:
    return path.resolve().as_uri()


def _soffice_env(exe: str) -> dict[str, str]:
    """为便携版 LibreOffice 准备运行环境（Linux 下附加随包依赖库目录，AppImage 自动解压运行，附带内置字体目录）。"""
    env = os.environ.copy()
    exe_path = Path(exe)
    if sys.platform.startswith("linux"):
        prog = exe_path.parent
        lo_root = prog.parent if prog.name == "program" else prog
        lib_dirs = [lo_root / "lib", prog]
        extra = os.pathsep.join(str(d) for d in lib_dirs if d.is_dir())
        if extra:
            old = env.get("LD_LIBRARY_PATH", "")
            env["LD_LIBRARY_PATH"] = extra + ((os.pathsep + old) if old else "")
    if exe.lower().endswith(".appimage"):
        env.setdefault("APPIMAGE_EXTRACT_AND_RUN", "1")
        env.setdefault("APPIMAGE_EXTRACT_AND_RUN_TMPDIR", tempfile.gettempdir())
    # 让 LibreOffice 能找到随包字体（文泉驿正黑）与自身 share/fonts
    font_dirs: list[str] = []
    bundled_font = get_bundled_font_path()
    if bundled_font is not None:
        font_dirs.append(str(bundled_font.parent))
    if exe_path.parent.name == "program":
        lo_root = exe_path.parent.parent
        for cand in (lo_root / "share" / "fonts" / "truetype", lo_root / "share" / "fonts"):
            if cand.is_dir():
                font_dirs.append(str(cand))
    if font_dirs:
        fp = os.pathsep.join(font_dirs)
        env.setdefault("SAL_FONTPATH", fp)
        env.setdefault("SAL_PRIVATE_FONTPATH", fp)
    return env


def _darwin_font_dirs(exe: str) -> list[Path]:
    """macOS 下让 headless LibreOffice 能找到内置字体与系统字体的目录列表。"""
    dirs: list[Path] = []

    def _add(p: Path) -> None:
        try:
            rp = p.resolve()
        except Exception:
            rp = p
        if rp.is_dir() and rp not in dirs:
            dirs.append(rp)

    exe_p = Path(exe)
    # LibreOffice.app/Contents/MacOS/soffice -> Contents/Resources/fonts/truetype
    _add(exe_p.parent.parent / "Resources" / "fonts" / "truetype")
    _add(exe_p.parent.parent / "Resources" / "fonts")
    # vendor/libreoffice/program/soffice -> vendor/libreoffice/share/fonts/truetype
    _add(exe_p.parent.parent / "share" / "fonts" / "truetype")
    _add(exe_p.parent.parent / "share" / "fonts")
    bundled_font = get_bundled_font_path()
    if bundled_font is not None:
        _add(bundled_font.parent)
    for c in (
        "/System/Library/Fonts",
        "/System/Library/Fonts/Supplemental",
        "/Library/Fonts",
        str(Path.home() / "Library" / "Fonts"),
    ):
        _add(Path(c))
    return dirs


def _prepare_lo_font_profile(profile_dir: Path, env: dict[str, str], exe: str) -> None:
    """macOS：把常见中文字体强制替换为内置文泉驿正黑并配置 fontconfig。

    背景：macOS 上 LibreOffice headless 对缺失的 Microsoft YaHei 等字体会回退到系统字体，
    部分系统粗体字体的 PDF ToUnicode 映射异常（例如“录用通知书”被提取为“录 录 录 录 录”）。
    这里在每次转换的临时用户配置中写入字体替换表，并生成临时 fontconfig，
    确保常规体与粗体标题都稳定使用随包内置的 WenQuanYi Zen Hei（与 Linux 行为一致）。
    """
    if sys.platform != "darwin":
        return
    try:
        user_dir = profile_dir / "user"
        user_dir.mkdir(parents=True, exist_ok=True)
        items = [
            '<item oor:path="/org.openoffice.Office.Common/Font/Substitution">'
            '<prop oor:name="Replacement" oor:op="fuse"><value>true</value></prop></item>'
        ]
        for i, fam in enumerate(_DARWIN_CJK_FONT_SUBSTITUTES):
            items.append(
                '<item oor:path="/org.openoffice.Office.Common/Font/Substitution/FontPairs">'
                f'<node oor:name="_{i}" oor:op="replace">'
                '<prop oor:name="Always" oor:op="fuse"><value>true</value></prop>'
                '<prop oor:name="OnScreenOnly" oor:op="fuse"><value>false</value></prop>'
                f'<prop oor:name="ReplaceFont" oor:op="fuse"><value>{_xml_escape(fam)}</value></prop>'
                f'<prop oor:name="SubstituteFont" oor:op="fuse"><value>{_xml_escape(_CJK_FONT_FAMILY)}</value></prop>'
                "</node></item>"
            )
        xcu = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
            'xmlns:xs="http://www.w3.org/2001/XMLSchema" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
            + "\n".join(items) + "\n</oor:items>\n"
        )
        (user_dir / "registrymodifications.xcu").write_text(xcu, encoding="utf-8")

        dirs = _darwin_font_dirs(exe)
        if not dirs:
            return
        cache = profile_dir / "fontconfig-cache"
        cache.mkdir(parents=True, exist_ok=True)
        parts = [
            '<?xml version="1.0"?>',
            '<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">',
            "<fontconfig>",
        ]
        for d in dirs:
            parts.append(f"  <dir>{_xml_escape(str(d))}</dir>")
        parts.append(f"  <cachedir>{_xml_escape(str(cache))}</cachedir>")
        for fam in _DARWIN_CJK_FONT_SUBSTITUTES:
            parts.append(
                '  <match target="pattern">'
                f'<test qual="any" name="family"><string>{_xml_escape(fam)}</string></test>'
                f'<edit name="family" mode="assign" binding="strong"><string>{_xml_escape(_CJK_FONT_FAMILY)}</string></edit>'
                "</match>"
            )
        parts.append("</fontconfig>")
        conf_path = profile_dir / "fonts.conf"
        conf_path.write_text("\n".join(parts) + "\n", encoding="utf-8")
        env["FONTCONFIG_FILE"] = str(conf_path)
        env["FONTCONFIG_PATH"] = str(profile_dir)
        bundled_dirs = [
            str(d)
            for d in dirs
            if "LibreOffice" in str(d) or "libreoffice" in str(d) or "assets" in str(d) or "resources" in str(d)
        ]
        if bundled_dirs:
            fp = os.pathsep.join(bundled_dirs)
            env["SAL_FONTPATH"] = fp
            env["SAL_PRIVATE_FONTPATH"] = fp
    except Exception:
        # 字体增强失败不影响主流程，照常尝试转换
        pass


def convert_via_libreoffice(
    src: Path,
    out_dir: Path,
    target_format: str = "pdf",
    soffice_path: Path | None = None,
    timeout_seconds: int = 240,
) -> Path:
    src = Path(src).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice = soffice_path or detect_libreoffice()
    if soffice is None:
        raise RuntimeError(
            "未检测到 LibreOffice（soffice），无法执行 Office 格式转换。"
            "请使用内置便携版 LibreOffice 的安装包，或安装 LibreOffice / 设置环境变量 OFFICEAUTOPILOT_SOFFICE_PATH。"
        )

    with _SOFFICE_LOCK:
        with tempfile.TemporaryDirectory(prefix="officeautopilot_lo_") as prof_dir:
            profile_dir = Path(prof_dir)
            profile_uri = _path_to_file_uri(profile_dir)
            proc_env = _soffice_env(str(soffice))
            _prepare_lo_font_profile(profile_dir, proc_env, str(soffice))
            cmd = [
                str(soffice),
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                "--convert-to",
                target_format,
                "--outdir",
                str(out_dir),
                str(src),
            ]
            run_kwargs: dict[str, Any] = {
                "capture_output": True,
                "text": True,
                "timeout": timeout_seconds,
                "check": False,
                "env": proc_env,
            }
            no_window = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            if no_window:
                run_kwargs["creationflags"] = no_window
            proc = subprocess.run(cmd, **run_kwargs)
            if proc.returncode != 0:
                err_msg = (proc.stderr or proc.stdout or "").strip()
                raise RuntimeError(f"LibreOffice 转换失败（退出码 {proc.returncode}）：{err_msg}")

    expected = out_dir / f"{src.stem}.{target_format}"
    if expected.is_file():
        return expected
    # Fallback: locate newly produced file with matching extension
    matches = sorted(out_dir.glob(f"{src.stem}*.{target_format}"), key=lambda p: p.stat().st_mtime, reverse=True)
    if matches:
        return matches[0]
    raise RuntimeError(f"LibreOffice 执行完成但未找到输出文件：{expected.name}")


def convert_to_pdf_via_libreoffice(
    src: Path,
    out_dir: Path,
    soffice_path: Path | None = None,
) -> Path:
    return convert_via_libreoffice(src, out_dir, target_format="pdf", soffice_path=soffice_path)


def render_pdf_to_pngs(
    pdf_path: Path,
    out_dir: Path,
    *,
    dpi: int = 200,
    stitch_long_image: bool = False,
    prefix: str | None = None,
) -> list[Path]:
    pdf_path = Path(pdf_path).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = prefix or pdf_path.stem
    scale = dpi / 72.0

    doc = pdfium.PdfDocument(str(pdf_path))
    rendered_paths: list[Path] = []
    pil_images: list[Image.Image] = []
    try:
        page_count = len(doc)
        for i in range(page_count):
            page = doc[i]
            bitmap = page.render(scale=scale)
            pil_img = bitmap.to_pil().convert("RGB")
            page_path = out_dir / f"{stem}_page_{i + 1:03d}.png"
            pil_img.save(page_path, format="PNG")
            rendered_paths.append(page_path)
            if stitch_long_image:
                pil_images.append(pil_img)
            else:
                pil_img.close()
            page.close()
    finally:
        doc.close()

    if stitch_long_image and pil_images:
        max_w = max(im.width for im in pil_images)
        total_h = sum(im.height for im in pil_images)
        canvas = Image.new("RGB", (max_w, total_h), color=(255, 255, 255))
        y_offset = 0
        for im in pil_images:
            x_offset = (max_w - im.width) // 2
            canvas.paste(im, (x_offset, y_offset))
            y_offset += im.height
            im.close()
        long_path = out_dir / f"{stem}_long_image.png"
        canvas.save(long_path, format="PNG")
        canvas.close()
        rendered_paths.append(long_path)

    return rendered_paths


def convert_documents(
    files: list[Path],
    params: ConvertParams,
    sandbox: RunSandbox,
    soffice_override: Path | None = None,
) -> RunReport:
    t0 = time.perf_counter()
    soffice = soffice_override or detect_libreoffice()
    warnings: list[WarningItem] = []
    file_results: list[FileResult] = []
    outputs: list[Path] = []

    needs_lo = any(
        not (Path(f).suffix.lower() == ".pdf" and params.target_format in {"pdf", "png", "long_png"})
        for f in files
    )
    if needs_lo and soffice is None:
        msg = "当前环境未检测到 LibreOffice，无法执行 Office 文档转换（PDF 转 PNG / PDF→PDF 仍可直接使用）。"
        report = RunReport(
            run_id=sandbox.run_id,
            action="docs.convert",
            status="failed",
            finished_at=utc_now_iso(),
            duration_ms=int((time.perf_counter() - t0) * 1000),
            params=params.model_dump(),
            error=msg,
        )
        sandbox.save_report(report)
        return report

    used_prefixes: set[str] = set()

    for fpath in files:
        fpath = Path(fpath)
        ext = fpath.suffix.lower()
        try:
            if ext == ".pdf" and params.target_format == "pdf":
                dest = sandbox.unique_output_path(fpath.name)
                shutil.copy2(fpath, dest)
                outputs.append(dest)
                warnings.append(
                    WarningItem(
                        code="PDF_PASSTHROUGH",
                        message=f"文件 {fpath.name} 已是 PDF，无需转换，已直接复制到输出目录",
                        file=fpath.name,
                    )
                )
                file_results.append(FileResult(input_name=fpath.name, status="success", output_path=str(dest), meta={"copied": True}))
            elif params.target_format in {"png", "long_png"}:
                if ext == ".pdf":
                    pdf_src = fpath
                else:
                    pdf_src = convert_to_pdf_via_libreoffice(fpath, sandbox.temp_dir, soffice_path=soffice)
                stitch = params.target_format == "long_png"
                base_prefix = RunSandbox.sanitize_filename(fpath.stem, default="doc")
                prefix = base_prefix
                if prefix in used_prefixes:
                    ext_tag = ext.lstrip(".") or "file"
                    prefix = f"{base_prefix}_{ext_tag}"
                    idx_p = 2
                    while prefix in used_prefixes:
                        prefix = f"{base_prefix}_{ext_tag}_{idx_p}"
                        idx_p += 1
                used_prefixes.add(prefix)
                imgs = render_pdf_to_pngs(
                    pdf_src,
                    sandbox.outputs_dir,
                    dpi=params.dpi,
                    stitch_long_image=stitch,
                    prefix=prefix,
                )
                if stitch and imgs:
                    long_file = imgs[-1]
                    outputs.append(long_file)
                    # Also keep individual pages in outputs list after primary
                    outputs.extend(imgs[:-1])
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(long_file),
                            meta={"pages": len(imgs) - 1},
                        )
                    )
                else:
                    outputs.extend(imgs)
                    file_results.append(
                        FileResult(
                            input_name=fpath.name,
                            status="success",
                            output_path=str(imgs[0]) if imgs else None,
                            meta={"pages": len(imgs)},
                        )
                    )
            else:
                converted = convert_via_libreoffice(
                    fpath,
                    sandbox.temp_dir,
                    target_format=params.target_format,
                    soffice_path=soffice,
                )
                final_dest = sandbox.unique_output_path(converted.name)
                shutil.move(str(converted), str(final_dest))
                outputs.append(final_dest)
                file_results.append(FileResult(input_name=fpath.name, status="success", output_path=str(final_dest)))
        except Exception as exc:
            file_results.append(FileResult(input_name=fpath.name, status="failed", error=str(exc)))
            warnings.append(WarningItem(code="CONVERT_FAILED", message=f"文件 {fpath.name} 转换失败：{exc}", file=fpath.name))

    success_cnt = sum(1 for fr in file_results if fr.status == "success")
    failed_cnt = sum(1 for fr in file_results if fr.status == "failed")
    if success_cnt == 0:
        status = "failed"
    elif failed_cnt > 0:
        status = "partial_success"
    else:
        status = "success"

    primary: Path | None = outputs[0] if outputs else None
    if params.bundle_zip and len(outputs) > 1:
        bundle = sandbox.create_zip_bundle(outputs, zip_name="converted_outputs.zip")
        outputs.append(bundle)
        primary = bundle

    report = RunReport(
        run_id=sandbox.run_id,
        action="docs.convert",
        status=status,
        finished_at=utc_now_iso(),
        duration_ms=int((time.perf_counter() - t0) * 1000),
        params=params.model_dump(),
        primary_output=str(primary) if primary else None,
        outputs=[str(p) for p in outputs],
        files=file_results,
        warnings=warnings,
        metrics={"converted_files": success_cnt, "failed_files": failed_cnt},
        error=None if success_cnt > 0 else "所有输入文件均转换失败",
    )
    sandbox.save_report(report)
    return report
