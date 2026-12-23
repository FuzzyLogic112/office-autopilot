"""可选的 PDF 转换：优先使用随程序打包的便携版 LibreOffice，其次系统已安装的 LibreOffice。

查找顺序：
1. 环境变量 ``OAP_SOFFICE``（用户显式指定）；
2. 随程序分发的便携版 LibreOffice（``vendor/`` 目录，位于 ``sys._MEIPASS``、
   可执行文件所在目录或仓库根目录下）——开箱即用，无需用户安装任何东西；
3. 系统 PATH / 常见安装路径中的 LibreOffice。

找不到 LibreOffice 时不会崩溃：doctor 会如实报告，convert_to_pdf 抛出带
``libreoffice_not_found`` 错误码的 EngineError，由 CLI / Web 明确提示。
"""
from __future__ import annotations

import os
import platform
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .util import EngineError, ValidationError

PDFABLE_EXT = (".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".odt", ".ods", ".odp", ".csv", ".txt")


def _runtime_base_dirs() -> List[Path]:
    """可能带有 ``vendor/`` 的根目录（按优先级）：_MEIPASS → 可执行文件目录 → 仓库根目录 → OAP_VENDOR_DIR。"""
    dirs: List[Path] = []

    def _add(p: Path) -> None:
        try:
            rp = p.resolve()
        except Exception:
            rp = p
        if rp not in dirs:
            dirs.append(rp)

    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        _add(Path(getattr(sys, "_MEIPASS")))  # type: ignore[arg-type]
    try:
        _add(Path(sys.executable).parent)
    except Exception:
        pass
    _add(Path(__file__).resolve().parent.parent)
    extra = os.environ.get("OAP_VENDOR_DIR")
    if extra:
        _add(Path(extra))
    return dirs


def _bundled_soffice_candidates() -> List[Path]:
    """按当前平台列出内置便携版 LibreOffice 的可执行文件候选路径。"""
    system = platform.system()
    if system == "Windows":
        rels = [
            "vendor/libreoffice/program/soffice.exe",
            "vendor/libreoffice/soffice.exe",
            "vendor/LibreOfficePortable/App/libreoffice/program/soffice.exe",
            "vendor/LibreOfficePortable/App/LibreOffice/program/soffice.exe",
        ]
    elif system == "Darwin":
        rels = [
            "vendor/LibreOffice.app/Contents/MacOS/soffice",
            "vendor/libreoffice/LibreOffice.app/Contents/MacOS/soffice",
        ]
    else:
        rels = [
            "vendor/libreoffice/program/soffice",
            "vendor/libreoffice/soffice",
            "vendor/LibreOffice.AppImage",
            "vendor/libreoffice/LibreOffice.AppImage",
        ]
    out: List[Path] = []
    for base in _runtime_base_dirs():
        for rel in rels:
            p = base / rel
            try:
                if p.is_file():
                    out.append(p)
            except OSError:
                continue
    return out


def _system_soffice_candidates() -> List[str]:
    system = platform.system()
    candidates: List[str] = []
    if system == "Darwin":
        candidates += [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            str(Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"),
        ]
    elif system == "Windows":
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            candidates.append(str(Path(base) / "LibreOffice" / "program" / "soffice.exe"))
    else:
        candidates += ["/usr/bin/libreoffice", "/usr/bin/soffice", "/usr/local/bin/soffice",
                       "/snap/bin/libreoffice", "/opt/libreoffice/program/soffice"]
    return candidates


def _soffice_env(exe: str) -> Dict[str, str]:
    """为便携版 LibreOffice 准备运行环境（Linux 下附加随包依赖库目录，AppImage 自动解压运行）。"""
    env = os.environ.copy()
    exe_path = Path(exe)
    if platform.system() == "Linux":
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
    return env


def find_soffice_info() -> Dict[str, Any]:
    """返回 ``{path, source, bundled}``：source 为 env / bundled / system / None。"""
    env = os.environ.get("OAP_SOFFICE")
    if env and Path(env).exists():
        p = Path(env)
        try:
            p = p.resolve()
        except Exception:
            pass
        return {"path": str(p), "source": "env", "bundled": False}
    bundled = _bundled_soffice_candidates()
    if bundled:
        return {"path": str(bundled[0]), "source": "bundled", "bundled": True}
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return {"path": found, "source": "system", "bundled": False}
    for c in _system_soffice_candidates():
        if Path(c).exists():
            return {"path": c, "source": "system", "bundled": False}
    return {"path": None, "source": None, "bundled": False}


def find_soffice() -> Optional[str]:
    """按「环境变量 → 内置便携版 → 系统安装」顺序查找 LibreOffice 可执行文件。"""
    return find_soffice_info().get("path")


def _soffice_source(exe: str) -> str:
    env = os.environ.get("OAP_SOFFICE")
    if env:
        try:
            if Path(exe).resolve() == Path(env).resolve():
                return "env"
        except Exception:
            pass
    try:
        exe_p = Path(exe).resolve()
    except Exception:
        exe_p = Path(exe)
    for p in _bundled_soffice_candidates():
        try:
            if p.resolve() == exe_p:
                return "bundled"
        except Exception:
            continue
    return "system"


def _soffice_version(path: str) -> Optional[str]:
    try:
        out = subprocess.run([path, "--version"], capture_output=True, text=True, timeout=15,
                             env=_soffice_env(path))
        text = (out.stdout or out.stderr or "").strip().splitlines()
        return text[0].strip() if text else None
    except Exception:
        return None


def get_libreoffice_status() -> Dict[str, Any]:
    exe = find_soffice()
    if not exe:
        return {
            "available": False,
            "path": None,
            "version": None,
            "source": None,
            "bundled": False,
            "note": "未检测到内置或系统 LibreOffice（soffice）：仅「Word / Excel / PPT → PDF 转换」需要它，"
                    "其余全部功能（含 PDF 工具箱）均不受影响。",
        }
    source = _soffice_source(exe)
    bundled = source == "bundled"
    if bundled:
        note = "已使用随程序内置的便携版 LibreOffice，无需安装即可把 Word / Excel / PPT 批量转换为 PDF。"
    elif source == "env":
        note = "已通过环境变量 OAP_SOFFICE 指定 LibreOffice，可使用批量 PDF 转换。"
    else:
        note = "已检测到系统安装的 LibreOffice，可使用批量 PDF 转换。"
    return {
        "available": True,
        "path": exe,
        "version": _soffice_version(exe),
        "source": source,
        "bundled": bundled,
        "note": note,
    }


def convert_to_pdf(inputs: "Sequence[str | Path] | str | Path", out_dir: "str | Path",
                   timeout: int = 240, soffice: Optional[str] = None) -> Dict[str, Any]:
    """调用 soffice --headless --convert-to pdf 批量转换。"""
    status = get_libreoffice_status()
    exe = soffice or status["path"]
    if not exe:
        raise EngineError(
            "libreoffice_not_found",
            "未检测到内置或系统 LibreOffice（soffice），无法转换为 PDF。请使用包含便携版 LibreOffice 的完整安装包，"
            "或安装 LibreOffice / 在环境变量 OAP_SOFFICE 中指定 soffice 可执行文件路径。"
            "其余 Word / Excel / PPT 功能不受影响。",
        )
    if isinstance(inputs, (str, Path)):
        inputs = [inputs]
    paths = [Path(p) for p in inputs]
    if not paths:
        raise ValidationError("请至少选择一个要转换的文件", code="no_inputs")
    for p in paths:
        if not p.exists():
            raise ValidationError(f"文件不存在：{p.name}", code="file_not_found")
        if p.suffix.lower() not in PDFABLE_EXT:
            raise ValidationError(f"不支持转换为 PDF 的文件类型：{p.name}", code="unsupported_file_type")

    try:
        if Path(exe).exists():
            exe = str(Path(exe).resolve())
    except Exception:
        pass
    proc_env = _soffice_env(exe)

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    results: List[Dict[str, Any]] = []
    profile_dir = Path(tempfile.mkdtemp(prefix="oap_lo_profile_"))
    try:
        for p in paths:
            target = out / (p.stem + ".pdf")
            if target.exists():
                # 已存在同名输出：先删除，转换后再检查，避免误判为新产物
                try:
                    target.unlink()
                except OSError:
                    pass
            cmd = [
                exe,
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--headless", "--norestore", "--nologo", "--nodefault",
                "--convert-to", "pdf", "--outdir", str(out), str(p),
            ]
            ok = False
            err = ""
            try:
                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=proc_env)
                if target.exists() and target.stat().st_size > 0:
                    ok = True
                else:
                    err = (proc.stderr or proc.stdout or f"退出码 {proc.returncode}").strip()[:500]
            except subprocess.TimeoutExpired:
                err = f"转换超时（>{timeout} 秒）"
            except Exception as exc:  # noqa: BLE001
                err = str(exc)
            results.append({
                "input": str(p), "file": p.name,
                "output": str(target) if ok else None,
                "ok": ok, "error": err or None,
            })
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)

    converted = sum(1 for r in results if r["ok"])
    failed = len(results) - converted
    if converted == 0 and failed > 0:
        raise EngineError("pdf_conversion_failed", f"PDF 转换失败：{results[0].get('error') or '未知错误'}",
                          details=results)
    return {"out_dir": str(out), "converted": converted, "failed": failed, "files": results}
