"""可选的 PDF 转换：调用本机已安装的 LibreOffice（soffice）无头模式。

未安装 LibreOffice 时不会崩溃：doctor 会明确报告未安装，convert_to_pdf 抛出
带 libreoffice_not_found 错误码的 EngineError，由 CLI / Web 如实提示。
"""
from __future__ import annotations

import os
import platform
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .util import EngineError, ValidationError

PDFABLE_EXT = (".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".odt", ".ods", ".odp", ".csv", ".txt")


def find_soffice() -> Optional[str]:
    """按常见路径查找 LibreOffice 可执行文件。"""
    env = os.environ.get("OAP_SOFFICE")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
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
    for c in candidates:
        if Path(c).exists():
            return c
    return None


def _soffice_version(path: str) -> Optional[str]:
    try:
        out = subprocess.run([path, "--version"], capture_output=True, text=True, timeout=15)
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
            "note": "未检测到 LibreOffice（soffice）。安装 LibreOffice 后即可把 Word / Excel / PPT 批量转换为 PDF；其余功能不受影响。",
        }
    return {
        "available": True,
        "path": exe,
        "version": _soffice_version(exe),
        "note": "已检测到 LibreOffice，可使用批量 PDF 转换。",
    }


def convert_to_pdf(inputs: "Sequence[str | Path] | str | Path", out_dir: "str | Path",
                   timeout: int = 240, soffice: Optional[str] = None) -> Dict[str, Any]:
    """调用 soffice --headless --convert-to pdf 批量转换。"""
    status = get_libreoffice_status()
    exe = soffice or status["path"]
    if not exe:
        raise EngineError(
            "libreoffice_not_found",
            "未检测到 LibreOffice（soffice），无法转换为 PDF。请先安装 LibreOffice（https://www.libreoffice.org/），"
            "或在环境变量 OAP_SOFFICE 中指定 soffice 可执行文件路径。其余 Word / Excel / PPT 功能不受影响。",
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
                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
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
