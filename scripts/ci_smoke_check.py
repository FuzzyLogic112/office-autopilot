#!/usr/bin/env python3
"""CI 冒烟校验（OfficeAutoPilot v2.0.0）。

用法：
    python scripts/ci_smoke_check.py doctor doctor.json
    python scripts/ci_smoke_check.py convert convert.json "<路径或留空使用 primary_output>" "录用通知书"

说明：
- doctor 模式检查冻结版环境自检 JSON：内置 LibreOffice、内置中文字体、版本、离线零 AI、PDF 工具箱。
- convert 模式检查 `docs convert --to pdf --json` 输出的 RunReport JSON：status=success、产物 PDF 存在、
  且用 pypdf 提取的文字（忽略空白字符后）包含期望中文文本。
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path


def check_doctor(path: Path) -> int:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    problems: list[str] = []
    if data.get("version") != "2.0.0":
        problems.append(f"version != 2.0.0: {data.get('version')}")
    if data.get("ai_enabled") is not False or data.get("offline_mode") is not True:
        problems.append("offline_mode/ai_enabled mismatch")
    if not data.get("libreoffice_available"):
        problems.append("libreoffice_available is false")
    if not data.get("libreoffice_bundled"):
        problems.append("libreoffice_bundled is false (portable LibreOffice not found)")
    if not data.get("cjk_font_bundled"):
        problems.append("cjk_font_bundled is false (bundled wqy-zenhei.ttc not found)")
    if not data.get("pdf_toolbox"):
        problems.append("pdf_toolbox missing/false")
    if problems:
        print("DOCTOR_SMOKE_FAIL: " + "; ".join(problems), file=sys.stderr)
        return 1
    print(f"DOCTOR_SMOKE_OK version={data['version']} lo={data.get('libreoffice_path')} font={data.get('cjk_font')}")
    return 0


def _normalize_ws(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def check_convert(report_path: Path, pdf_override: str, expected: str) -> int:
    data = json.loads(report_path.read_text(encoding="utf-8-sig"))
    problems: list[str] = []
    if data.get("status") not in {"success", "partial_success"}:
        problems.append(f"run status={data.get('status')} error={data.get('error')}")
    primary = pdf_override or data.get("primary_output")
    if not primary:
        problems.append("no primary_output / pdf path")
    pdf = Path(primary) if primary else None
    if pdf is None or not pdf.is_file() or pdf.stat().st_size < 500:
        problems.append(f"PDF output missing or too small: {pdf}")
    else:
        try:
            from pypdf import PdfReader

            reader = PdfReader(str(pdf))
            text = "\n".join((p.extract_text() or "") for p in reader.pages)
            if _normalize_ws(expected) not in _normalize_ws(text):
                problems.append(f"expected text {expected!r} not found in extracted PDF text (normalized)")
        except Exception as exc:  # noqa: BLE001
            problems.append(f"cannot read PDF text: {exc}")
    if problems:
        print("CONVERT_SMOKE_FAIL: " + "; ".join(problems), file=sys.stderr)
        return 1
    print(f"CONVERT_SMOKE_OK pdf={pdf}")
    return 0


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(__doc__)
        return 2
    mode = argv[1]
    if mode == "doctor":
        return check_doctor(Path(argv[2]))
    if mode == "convert":
        pdf_override = argv[3] if len(argv) > 3 else ""
        expected = argv[4] if len(argv) > 4 else "录用通知书"
        return check_convert(Path(argv[2]), pdf_override, expected)
    print(f"unknown mode: {mode}", file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
