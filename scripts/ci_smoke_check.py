#!/usr/bin/env python3
"""CI 冒烟测试断言辅助。

用法：
    python scripts/ci_smoke_check.py doctor doctor.json
    python scripts/ci_smoke_check.py convert convert.json out.pdf 期望文字

doctor 会断言：必需依赖就绪、内置字体已启用（bundled）、内置便携版 LibreOffice 已启用。
convert 会断言：convert-pdf 成功，输出 PDF 存在且可提取到指定中文文字。
"""
from __future__ import annotations

import json
import sys
from pathlib import Path


def check_doctor(json_path: str) -> None:
    raw = Path(json_path).read_text(encoding="utf-8-sig")
    d = json.loads(raw)
    assert d.get("ok") is True, f"doctor ok != true: {raw[:500]}"
    data = d["data"]
    assert data.get("all_required_ok") is True, data.get("optional_missing")
    assert data.get("zero_ai") is True
    lo = data.get("libreoffice") or {}
    assert lo.get("available") is True, lo
    assert lo.get("bundled") is True and lo.get("source") == "bundled", lo
    f = (data.get("pdf") or {}).get("watermark_font") or {}
    assert f.get("embedded") is True, f
    assert f.get("bundled") is True and f.get("source") == "bundled", f
    print("doctor OK: LibreOffice =", lo.get("path"), "| font =", f.get("path"))


def check_convert(json_path: str, pdf_path: str, needle: str) -> None:
    raw = Path(json_path).read_text(encoding="utf-8-sig")
    d = json.loads(raw)
    assert d.get("ok") is True, f"convert-pdf ok != true: {raw[:500]}"
    data = d["data"]
    assert data.get("converted") == 1 and data.get("failed") == 0, data
    p = Path(pdf_path)
    assert p.exists() and p.stat().st_size > 1000, f"PDF missing or too small: {p}"
    from pypdf import PdfReader

    text = PdfReader(str(p)).pages[0].extract_text() or ""
    # Some LibreOffice/font combinations insert spaces between CJK glyphs
    # (e.g. "录 用 通 知 书"); compare after stripping all whitespace.
    compact_text = "".join(text.split())
    compact_needle = "".join(needle.split())
    assert compact_needle in compact_text, f"expected text {needle!r} not found in PDF: {text[:200]!r}"
    print("convert-pdf OK:", p.name, p.stat().st_size, "bytes; Chinese text extracted")


def main() -> int:
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    cmd = sys.argv[1]
    if cmd == "doctor":
        check_doctor(sys.argv[2])
    elif cmd == "convert":
        if len(sys.argv) < 5:
            print(__doc__)
            return 2
        check_convert(sys.argv[2], sys.argv[3], sys.argv[4])
    else:
        print(f"unknown command: {cmd}")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
