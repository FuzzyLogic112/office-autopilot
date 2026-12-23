import datetime as dt
import os
from pathlib import Path

import pytest

from engine import util
from engine.util import (
    AtomicBatch,
    AtomicDir,
    EngineError,
    ValidationError,
    display_width,
    ensure_within,
    format_value,
    human_size,
    safe_filename,
    safe_stem,
    to_number,
    unique_name,
    zip_files,
)


def test_format_value_variants():
    assert format_value(None) == ""
    assert format_value(True) == "是"
    assert format_value(False) == "否"
    assert format_value(3) == "3"
    assert format_value(3.0) == "3"
    assert format_value(3.50) == "3.5"
    assert format_value(float("nan")) == ""
    assert format_value(dt.date(2026, 1, 5)) == "2026-01-05"
    assert format_value(dt.datetime(2026, 1, 5, 0, 0)) == "2026-01-05"
    assert format_value(dt.datetime(2026, 1, 5, 9, 30)) == "2026-01-05 09:30"
    assert format_value("  你好  ") == "你好"


def test_to_number():
    assert to_number(5) == 5.0
    assert to_number("1,234.50") == 1234.5
    assert to_number("¥1,200") == 1200.0
    assert to_number("￥ 3 000") == 3000.0
    assert to_number("12.5%") == pytest.approx(0.125)
    assert to_number("abc") is None
    assert to_number("") is None
    assert to_number(None) is None
    assert to_number(True) is None
    assert to_number("１２３") == 123.0  # 全角数字


def test_safe_filename_and_stem():
    assert safe_filename('a/b\\c:d*e?f"g<h>i|j') == "a_b_c_d_e_f_g_h_i_j"
    assert safe_filename("  合同:2026  ", "x") == "合同_2026"
    assert safe_filename("", "回退") == "回退"
    assert safe_filename("...") == "未命名"
    long = "很长的名字" * 40 + ".docx"
    out = safe_filename(long)
    assert len(out) <= 120 and out.endswith(".docx")
    assert safe_stem("测试" * 50, "x", 20) == "测试" * 10


def test_display_width_and_unique_name():
    assert display_width("abc") == 3
    assert display_width("中文") == 4
    used = set()
    assert unique_name(used, "a.docx") == "a.docx"
    used.add("a.docx")
    assert unique_name(used, "a.docx") == "a_2.docx"
    used.add("a_2.docx")
    assert unique_name(used, "a.docx") == "a_3.docx"


def test_human_size_and_zip(tmp_path):
    assert human_size(500) == "500 B"
    assert human_size(2048) == "2.0 KB"
    f1 = tmp_path / "a.txt"
    f2 = tmp_path / "b.txt"
    f1.write_text("hello", encoding="utf-8")
    f2.write_text("world", encoding="utf-8")
    zp = zip_files([f1, f2], tmp_path / "out" / "pkg.zip")
    assert zp.exists()
    import zipfile

    with zipfile.ZipFile(zp) as zf:
        assert sorted(zf.namelist()) == ["a.txt", "b.txt"]
        assert zf.read("a.txt") == b"hello"


def test_atomic_dir_commit_and_abort(tmp_path):
    dest = tmp_path / "dest"
    stage = AtomicDir()
    p1 = stage.path("x.txt")
    p2 = stage.path("sub", "y.txt")
    p1.write_text("1", encoding="utf-8")
    p2.write_text("2", encoding="utf-8")
    assert not dest.exists()
    moved = stage.commit(dest)
    assert len(moved) == 2
    assert (dest / "x.txt").read_text() == "1"
    assert (dest / "sub" / "y.txt").read_text() == "2"
    assert not stage.root.exists()

    stage2 = AtomicDir()
    stage2.path("z.txt").write_text("z", encoding="utf-8")
    with pytest.raises(RuntimeError):
        with stage2:
            raise RuntimeError("boom")
    assert not stage2.root.exists()
    assert not (dest / "z.txt").exists()


def test_atomic_batch_commit_and_rollback(tmp_path):
    a = tmp_path / "a.txt"
    b = tmp_path / "b.txt"
    a.write_text("original-a", encoding="utf-8")
    b.write_text("original-b", encoding="utf-8")

    with AtomicBatch() as batch:
        sa = batch.stage(a)
        sb = batch.stage(b)
        sa.write_text("new-a", encoding="utf-8")
        sb.write_text("new-b", encoding="utf-8")
        assert a.read_text() == "original-a"  # 提交前原文件不变
        batch.commit()
    assert a.read_text() == "new-a"
    assert b.read_text() == "new-b"

    # 异常时不提交：原始文件保持不变
    with pytest.raises(RuntimeError):
        with AtomicBatch() as batch:
            sa = batch.stage(a)
            sa.write_text("broken", encoding="utf-8")
            raise RuntimeError("fail")
    assert a.read_text() == "new-a"

    # 提交过程中第 2 个文件替换失败 → 第 1 个文件必须被恢复
    real_replace = os.replace
    calls = {"n": 0}

    def flaky_replace(src, dst):
        calls["n"] += 1
        if str(dst).endswith("b.txt"):
            raise OSError("simulated failure on b")
        return real_replace(src, dst)

    batch = AtomicBatch()
    sa = batch.stage(a)
    sb = batch.stage(b)
    sa.write_text("changed-a", encoding="utf-8")
    sb.write_text("changed-b", encoding="utf-8")
    orig_replace = os.replace
    os.replace = flaky_replace
    try:
        with pytest.raises(OSError):
            batch.commit()
    finally:
        os.replace = orig_replace
    assert a.read_text() == "new-a"  # 已回滚
    assert b.read_text() == "new-b"
    assert calls["n"] >= 2


def test_ensure_within(tmp_path):
    base = tmp_path / "base"
    base.mkdir()
    ok = ensure_within(base, base / "x" / "y.txt")
    assert str(ok).startswith(str(base.resolve()))
    with pytest.raises(EngineError):
        ensure_within(base, tmp_path / "outside.txt")
    with pytest.raises(EngineError):
        ensure_within(base, base / ".." / "escape.txt")


def test_engine_error_to_dict():
    err = ValidationError("bad", code="bad_input", details={"x": 1})
    assert err.to_dict() == {"code": "bad_input", "message": "bad", "details": {"x": 1}}
    assert EngineError("c", "m").to_dict() == {"code": "c", "message": "m"}
