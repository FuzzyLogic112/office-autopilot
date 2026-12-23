import os
import stat
import sys
from pathlib import Path

import pytest

from engine.convert import convert_to_pdf, find_soffice, get_libreoffice_status
from engine.doctor import doctor_report, doctor_text
from engine.jobs import load_jobs, log_job
from engine.samples import SAMPLE_DESCRIPTIONS, default_blueprint, make_all_samples
from engine.util import EngineError
from engine.workflow import default_workflow_recipe


def test_doctor_report():
    rep = doctor_report()
    assert rep["app"] == "OfficeAutoPilot"
    assert rep["zero_ai"] is True and rep["offline"] is True
    assert rep["all_required_ok"] is True
    pkgs = {p["name"]: p for p in rep["packages"]}
    for name in ["python-docx", "openpyxl", "python-pptx", "Jinja2", "docxtpl", "lxml", "Flask"]:
        assert pkgs[name]["installed"] is True and pkgs[name]["required"] is True
    assert pkgs["docxcompose"]["required"] is False
    assert "libreoffice" in rep and "available" in rep["libreoffice"]
    text = doctor_text(rep)
    assert "零 AI" in text and "环境自检" in text and "Python" in text
    assert "100%" in text


def test_libreoffice_status_shape():
    lo = get_libreoffice_status()
    assert set(lo.keys()) >= {"available", "path", "version", "note"}
    if lo["available"]:
        assert lo["path"] and "LibreOffice" in lo["note"]
    else:
        assert lo["path"] is None
        assert "LibreOffice" in lo["note"]


def test_convert_without_libreoffice_raises_honest_error(monkeypatch, tmp_path):
    import engine.convert as cv

    monkeypatch.setattr(cv, "find_soffice", lambda: None)
    status = get_libreoffice_status()
    assert status["available"] is False
    f = tmp_path / "a.docx"
    f.write_bytes(b"x")
    with pytest.raises(EngineError) as ei:
        convert_to_pdf([f], tmp_path / "out")
    assert ei.value.code == "libreoffice_not_found"
    assert "LibreOffice" in ei.value.message


def test_convert_validation_errors(tmp_path):
    with pytest.raises(EngineError) as ei:
        convert_to_pdf([], tmp_path)
    # 若本机没有 LibreOffice，会先报 libreoffice_not_found；两种都接受为合理错误
    assert ei.value.code in ("no_inputs", "libreoffice_not_found")
    bad = tmp_path / "photo.jpg"
    bad.write_bytes(b"x")
    try:
        convert_to_pdf([bad], tmp_path)
    except EngineError as e:
        assert e.code in ("unsupported_file_type", "libreoffice_not_found")


def _fake_soffice(tmp_path, produce=True):
    """写一个假的 soffice 脚本：解析 --outdir 与输入文件，按需生成占位 PDF。"""
    script = tmp_path / "fake_soffice.sh"
    body = f"""#!/bin/sh
if [ "$1" = "--version" ]; then echo "LibreOffice Fake 7.0"; exit 0; fi
out=""
prev=""
for arg in "$@"; do
  if [ "$prev" = "--outdir" ]; then out="$arg"; fi
  if [ "$prev" = "--convert-to" ]; then fmt="$arg"; fi
  prev="$arg"
done
last=""
for arg in "$@"; do last="$arg"; done
base=$(basename "$last")
stem="${{base%.*}}"
if [ "{'1' if produce else '0'}" = "1" ]; then printf '%%PDF-1.4 fake' > "$out/$stem.pdf"; fi
exit 0
"""
    script.write_text(body, encoding="utf-8")
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return str(script)


def test_convert_with_fake_soffice_success_and_partial(tmp_path):
    exe = _fake_soffice(tmp_path, produce=True)
    a = tmp_path / "a.docx"
    b = tmp_path / "b.xlsx"
    a.write_bytes(b"x")
    b.write_bytes(b"y")
    out = tmp_path / "pdf"
    res = convert_to_pdf([a, b], out, soffice=exe)
    assert res["converted"] == 2 and res["failed"] == 0
    assert (out / "a.pdf").read_bytes() == b"%PDF-1.4 fake"
    assert (out / "b.pdf").exists()
    assert all(f["ok"] for f in res["files"])


def test_convert_with_fake_soffice_failure(tmp_path):
    exe = _fake_soffice(tmp_path, produce=False)
    a = tmp_path / "a.docx"
    a.write_bytes(b"x")
    with pytest.raises(EngineError) as ei:
        convert_to_pdf([a], tmp_path / "pdf2", soffice=exe)
    assert ei.value.code == "pdf_conversion_failed"
    assert ei.value.details


def test_make_samples_all_files():
    import tempfile

    d = Path(tempfile.mkdtemp(prefix="oap_samples_test_"))
    res = make_all_samples(d)
    assert res["count"] == 13
    names = {f["name"] for f in res["files"]}
    assert names == set(SAMPLE_DESCRIPTIONS.keys())
    for name in ["员工名单.xlsx", "录用通知书模板.docx", "季度汇报模板.pptx", "季度数据.xlsx",
                 "多部门月报_A.xlsx", "多部门月报_B.xlsx", "客户回款_C.csv",
                 "员工手册_2025版.docx", "培训通知_2025版.docx", "演示蓝图.json", "示例工作流.json",
                 "示例合同.pdf", "月度销售数据.xlsx"]:
        p = d / name
        assert p.exists() and p.stat().st_size > 100
    assert default_blueprint()["slides"][0]["type"] == "cover"
    assert len(default_workflow_recipe()["steps"]) == 6
    # 可重复运行
    res2 = make_all_samples(d)
    assert res2["count"] == 13


def test_jobs_log(tmp_path):
    f = tmp_path / "jobs.json"
    assert load_jobs(f) == []
    e1 = log_job(f, "excel_merge", "合并", "2 个文件", downloads=[{"name": "a.xlsx", "url": "/x"}], job_id="j1")
    assert e1["title"] == "合并" and e1["status"] == "ok"
    log_job(f, "word_merge", "Word 合并", "3 个文件")
    jobs = load_jobs(f)
    assert len(jobs) == 2
    assert jobs[0]["title"] == "Word 合并"  # 最新在前
    assert jobs[1]["downloads"][0]["name"] == "a.xlsx"
    for i in range(105):
        log_job(f, "x", f"t{i}", "s")
    assert len(load_jobs(f, limit=200)) == 100
    # 损坏的日志文件不崩溃
    f.write_text("{broken", encoding="utf-8")
    assert load_jobs(f) == []
