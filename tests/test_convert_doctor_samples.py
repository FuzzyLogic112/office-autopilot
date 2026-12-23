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


def _bundled_rel_for_platform() -> Path:
    import platform

    system = platform.system()
    if system == "Windows":
        return Path("vendor") / "libreoffice" / "program" / "soffice.exe"
    if system == "Darwin":
        return Path("vendor") / "LibreOffice.app" / "Contents" / "MacOS" / "soffice"
    return Path("vendor") / "libreoffice" / "program" / "soffice"


def test_bundled_portable_libreoffice_detected_first(monkeypatch, tmp_path):
    """可执行文件旁的 vendor/ 便携版 LibreOffice 优先于系统安装。"""
    import engine.convert as cv

    stage = tmp_path / "OfficeAutoPilot-Linux-x64"
    fake = stage / _bundled_rel_for_platform()
    fake.parent.mkdir(parents=True)
    fake.write_text("#!/bin/sh\nif [ \"$1\" = \"--version\" ]; then echo 'LibreOffice Portable 26.2'; fi\nexit 0\n",
                    encoding="utf-8")
    fake.chmod(fake.stat().st_mode | stat.S_IEXEC)
    (stage / "OfficeAutoPilot").write_bytes(b"x")
    monkeypatch.delenv("OAP_SOFFICE", raising=False)
    monkeypatch.setattr(cv, "_runtime_base_dirs", lambda: [stage])
    monkeypatch.setattr(cv.shutil, "which", lambda name: "/usr/bin/soffice" if name == "soffice" else None)
    info = cv.find_soffice_info()
    assert info["source"] == "bundled" and info["bundled"] is True
    assert Path(info["path"]) == fake
    assert cv.find_soffice() == str(fake)
    st = cv.get_libreoffice_status()
    assert st["available"] is True and st["bundled"] is True and st["source"] == "bundled"
    assert "内置" in st["note"] and "LibreOffice" in st["version"]
    rep = doctor_report()
    assert rep["libreoffice"]["bundled"] is True and rep["libreoffice"]["source"] == "bundled"
    assert "内置便携版" in doctor_text(rep)


def test_libreoffice_falls_back_to_system_when_no_bundled(monkeypatch, tmp_path):
    import engine.convert as cv

    monkeypatch.delenv("OAP_SOFFICE", raising=False)
    monkeypatch.setattr(cv, "_runtime_base_dirs", lambda: [tmp_path / "empty"])
    monkeypatch.setattr(cv.shutil, "which", lambda name: "/opt/fake/soffice" if name == "soffice" else None)
    info = cv.find_soffice_info()
    assert info["source"] == "system" and info["bundled"] is False
    assert info["path"] == "/opt/fake/soffice"


def test_missing_libreoffice_reports_missing_state(monkeypatch, tmp_path):
    import engine.convert as cv

    monkeypatch.delenv("OAP_SOFFICE", raising=False)
    monkeypatch.setattr(cv, "_runtime_base_dirs", lambda: [tmp_path / "empty"])
    monkeypatch.setattr(cv.shutil, "which", lambda name: None)
    monkeypatch.setattr(cv, "_system_soffice_candidates", lambda: [])
    st = cv.get_libreoffice_status()
    assert st["available"] is False and st["bundled"] is False and st["source"] is None
    assert "LibreOffice" in st["note"]
    rep = doctor_report()
    assert rep["libreoffice"]["bundled"] is False


@pytest.mark.skipif(__import__("platform").system() != "Linux", reason="LD_LIBRARY_PATH 仅 Linux")
def test_convert_to_pdf_auto_uses_bundled_and_extra_libs(monkeypatch, tmp_path):
    """自动选中内置便携版，并把 vendor/libreoffice/lib 加进 LD_LIBRARY_PATH。"""
    import engine.convert as cv

    stage = tmp_path / "stage"
    prog = stage / "vendor" / "libreoffice" / "program"
    lib = stage / "vendor" / "libreoffice" / "lib"
    prog.mkdir(parents=True)
    lib.mkdir(parents=True)
    log = tmp_path / "ldlog.txt"
    script = f"""#!/bin/sh
if [ "$1" = "--version" ]; then echo "LibreOffice Portable 26.2"; exit 0; fi
echo "$LD_LIBRARY_PATH" > "{log}"
out=""; prev=""; last=""
for arg in "$@"; do
  if [ "$prev" = "--outdir" ]; then out="$arg"; fi
  prev="$arg"; last="$arg"
done
base=$(basename "$last"); stem="${{base%.*}}"
printf '%%PDF-1.4 fake' > "$out/$stem.pdf"
exit 0
"""
    fake = prog / "soffice"
    fake.write_text(script, encoding="utf-8")
    fake.chmod(fake.stat().st_mode | stat.S_IEXEC)
    monkeypatch.delenv("OAP_SOFFICE", raising=False)
    monkeypatch.setattr(cv, "_runtime_base_dirs", lambda: [stage])
    monkeypatch.setattr(cv.shutil, "which", lambda name: None)
    a = tmp_path / "a.docx"
    a.write_bytes(b"x")
    res = convert_to_pdf(a, tmp_path / "out")
    assert res["converted"] == 1 and res["failed"] == 0
    assert (tmp_path / "out" / "a.pdf").read_bytes() == b"%PDF-1.4 fake"
    ld = log.read_text(encoding="utf-8").strip()
    assert str(lib.resolve()) in ld and str(prog.resolve()) in ld


# ---------------------------------------------------------------------------
# v1.1.2：macOS 中文字体替换配置（避免粗体标题提取为「录 录 录 录 录」）
# ---------------------------------------------------------------------------
def test_prepare_lo_font_profile_darwin_writes_substitution(monkeypatch, tmp_path):
    import engine.convert as cv

    stage = tmp_path / "stage"
    app = stage / "vendor" / "LibreOffice.app"
    exe = app / "Contents" / "MacOS" / "soffice"
    exe.parent.mkdir(parents=True)
    exe.write_text("#!/bin/sh\n")
    ft = app / "Contents" / "Resources" / "fonts" / "truetype"
    ft.mkdir(parents=True)
    fonts_dir = stage / "assets" / "fonts"
    fonts_dir.mkdir(parents=True)
    (fonts_dir / "wqy-zenhei.ttc").write_bytes(b"fake-font")

    monkeypatch.setattr(cv.platform, "system", lambda: "Darwin")
    monkeypatch.setattr(cv, "_runtime_base_dirs", lambda: [stage])
    profile = tmp_path / "profile"
    profile.mkdir()
    env = {}
    cv._prepare_lo_font_profile(profile, env, str(exe))

    xcu = (profile / "user" / "registrymodifications.xcu").read_text(encoding="utf-8")
    assert 'oor:name="Replacement"' in xcu and "<value>true</value>" in xcu
    assert 'oor:name="ReplaceFont"' in xcu and "<value>Microsoft YaHei</value>" in xcu
    assert "<value>WenQuanYi Zen Hei</value>" in xcu
    assert 'oor:name="Always"' in xcu and 'oor:name="OnScreenOnly"' in xcu
    assert "SimSun" in xcu and "宋体" in xcu

    conf_path = Path(env["FONTCONFIG_FILE"])
    assert conf_path.is_file() and env["FONTCONFIG_PATH"] == str(profile)
    conf = conf_path.read_text(encoding="utf-8")
    assert str(ft.resolve()) in conf and str(fonts_dir.resolve()) in conf
    assert "<string>Microsoft YaHei</string>" in conf
    assert '<edit name="family" mode="assign" binding="strong">' in conf
    assert "WenQuanYi Zen Hei" in conf
    assert "Resources/fonts/truetype" in env["SAL_FONTPATH"] and "assets/fonts" in env["SAL_FONTPATH"]
    assert env["SAL_PRIVATE_FONTPATH"] == env["SAL_FONTPATH"]


def test_prepare_lo_font_profile_noop_on_other_platforms(monkeypatch, tmp_path):
    import engine.convert as cv

    monkeypatch.setattr(cv.platform, "system", lambda: "Linux")
    profile = tmp_path / "profile"
    profile.mkdir()
    env = {}
    cv._prepare_lo_font_profile(profile, env, "/usr/bin/soffice")
    assert not (profile / "user").exists()
    assert env == {}
