import io
import json
import sys
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook
from pypdf import PdfReader

import cli
from engine import pdf_tools as pdf
from engine.doctor import doctor_report
from engine.inspect import detect_kind, inspect_file
from engine.util import ValidationError


def run_json(capsys, argv):
    code = cli.main(argv)
    out = capsys.readouterr().out
    return code, json.loads(out)


def _pdf_bytes(path):
    return Path(path).read_bytes()


# ---------------------------------------------------------------------------
# 合并
# ---------------------------------------------------------------------------
def test_pdf_merge_and_order(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    # 先拆分出第 1 页与第 3 页，再按「第3页 + 第1页」合并验证顺序
    p1 = tmp_path / "p1.pdf"
    p3 = tmp_path / "p3.pdf"
    pdf.pdf_split(contract, tmp_path / "split", mode="ranges", ranges="1")
    pdf.pdf_split(contract, tmp_path / "split3", mode="ranges", ranges="3")
    files1 = sorted((tmp_path / "split").glob("*.pdf"))
    files3 = sorted((tmp_path / "split3").glob("*.pdf"))
    out = tmp_path / "merged.pdf"
    res = pdf.pdf_merge([files3[0], files1[0]], out)
    assert res["pages"] == 2 and res["merged"] == 2 and out.exists()
    assert _pdf_bytes(out)[:4] == b"%PDF"
    reader = PdfReader(str(out))
    assert len(reader.pages) == 2
    t1 = reader.pages[0].extract_text()
    t2 = reader.pages[1].extract_text()
    assert "费用明细" in t1 or "第六条" in t1  # 第 3 页在前
    assert "技术服务合同" in t2  # 第 1 页在后
    # 单文件也支持，返回统计
    res2 = pdf.pdf_merge([contract], tmp_path / "one.pdf")
    assert res2["pages"] == 3 and res2["files"][0]["pages"] == 3


def test_pdf_merge_errors(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_merge([samples / "员工名单.xlsx"], tmp_path / "x.pdf")
    assert ei.value.code == "unsupported_file_type"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_merge([tmp_path / "missing.pdf"], tmp_path / "x.pdf")
    assert ei.value.code == "file_not_found"
    bad = tmp_path / "bad.pdf"
    bad.write_bytes(b"not a pdf")
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_merge([bad], tmp_path / "x.pdf")
    assert ei.value.code == "invalid_pdf"


# ---------------------------------------------------------------------------
# 页码范围解析与拆分
# ---------------------------------------------------------------------------
def test_parse_page_ranges():
    assert pdf.parse_page_ranges("1-3,5,8-10", 10) == [(1, 3), (5, 5), (8, 10)]
    assert pdf.parse_page_ranges(" 2 ， 3－4 ", 4) == [(2, 2), (3, 4)]
    for bad in ["", "0", "4-2", "2-9", "abc", "1,,x"]:
        with pytest.raises(ValidationError):
            pdf.parse_page_ranges(bad, 3)


def test_pdf_split_modes(samples, tmp_path):
    contract = samples / "示例合同.pdf"

    r_single = pdf.pdf_split(contract, tmp_path / "single", mode="single")
    assert r_single["count"] == 3 and r_single["total_pages"] == 3
    assert r_single["zip"] and Path(r_single["zip"]).name.endswith(".zip")
    with zipfile.ZipFile(r_single["zip"]) as zf:
        names = zf.namelist()
    assert len(names) == 3 and all(n.endswith(".pdf") for n in names)
    assert any("第1页" in n for n in names) and any("第3页" in n for n in names)

    r_ranges = pdf.pdf_split(contract, tmp_path / "ranges", mode="ranges", ranges="1-2,3")
    assert r_ranges["count"] == 2
    names = [f["name"] for f in r_ranges["files"]]
    assert names == ["示例合同_第1-2页.pdf", "示例合同_第3页.pdf"]
    assert r_ranges["files"][0]["pages"] == 2 and r_ranges["files"][1]["pages"] == 1

    r_single_range = pdf.pdf_split(contract, tmp_path / "one", mode="ranges", ranges="2")
    assert r_single_range["count"] == 1 and r_single_range["zip"] is None
    assert Path(r_single_range["out"]).exists()

    r_chunks = pdf.pdf_split(contract, tmp_path / "chunks", mode="chunks", chunk_size=2)
    assert r_chunks["count"] == 2
    assert [(f["start"], f["end"]) for f in r_chunks["files"]] == [(1, 2), (3, 3)]

    with pytest.raises(ValidationError) as ei:
        pdf.pdf_split(contract, tmp_path / "x", mode="ranges", ranges="1-5")
    assert ei.value.code == "invalid_ranges"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_split(contract, tmp_path / "x", mode="chunks", chunk_size=0)
    assert ei.value.code == "invalid_options"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_split(contract, tmp_path / "x", mode="weird")
    assert ei.value.code == "invalid_options"


# ---------------------------------------------------------------------------
# 水印
# ---------------------------------------------------------------------------
def test_pdf_watermark_chinese_text(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    out = tmp_path / "wm.pdf"
    res = pdf.pdf_watermark(contract, out, "内部资料 · 仅供内部使用", opacity=0.2,
                            font_size=42, angle=45)
    assert res["pages"] == 3 and out.stat().st_size > contract.stat().st_size
    assert res["text"] == "内部资料 · 仅供内部使用"
    assert res["font"]["name"]
    if pdf.find_cjk_font():
        assert res["font_embedded"] is True and res["font_path"]
        assert res["warnings"] == []
    reader = PdfReader(str(out))
    assert len(reader.pages) == 3
    # 中文水印必须真实写入并可按文字提取校验（每页都含水印且保留原文）
    for page in reader.pages:
        text = page.extract_text()
        assert "内部资料" in text and "仅供内部使用" in text
        assert "技术服务合同" in text or "第六条" in text or "甲方" in text
    # 透明度 / 叠加层：页面资源中应包含透明图形状态（ExtGState）
    raw = out.read_bytes()
    assert b"/ExtGState" in raw or b"/CA" in raw or b"ca" in raw


def test_pdf_watermark_english_and_errors(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    res = pdf.pdf_watermark(contract, tmp_path / "en.pdf", "CONFIDENTIAL 2026",
                            color="#FF0000", angle=30, opacity=0.3)
    assert "CONFIDENTIAL 2026" in PdfReader(str(tmp_path / "en.pdf")).pages[0].extract_text()
    for kwargs, code in [
        ({"text": ""}, "missing_field"),
        ({"text": "x", "opacity": 0}, "invalid_options"),
        ({"text": "x", "opacity": 1.5}, "invalid_options"),
        ({"text": "x", "font_size": 2}, "invalid_options"),
        ({"text": "x", "angle": 200}, "invalid_options"),
        ({"text": "x", "color": "red"}, "invalid_options"),
    ]:
        with pytest.raises(ValidationError) as ei:
            pdf.pdf_watermark(contract, tmp_path / "bad.pdf", **kwargs)
        assert ei.value.code == code


# ---------------------------------------------------------------------------
# 加密 / 解密
# ---------------------------------------------------------------------------
def test_pdf_encrypt_decrypt_roundtrip(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    enc = tmp_path / "enc.pdf"
    res = pdf.pdf_encrypt(contract, enc, "secret123")
    assert res["encrypted"] is True and res["pages"] == 3 and res["algorithm"] == "AES-256"
    reader = PdfReader(str(enc))
    assert reader.is_encrypted is True
    # 未提供密码时其它操作应给出明确错误
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_merge([enc], tmp_path / "m.pdf")
    assert ei.value.code == "pdf_encrypted"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_extract_text(enc)
    assert ei.value.code == "pdf_encrypted"
    # 提供正确密码可以读取
    ok = pdf.pdf_merge([enc], tmp_path / "ok.pdf", password="secret123")
    assert ok["pages"] == 3

    dec = tmp_path / "dec.pdf"
    dres = pdf.pdf_decrypt(enc, dec, "secret123")
    assert dres["was_encrypted"] is True and dres["encrypted"] is False
    assert PdfReader(str(dec)).is_encrypted is False
    assert "技术服务合同" in PdfReader(str(dec)).pages[0].extract_text()

    with pytest.raises(ValidationError) as ei:
        pdf.pdf_decrypt(enc, tmp_path / "x.pdf", "wrong")
    assert ei.value.code == "wrong_password"

    # 未加密文件解密：原样另存并提示
    plain = tmp_path / "plain.pdf"
    pres = pdf.pdf_decrypt(contract, plain, "")
    assert pres["was_encrypted"] is False and pres["warnings"]
    assert len(PdfReader(str(plain)).pages) == 3

    with pytest.raises(ValidationError) as ei:
        pdf.pdf_encrypt(contract, tmp_path / "x.pdf", "12")
    assert ei.value.code == "invalid_options"
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_encrypt(enc, tmp_path / "x.pdf", "again123")
    assert ei.value.code == "pdf_encrypted"


# ---------------------------------------------------------------------------
# 提取文字 / 表格
# ---------------------------------------------------------------------------
def test_pdf_extract_text_txt_and_md(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    t = pdf.pdf_extract_text(contract, tmp_path / "out.txt", fmt="txt")
    assert t["pages"] == 3 and t["total_chars"] > 500
    assert len(t["per_page_chars"]) == 3 and all(n > 50 for n in t["per_page_chars"])
    txt = (tmp_path / "out.txt").read_text(encoding="utf-8")
    assert "技术服务合同" in txt and "===== 第 1 页 =====" in txt and "第 3 页" in txt
    assert "需求调研与方案设计" in txt

    m = pdf.pdf_extract_text(contract, tmp_path / "out", fmt="md")
    assert m["out"].endswith(".md")
    md = (tmp_path / "out.md").read_text(encoding="utf-8")
    assert "# 示例合同 — 文字提取" in md and "## 第 2 页" in md
    # 不写文件时只返回摘要
    only = pdf.pdf_extract_text(contract)
    assert only["out"] is None and "预览" not in only["preview"][:0] and "技术服务合同" in only["preview"]
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_extract_text(contract, fmt="docx")
    assert ei.value.code == "invalid_options"


def test_pdf_extract_tables_per_table_and_merged(samples, tmp_path):
    contract = samples / "示例合同.pdf"
    res = pdf.pdf_extract_tables(contract, tmp_path / "tables.xlsx", mode="per_table")
    assert res["tables"] >= 2 and res["pages"] == 3
    wb = load_workbook(tmp_path / "tables.xlsx")
    assert "目录" in wb.sheetnames
    assert any("第3页" in n for n in wb.sheetnames)
    # 找到费用明细表所在工作表，验证内容与数值类型
    fee_sheet = next(n for n in wb.sheetnames if "第3页" in n)
    ws = wb[fee_sheet]
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    assert rows[0] == ["项目", "数量", "单价（元）", "金额（元）"]
    assert rows[1][0] == "需求调研与方案设计"
    assert rows[-1][0] == "合计" and rows[-1][-1] == 68000
    # 表头样式：深绿底白字
    assert ws["A1"].fill.fgColor.rgb.endswith("1B4332")
    assert ws["A1"].font.bold is True

    res2 = pdf.pdf_extract_tables(contract, tmp_path / "merged.xlsx", mode="merged")
    assert res2["tables"] >= 2
    wb2 = load_workbook(tmp_path / "merged.xlsx")
    assert wb2.sheetnames == ["全部表格"]
    vals = [c.value for row in wb2["全部表格"].iter_rows() for c in row if c.value is not None]
    assert any("费用明细" in str(v) or "第 3 页" in str(v) for v in vals)
    with pytest.raises(ValidationError) as ei:
        pdf.pdf_extract_tables(contract, tmp_path / "x.xlsx", mode="bad")
    assert ei.value.code == "invalid_options"


def test_pdf_extract_tables_none(tmp_path):
    # 没有表格线的纯文字 PDF → 0 张表格并给出 warning
    from reportlab.pdfgen import canvas

    p = tmp_path / "notable.pdf"
    c = canvas.Canvas(str(p))
    c.drawString(72, 720, "Plain text without table lines")
    c.showPage()
    c.save()
    res = pdf.pdf_extract_tables(p, tmp_path / "t.xlsx")
    assert res["tables"] == 0 and res["warnings"]
    wb = load_workbook(tmp_path / "t.xlsx")
    assert "说明" in wb.sheetnames


# ---------------------------------------------------------------------------
# 检查 PDF（inspect / doctor 集成）
# ---------------------------------------------------------------------------
def test_inspect_pdf_and_encrypted(tmp_path, samples):
    contract = samples / "示例合同.pdf"
    assert detect_kind(contract) == "pdf"
    info = inspect_file(contract)
    assert info["kind"] == "pdf" and info["valid"] is True
    assert info["stats"]["pages"] == 3
    assert info["stats"]["encrypted"] is False
    assert len(info["stats"]["page_text_lengths"]) == 3 and sum(info["stats"]["page_text_lengths"]) > 500
    assert info["stats"]["metadata"]["title"] == "技术服务合同"
    assert len(info["outline"]["pages"]) == 3
    assert info["outline"]["pages"][0]["chars"] > 50
    assert info["issues"] == [] and info["errors"] == 0

    enc = tmp_path / "enc.pdf"
    pdf.pdf_encrypt(contract, enc, "lock1234")
    einfo = inspect_file(enc)
    assert einfo["valid"] is True
    assert einfo["stats"]["encrypted"] is True
    assert einfo["stats"]["pages"] is None or einfo["stats"]["pages"] == 0 or einfo["outline"]["pages"] == []
    codes = [i["code"] for i in einfo["issues"]]
    assert "pdf_encrypted" in codes
    assert inspect_file(enc, strict=True)["strict_failed"] is True

    bad = tmp_path / "broken.pdf"
    bad.write_bytes(b"%PDF-1.4 broken")
    binfo = inspect_file(bad)
    assert binfo["valid"] is False and binfo["errors"] >= 1


def test_doctor_reports_pdf_packages_and_font():
    rep = doctor_report()
    names = {p["name"]: p for p in rep["packages"]}
    for name in ("pypdf", "reportlab", "pdfplumber"):
        assert names[name]["installed"] is True and names[name]["required"] is True
    assert rep["all_required_ok"] is True
    assert rep["pdf"]["watermark_font"]["name"]
    assert "cjk_embedded" in rep["pdf"]
    from engine.doctor import doctor_text

    text = doctor_text(rep)
    assert "PDF 中文水印" in text


def test_bundled_cjk_font_is_prioritized_without_system_fonts(monkeypatch):
    """裸系统（没有任何系统 CJK 字体）也应优先命内置 wqy-zenhei.ttc。"""
    font = Path(pdf.__file__).resolve().parent.parent / "assets" / "fonts" / "wqy-zenhei.ttc"
    assert font.is_file() and font.stat().st_size > 1_000_000
    monkeypatch.delenv("OAP_CJK_FONT", raising=False)
    monkeypatch.setattr(pdf, "_FONT_STATE", None)
    monkeypatch.setattr(pdf, "_CJK_FONT_CANDIDATES", [])
    st = pdf.register_watermark_font()
    assert st["embedded"] is True and st["bundled"] is True and st["source"] == "bundled"
    assert Path(st["path"]).resolve() == font.resolve()
    assert pdf.find_cjk_font() and Path(pdf.find_cjk_font()).resolve() == font.resolve()
    status = pdf.cjk_font_status()
    assert status["bundled"] is True and status["source"] == "bundled"
    rep = doctor_report()
    assert rep["pdf"]["watermark_font"]["bundled"] is True
    assert rep["pdf"]["font_bundled"] is True
    from engine.doctor import doctor_text

    text = doctor_text(rep)
    assert "内置中文字体" in text


def test_bundled_font_resolves_from_pyinstaller_meipass(monkeypatch, tmp_path):
    """PyInstaller 冻结后（sys.frozen + sys._MEIPASS）也能找到内置字体。"""
    font = Path(pdf.__file__).resolve().parent.parent / "assets" / "fonts" / "wqy-zenhei.ttc"
    meipass = tmp_path / "_MEI123"
    (meipass / "assets" / "fonts").mkdir(parents=True)
    (meipass / "assets" / "fonts" / "wqy-zenhei.ttc").symlink_to(font)
    monkeypatch.delenv("OAP_CJK_FONT", raising=False)
    monkeypatch.setattr(pdf, "_FONT_STATE", None)
    monkeypatch.setattr(pdf, "_CJK_FONT_CANDIDATES", [])
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "_MEIPASS", str(meipass), raising=False)
    monkeypatch.setattr(sys, "executable", str(meipass / "OfficeAutoPilot"), raising=False)
    cands = pdf.bundled_cjk_fonts()
    assert cands and Path(cands[0][0]).parent == (meipass / "assets" / "fonts")
    st = pdf.register_watermark_font()
    assert st["bundled"] is True and st["embedded"] is True
    assert str(meipass) in st["path"]


# ---------------------------------------------------------------------------
# Web API
# ---------------------------------------------------------------------------
def test_pdf_api_full_flow(app_env, sample_job):
    c = app_env["client"]
    job_id, files = sample_job
    names = {f["name"] for f in files}
    assert "示例合同.pdf" in names
    ref = {"job_id": job_id, "file": "示例合同.pdf"}

    # merge
    r = c.post("/api/pdf/merge", json={"inputs": [ref]}).get_json()
    assert r["ok"] is True and r["data"]["pages"] == 3
    dl = r["data"]["downloads"][0]
    raw = c.get(dl["url"])
    assert raw.status_code == 200 and raw.data[:4] == b"%PDF"

    # split ranges → zip
    r = c.post("/api/pdf/split", json={**ref, "mode": "ranges", "ranges": "1-2,3"}).get_json()
    assert r["ok"] is True and r["data"]["count"] == 2
    assert r["data"]["downloads"][0]["name"].endswith(".zip")
    z = c.get(r["data"]["downloads"][0]["url"])
    assert z.status_code == 200 and z.data[:2] == b"PK"
    assert len(r["data"]["files"]) == 2 and r["data"]["files"][0]["url"]

    # watermark
    r = c.post("/api/pdf/watermark", json={**ref, "text": "内部资料 · 机密", "opacity": 0.2}).get_json()
    assert r["ok"] is True and r["data"]["pages"] == 3 and r["data"]["font_embedded"] is True
    wm = c.get(r["data"]["downloads"][0]["url"])
    assert wm.status_code == 200 and "内部资料" in PdfReader(io.BytesIO(wm.data)).pages[0].extract_text()

    # encrypt → download → upload → decrypt
    r = c.post("/api/pdf/encrypt", json={**ref, "password": "lock1234"}).get_json()
    assert r["ok"] is True and r["data"]["algorithm"] == "AES-256"
    enc_bytes = c.get(r["data"]["downloads"][0]["url"]).data
    up = c.post("/api/upload", data={"files": (io.BytesIO(enc_bytes), "locked.pdf")},
                content_type="multipart/form-data").get_json()
    assert up["ok"] is True
    enc_ref = {"job_id": up["data"]["job_id"], "file": "locked.pdf"}
    rd = c.post("/api/pdf/decrypt", json={**enc_ref, "password": "wrong"}).get_json()
    assert rd["ok"] is False and rd["error"]["code"] == "wrong_password"
    rd = c.post("/api/pdf/decrypt", json={**enc_ref, "password": "lock1234"}).get_json()
    assert rd["ok"] is True and rd["data"]["was_encrypted"] is True
    dec_bytes = c.get(rd["data"]["downloads"][0]["url"]).data
    assert PdfReader(io.BytesIO(dec_bytes)).is_encrypted is False

    # extract text (both → zip) / tables / inspect
    r = c.post("/api/pdf/extract-text", json={**ref, "format": "both"}).get_json()
    assert r["ok"] is True and r["data"]["pages"] == 3 and r["data"]["total_chars"] > 500
    txt_zip = c.get(r["data"]["downloads"][0]["url"]).data
    with zipfile.ZipFile(io.BytesIO(txt_zip)) as zf:
        assert any(n.endswith(".txt") for n in zf.namelist()) and any(n.endswith(".md") for n in zf.namelist())

    r = c.post("/api/pdf/extract-tables", json={**ref, "mode": "per_table"}).get_json()
    assert r["ok"] is True and r["data"]["tables"] >= 2
    assert c.get(r["data"]["downloads"][0]["url"]).data[:2] == b"PK"

    r = c.post("/api/pdf/inspect", json=ref).get_json()
    assert r["ok"] is True and r["data"]["pages"] == 3 and r["data"]["valid"] is True

    r = c.post("/api/inspect", json=ref).get_json()
    assert r["ok"] is True and r["data"]["kind"] == "pdf" and r["data"]["stats"]["pages"] == 3

    # 错误分支：缺密码 / 非法参数
    r = c.post("/api/pdf/encrypt", json=ref).get_json()
    assert r["ok"] is False and r["error"]["code"] == "missing_field"
    r = c.post("/api/pdf/split", json={**ref, "mode": "ranges", "ranges": "9-12"}).get_json()
    assert r["ok"] is False and r["error"]["code"] == "invalid_ranges"
    r = c.post("/api/pdf/merge", json={"inputs": []}).get_json()
    assert r["ok"] is False


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def test_cli_pdf_commands(capsys, samples, tmp_path):
    contract = str(samples / "示例合同.pdf")
    merged = tmp_path / "merged.pdf"
    code, p = run_json(capsys, ["pdf", "merge", "-i", contract, contract, "-o", str(merged), "--json"])
    assert code == 0 and p["ok"] is True and p["data"]["pages"] == 6

    code, p = run_json(capsys, ["pdf", "split", "-i", contract, "-o", str(tmp_path / "sp"),
                                "--mode", "ranges", "--ranges", "1-2,3", "--json"])
    assert code == 0 and p["data"]["count"] == 2

    wm = tmp_path / "wm.pdf"
    code, p = run_json(capsys, ["pdf", "watermark", "-i", contract, "-o", str(wm),
                                "--text", "内部资料 · 机密", "--opacity", "0.2", "--json"])
    assert code == 0 and p["data"]["pages"] == 3 and p["data"]["font_embedded"] is True
    assert "内部资料" in PdfReader(str(wm)).pages[0].extract_text()

    enc = tmp_path / "enc.pdf"
    code, p = run_json(capsys, ["pdf", "encrypt", "-i", contract, "-o", str(enc),
                                "--password", "abcd1234", "--json"])
    assert code == 0 and p["data"]["algorithm"] == "AES-256"
    dec = tmp_path / "dec.pdf"
    code, p = run_json(capsys, ["pdf", "decrypt", "-i", str(enc), "-o", str(dec),
                                "--password", "abcd1234", "--json"])
    assert code == 0 and p["data"]["was_encrypted"] is True

    txt_p = tmp_path / "out.txt"
    md_p = tmp_path / "out.md"
    xlsx_p = tmp_path / "tables.xlsx"
    code, p = run_json(capsys, ["pdf", "extract", "-i", contract, "--txt", str(txt_p),
                                "--md", str(md_p), "--tables", str(xlsx_p), "--json"])
    assert code == 0 and p["data"]["tables"]["tables"] >= 2
    assert txt_p.exists() and md_p.exists() and xlsx_p.exists()

    # 人类可读输出
    assert cli.main(["pdf", "watermark", "-i", contract, "-o", str(tmp_path / "w2.pdf"),
                     "--text", "内部"]) == 0
    assert "水印" in capsys.readouterr().out

    # 错误退出码 1；缺参数退出码 2
    code, p = run_json(capsys, ["pdf", "merge", "-i", str(tmp_path / "nope.pdf"),
                                "-o", str(tmp_path / "x.pdf"), "--json"])
    assert code == 1 and p["ok"] is False and p["error"]["code"] == "file_not_found"
    code, p = run_json(capsys, ["pdf", "split", "-i", contract, "-o", str(tmp_path / "x"),
                                "--mode", "ranges", "--ranges", "99", "--json"])
    assert code == 1 and p["error"]["code"] == "invalid_ranges"
    with pytest.raises(SystemExit) as ei:
        cli.main(["pdf", "watermark", "--json"])
    assert ei.value.code == 2
