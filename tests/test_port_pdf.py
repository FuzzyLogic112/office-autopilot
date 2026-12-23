from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from pypdf import PdfReader

from office_autopilot import runtime
from office_autopilot.config import AppConfig
from office_autopilot.core import pdf_tools as pdf
from office_autopilot.core.inspect_tools import detect_kind, inspect_file
from office_autopilot.core.util import ValidationError
from office_autopilot.web.app import create_app


def _pdf_bytes(path):
    return Path(path).read_bytes()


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
    assert ws["A1"].fill.fgColor.rgb.endswith("E8EEF5")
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




# ---------------------------------------------------------------------------
# Bundled CJK font resolution
# ---------------------------------------------------------------------------
def test_bundled_cjk_font_is_prioritized(monkeypatch):
    font = runtime.get_bundled_font_path()
    assert font is not None and font.is_file() and font.stat().st_size > 1_000_000
    monkeypatch.delenv("OAP_CJK_FONT", raising=False)
    monkeypatch.setattr(pdf, "_FONT_STATE", None)
    monkeypatch.setattr(pdf, "_CJK_FONT_CANDIDATES", [])
    st = pdf.register_watermark_font()
    assert st["embedded"] is True and st["bundled"] is True and st["source"] == "bundled"
    assert Path(st["path"]).resolve() == font.resolve()
    assert pdf.find_cjk_font() and Path(pdf.find_cjk_font()).resolve() == font.resolve()
    status = pdf.cjk_font_status()
    assert status["bundled"] is True and status["source"] == "bundled"


# ---------------------------------------------------------------------------
# FastAPI endpoints (office-autopilot v2.0.0 web layer)
# ---------------------------------------------------------------------------
def _client(tmp_path: Path) -> TestClient:
    repo_root = Path(__file__).resolve().parents[1]
    cfg = AppConfig(
        base_dir=repo_root,
        runs_dir=tmp_path / "runs",
        user_recipes_dir=tmp_path / "user_recipes",
        watcher_dir=tmp_path / "watcher_data",
    )
    return TestClient(create_app(cfg))


def _poll(client: TestClient, run_id: str, timeout: float = 20.0) -> dict:
    import time

    deadline = time.time() + timeout
    while time.time() < deadline:
        r = client.get(f"/api/runs/{run_id}")
        assert r.status_code == 200
        data = r.json()
        if data["status"] not in {"queued", "running"}:
            return data
        time.sleep(0.05)
    raise TimeoutError("run did not finish")


def _download(client: TestClient, report: dict, suffix: str = "") -> bytes:
    candidates = [p for p in report["outputs"] if not suffix or p.endswith(suffix)]
    assert candidates, report["outputs"]
    name = Path(candidates[0]).name
    r = client.get(f"/api/runs/{report['run_id']}/download/{name}")
    assert r.status_code == 200
    return r.content


def test_pdf_web_api_full_flow(samples: Path, tmp_path: Path):
    client = _client(tmp_path)
    contract = (samples / "示例合同.pdf").read_bytes()

    # merge
    r = client.post(
        "/api/pdf/merge",
        files=[("files", ("a.pdf", contract, "application/pdf")), ("files", ("b.pdf", contract, "application/pdf"))],
        data={"params_json": '{"output_name": "merged.pdf"}'},
    )
    assert r.status_code == 200, r.text
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["pages"] == 6
    merged_bytes = _download(client, rep)
    assert merged_bytes[:4] == b"%PDF"

    # split ranges -> zip
    r = client.post(
        "/api/pdf/split",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": '{"mode": "ranges", "ranges": "1-2,3"}'},
    )
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and len(rep["outputs"]) >= 3
    assert any(p.endswith(".zip") for p in rep["outputs"])

    # watermark
    r = client.post(
        "/api/pdf/watermark",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": '{"text": "内部资料 · 机密", "opacity": 0.2}'},
    )
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["pages"] == 3 and rep["metrics"]["font_embedded"] is True
    wm_bytes = _download(client, rep)
    assert "内部资料" in PdfReader(io.BytesIO(wm_bytes)).pages[0].extract_text()

    # encrypt -> decrypt wrong/right
    r = client.post(
        "/api/pdf/encrypt",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": '{"password": "lock1234"}'},
    )
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["algorithm"] == "AES-256"
    enc_bytes = _download(client, rep)
    r = client.post(
        "/api/pdf/decrypt",
        files={"file": ("locked.pdf", enc_bytes, "application/pdf")},
        data={"params_json": '{"password": "wrong"}'},
    )
    rep_bad = _poll(client, r.json()["run_id"])
    assert rep_bad["status"] == "failed" and "密码" in (rep_bad["error"] or "")
    r = client.post(
        "/api/pdf/decrypt",
        files={"file": ("locked.pdf", enc_bytes, "application/pdf")},
        data={"params_json": '{"password": "lock1234"}'},
    )
    rep_ok = _poll(client, r.json()["run_id"])
    assert rep_ok["status"] == "success" and rep_ok["metrics"]["was_encrypted"] is True
    assert PdfReader(io.BytesIO(_download(client, rep_ok))).is_encrypted is False

    # extract text both -> zip / tables / inspect
    r = client.post(
        "/api/pdf/extract-text",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": '{"format": "both"}'},
    )
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["total_chars"] > 500
    zbytes = _download(client, rep, ".zip")
    with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
        assert any(n.endswith(".txt") for n in zf.namelist()) and any(n.endswith(".md") for n in zf.namelist())

    r = client.post(
        "/api/pdf/extract-tables",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": '{"mode": "per_table"}'},
    )
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["tables"] >= 2

    r = client.post(
        "/api/pdf/inspect",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
    )
    assert r.status_code == 200
    info = r.json()
    assert info["pages"] == 3 and info["valid"] is True

    # validation errors
    r = client.post(
        "/api/pdf/encrypt",
        files={"file": ("示例合同.pdf", contract, "application/pdf")},
        data={"params_json": "{}"},
    )
    assert r.status_code == 400 or r.status_code == 422


def test_pdf_cli_commands(samples: Path, tmp_path: Path):
    from click.testing import CliRunner

    from office_autopilot.cli.main import cli

    runner = CliRunner()
    contract = str(samples / "示例合同.pdf")
    runs = str(tmp_path / "runs")

    res = runner.invoke(cli, ["pdf", "merge", contract, contract, "--runs-dir", runs, "--json"])
    assert res.exit_code == 0, res.output
    import json as _json

    rep = _json.loads(res.output)
    assert rep["status"] == "success" and rep["metrics"]["pages"] == 6

    res = runner.invoke(cli, ["pdf", "watermark", contract, "--text", "内部资料 · 机密", "--opacity", "0.2", "--runs-dir", runs, "--json"])
    assert res.exit_code == 0, res.output
    rep = _json.loads(res.output)
    assert rep["metrics"]["pages"] == 3 and rep["metrics"]["font_embedded"] is True
    assert "内部资料" in PdfReader(rep["primary_output"]).pages[0].extract_text()

    res = runner.invoke(cli, ["pdf", "encrypt", contract, "--password", "abcd1234", "--runs-dir", runs, "--json"])
    assert res.exit_code == 0, res.output
    enc_path = _json.loads(res.output)["primary_output"]
    res = runner.invoke(cli, ["pdf", "decrypt", enc_path, "--password", "abcd1234", "--runs-dir", runs, "--json"])
    assert res.exit_code == 0, res.output
    assert _json.loads(res.output)["metrics"]["was_encrypted"] is True

    res = runner.invoke(cli, ["pdf", "extract-text", contract, "--format", "both", "--runs-dir", runs, "--json"])
    assert res.exit_code == 0 and _json.loads(res.output)["metrics"]["format"] == "both"
    res = runner.invoke(cli, ["pdf", "extract-tables", contract, "--runs-dir", runs, "--json"])
    assert res.exit_code == 0 and _json.loads(res.output)["metrics"]["tables"] >= 2
    res = runner.invoke(cli, ["pdf", "inspect", contract, "--runs-dir", runs, "--json"])
    assert res.exit_code == 0 and _json.loads(res.output)["metrics"]["pages"] == 3
