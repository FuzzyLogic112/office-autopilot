from __future__ import annotations

import io
import json
import re
import time
import zipfile
from pathlib import Path

import docx
import openpyxl
from fastapi.testclient import TestClient
from PIL import Image

from office_autopilot.config import AppConfig
from office_autopilot.web.app import create_app


def _make_xlsx_bytes(rows: list[list]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_docx_bytes(paragraphs: list[str]) -> bytes:
    d = docx.Document()
    for p in paragraphs:
        d.add_paragraph(p)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def _make_png_bytes() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (80, 60), color=(30, 58, 95)).save(buf, format="PNG")
    return buf.getvalue()


def _poll_run(client: TestClient, run_id: str, timeout: float = 15.0) -> dict:
    deadline = time.time() + timeout
    while time.time() < deadline:
        r = client.get(f"/api/runs/{run_id}")
        assert r.status_code == 200
        data = r.json()
        if data["status"] not in {"queued", "running"}:
            return data
        time.sleep(0.05)
    raise TimeoutError(f"Run {run_id} did not finish within {timeout}s")


def _build_client(tmp_path: Path) -> TestClient:
    repo_root = Path(__file__).resolve().parents[1]
    cfg = AppConfig(
        base_dir=repo_root,
        runs_dir=tmp_path / "runs",
        recipes_dir=repo_root / "src" / "office_autopilot" / "resources" / "recipes",
        user_recipes_dir=tmp_path / "user_recipes",
    )
    app = create_app(cfg)
    return TestClient(app)


def test_capabilities_and_action_schema_endpoints(tmp_path: Path):
    client = _build_client(tmp_path)
    r_cap = client.get("/api/system/capabilities")
    assert r_cap.status_code == 200
    caps = r_cap.json()
    assert caps["ai_enabled"] is False
    assert caps["offline_mode"] is True

    r_schema = client.get("/api/actions/schema")
    assert r_schema.status_code == 200
    schemas = r_schema.json()["actions"]
    assert len(schemas) == 25


def test_upload_rejects_disallowed_extension_and_path_traversal(tmp_path: Path):
    client = _build_client(tmp_path)
    r_bad = client.post(
        "/api/excel/merge",
        files=[("files", ("evil.exe", b"MZ1234", "application/octet-stream"))],
        data={"params_json": "{}"},
    )
    assert r_bad.status_code == 400

    r_dl = client.get("/api/runs/nonexistent/download/..%2F..%2Fsecret.txt")
    assert r_dl.status_code in {400, 404}


def test_excel_merge_async_job_poll_and_zip_download(tmp_path: Path):
    client = _build_client(tmp_path)
    b1 = _make_xlsx_bytes([["部门", "销售额"], ["华东", 100]])
    b2 = _make_xlsx_bytes([["部门", "销售额"], ["华北", 200]])

    r = client.post(
        "/api/excel/merge",
        files=[
            ("files", ("a.xlsx", b1, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("b.xlsx", b2, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ],
        data={"params_json": json.dumps({"align": "union"})},
    )
    assert r.status_code == 200, r.text
    run_id = r.json()["run_id"]
    rep = _poll_run(client, run_id)
    assert rep["status"] == "success"
    assert rep["metrics"]["merged_rows"] == 2

    out_name = Path(rep["primary_output"]).name
    r_file = client.get(f"/api/runs/{run_id}/download/{out_name}")
    assert r_file.status_code == 200
    assert len(r_file.content) > 100

    r_zip = client.get(f"/api/runs/{run_id}/bundle.zip")
    assert r_zip.status_code == 200
    with zipfile.ZipFile(io.BytesIO(r_zip.content), "r") as zf:
        assert out_name in zf.namelist()


def test_template_inspect_and_render_word_with_zip_images(tmp_path: Path):
    client = _build_client(tmp_path)
    tpl_bytes = _make_docx_bytes(["姓名：{{ 姓名 }}", "徽章：{{ 徽章 }}"])
    host_secret = tmp_path / "secret.png"
    host_secret.write_bytes(_make_png_bytes())

    xlsx_bytes = _make_xlsx_bytes(
        [
            ["姓名", "徽章"],
            ["张三", "ok.png"],
            ["李四", str(host_secret)],
        ]
    )

    r_ins = client.post(
        "/api/template/inspect",
        files=[
            ("template", ("tpl.docx", tpl_bytes, "application/octet-stream")),
            ("excel", ("data.xlsx", xlsx_bytes, "application/octet-stream")),
        ],
    )
    assert r_ins.status_code == 200, r_ins.text
    pf = r_ins.json()
    assert set(pf["matched_vars"]) == {"姓名", "徽章"}

    # Build image zip with one valid png + one zip-slip attempt
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w") as zf:
        zf.writestr("ok.png", _make_png_bytes())
        zf.writestr("../escape.png", _make_png_bytes())

    r_run = client.post(
        "/api/template/render-word",
        files=[
            ("template", ("tpl.docx", tpl_bytes, "application/octet-stream")),
            ("excel", ("data.xlsx", xlsx_bytes, "application/octet-stream")),
            ("assets", ("imgs.zip", zbuf.getvalue(), "application/zip")),
        ],
        data={
            "params_json": json.dumps(
                {
                    "mode": "per_row",
                    "filename_pattern": "{姓名}_通知",
                    "image_columns": [{"column": "徽章", "width_mm": 20}],
                    "bundle_zip": False,
                }
            )
        },
    )
    assert r_run.status_code == 200, r_run.text
    rep = _poll_run(client, r_run.json()["run_id"])
    assert rep["status"] == "success"
    codes = {w["code"] for w in rep["warnings"]}
    assert "ZIP_SLIP_BLOCKED" in codes
    assert "IMAGE_NOT_FOUND_OR_BLOCKED" in codes


def test_pipeline_crud_validate_and_one_click_demo(tmp_path: Path):
    client = _build_client(tmp_path)
    r_list = client.get("/api/pipelines")
    assert r_list.status_code == 200
    assert len(r_list.json()["recipes"]) >= 3

    custom_spec = {
        "version": "1.0",
        "id": "my_test_flow",
        "name": "测试自定义流程",
        "description": "单元测试用",
        "inputs": {"f": {"type": "file", "required": True, "label": "表格"}},
        "steps": [
            {
                "id": "s1",
                "action": "excel.clean",
                "params": {"file": "${inputs.f}", "trim_whitespace": True},
            }
        ],
    }
    r_create = client.post("/api/pipelines", json=custom_spec)
    assert r_create.status_code == 200, r_create.text

    r_del = client.delete("/api/pipelines/my_test_flow")
    assert r_del.status_code == 200

    # One-click demo run of built-in form_collect_flow
    r_demo = client.post("/api/samples/run/form_collect_flow")
    assert r_demo.status_code == 200, r_demo.text
    rep = _poll_run(client, r_demo.json()["run_id"])
    assert rep["status"] == "success"


def test_static_frontend_has_zero_external_cdn_links():
    static_dir = Path(__file__).resolve().parents[1] / "src" / "office_autopilot" / "resources" / "static"
    assert static_dir.is_dir()
    ext_url_re = re.compile(r"https?://", re.IGNORECASE)
    for fp in static_dir.rglob("*"):
        if fp.suffix.lower() in {".html", ".css", ".js"}:
            text = fp.read_text(encoding="utf-8")
            assert not ext_url_re.search(text), f"发现外部外链 URL 于 {fp}"
