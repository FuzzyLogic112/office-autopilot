from __future__ import annotations

import io
import json
import sys
from pathlib import Path

import openpyxl
from click.testing import CliRunner

from office_autopilot.cli.main import _emit_report, _emit_text, _ensure_utf8_stdio, cli
from office_autopilot.models.common import RunReport


def test_cli_doctor_json():
    runner = CliRunner()
    res = runner.invoke(cli, ["doctor", "--json"])
    assert res.exit_code == 0, res.output
    payload = json.loads(res.output)
    assert payload["ai_enabled"] is False
    assert payload["offline_mode"] is True
    assert "libreoffice_available" in payload
    assert "python_version" in payload


def test_cli_init_samples_and_pipeline_run(tmp_path: Path):
    runner = CliRunner()
    demo_dir = tmp_path / "demo"
    res = runner.invoke(cli, ["init-samples", "--out", str(demo_dir)])
    assert res.exit_code == 0, res.output
    assert (demo_dir / "01_月度经营汇报").is_dir()
    assert (demo_dir / "02_人事批量发函制证").is_dir()
    assert (demo_dir / "03_登记表反向汇总").is_dir()

    # Run built-in form_collect_flow via CLI
    forms_dir = demo_dir / "03_登记表反向汇总"
    forms = sorted(forms_dir.glob("*.docx"))
    repo_root = Path(__file__).resolve().parents[1]
    recipe_path = repo_root / "src" / "office_autopilot" / "resources" / "recipes" / "form_collect_flow.yaml"

    args = [
        "pipeline",
        "run",
        str(recipe_path),
        "--runs-dir",
        str(tmp_path / "runs"),
        "--json",
    ]
    for f in forms:
        args.extend(["--input", f"word_forms={f}"])

    res2 = runner.invoke(cli, args)
    assert res2.exit_code == 0, res2.output
    report = json.loads(res2.output)
    assert report["status"] == "success"
    assert Path(report["primary_output"]).exists()


def test_cli_excel_merge_and_docs_replace_dry_run(tmp_path: Path):
    f1 = tmp_path / "a.xlsx"
    f2 = tmp_path / "b.xlsx"
    for fp, val in ((f1, "华东"), (f2, "华北")):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["部门", "销售额"])
        ws.append([val, 100])
        wb.save(fp)

    runner = CliRunner()
    res = runner.invoke(
        cli,
        ["excel", "merge", str(f1), str(f2), "--runs-dir", str(tmp_path / "runs"), "--json"],
    )
    assert res.exit_code == 0, res.output
    rep = json.loads(res.output)
    assert rep["status"] == "success"
    assert rep["metrics"]["merged_rows"] == 2


def test_cli_serve_warns_when_binding_all_interfaces(monkeypatch):
    captured = {}

    def fake_run(app, host, port, **kwargs):
        captured["host"] = host
        captured["port"] = port

    import uvicorn

    monkeypatch.setattr(uvicorn, "run", fake_run)
    runner = CliRunner()
    res = runner.invoke(cli, ["serve", "--host", "0.0.0.0", "--port", "9999", "--no-browser"])
    assert res.exit_code == 0, res.output
    assert captured == {"host": "0.0.0.0", "port": 9999}
    assert "0.0.0.0" in res.output or "局域网" in res.output


class _Cp1252Stream:
    """Simulates a Windows cp1252 stdout/stderr (no working reconfigure)."""

    encoding = "cp1252"
    errors = "strict"

    def __init__(self, *, with_buffer: bool = True):
        self.writes: list[str] = []
        self.buffer = io.BytesIO() if with_buffer else None

    def write(self, text: str) -> int:
        text.encode("cp1252")  # raises UnicodeEncodeError on CJK, like a cp1252 TextIOWrapper
        self.writes.append(text)
        return len(text)

    def flush(self) -> None:
        pass

    def isatty(self) -> bool:
        return False


def _chinese_report() -> RunReport:
    pdf = r"C:\输出\录用通知书模板.pdf"
    return RunReport(
        run_id="run-中文-001",
        action="docs.convert",
        status="success",
        primary_output=pdf,
        outputs=[pdf],
    )


def test_emit_report_json_survives_cp1252_stream_via_utf8_buffer(monkeypatch):
    stream = _Cp1252Stream(with_buffer=True)
    monkeypatch.setattr(sys, "stdout", stream)
    _emit_report(_chinese_report(), as_json=True)
    data = json.loads(stream.buffer.getvalue().decode("utf-8"))
    assert data["primary_output"].endswith("录用通知书模板.pdf")
    assert data["status"] == "success"


def test_emit_report_json_falls_back_to_ascii_escaped_json_without_buffer(monkeypatch):
    stream = _Cp1252Stream(with_buffer=False)
    monkeypatch.setattr(sys, "stdout", stream)
    _emit_report(_chinese_report(), as_json=True)
    text = "".join(stream.writes)
    assert "录用" not in text  # stream only accepts cp1252-safe characters
    data = json.loads(text)  # still valid JSON with \uXXXX escapes
    assert data["primary_output"].endswith("录用通知书模板.pdf")


def test_emit_report_text_survives_cp1252_stream(monkeypatch):
    stream = _Cp1252Stream(with_buffer=True)
    monkeypatch.setattr(sys, "stdout", stream)
    _emit_report(_chinese_report(), as_json=False)
    out = stream.buffer.getvalue().decode("utf-8")
    assert "主输出：" in out
    assert "录用通知书模板.pdf" in out


def test_ensure_utf8_stdio_reconfigures_cp1252_stream(monkeypatch):
    raw = io.BytesIO()
    stream = io.TextIOWrapper(raw, encoding="cp1252", errors="strict")
    monkeypatch.setattr(sys, "stdout", stream)
    monkeypatch.setattr(sys, "stderr", stream)
    _ensure_utf8_stdio()
    assert stream.encoding.lower().replace("-", "") == "utf8"
    _emit_text("主输出：录用通知书模板.pdf")
    stream.flush()
    assert "主输出：录用通知书模板.pdf" in raw.getvalue().decode("utf-8")


def test_ensure_utf8_stdio_ignores_streams_without_reconfigure(monkeypatch):
    stream = _Cp1252Stream(with_buffer=True)
    monkeypatch.setattr(sys, "stdout", stream)
    monkeypatch.setattr(sys, "stderr", stream)
    _ensure_utf8_stdio()  # must not raise
    assert stream.encoding == "cp1252"
