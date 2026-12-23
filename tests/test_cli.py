from __future__ import annotations

import json
from pathlib import Path

import openpyxl
from click.testing import CliRunner

from office_autopilot.cli.main import cli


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
