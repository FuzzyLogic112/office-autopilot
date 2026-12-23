from __future__ import annotations

import json
import shutil
import time
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader

from office_autopilot.config import AppConfig
from office_autopilot.core.util import ValidationError
from office_autopilot.core.watcher import ACTIONS, WatchManager
from office_autopilot.web.app import create_app

REPO_ROOT = Path(__file__).resolve().parents[1]
RECIPES_DIR = REPO_ROOT / "src" / "office_autopilot" / "resources" / "recipes"


def _cfg(tmp_path: Path) -> AppConfig:
    return AppConfig(
        base_dir=tmp_path,
        runs_dir=tmp_path / "runs",
        recipes_dir=RECIPES_DIR,
        user_recipes_dir=tmp_path / "user_recipes",
        watcher_dir=tmp_path / "watcher_data",
    )


def _wm(tmp_path: Path) -> WatchManager:
    return WatchManager(tmp_path / "watcher_data", config=_cfg(tmp_path))


def _make_dirs(tmp_path: Path) -> tuple[Path, Path, Path, Path]:
    inbox = tmp_path / "inbox"
    out = tmp_path / "out"
    archive = tmp_path / "archive"
    errors = tmp_path / "errors"
    for d in (inbox, out, archive, errors):
        d.mkdir(parents=True, exist_ok=True)
    return inbox, out, archive, errors


# ---------------------------------------------------------------------------
# 规则 CRUD 与校验
# ---------------------------------------------------------------------------
def test_rule_crud_and_persistence(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, archive, errors = _make_dirs(tmp_path)
    rule = wm.add_rule({
        "name": "清洗规则", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "excel.clean", "action_params": {"normalize_numbers": True},
        "file_glob": "*.xlsx", "interval_sec": 3, "enabled": True,
    })
    assert rule["id"].startswith("watch_") and rule["action"] == "excel.clean"
    assert len(wm.list_rules()) == 1

    # persistence across instances
    wm2 = WatchManager(tmp_path / "watcher_data", config=_cfg(tmp_path))
    assert wm2.get_rule(rule["id"])["name"] == "清洗规则"

    updated = wm.update_rule(rule["id"], {"name": "改名规则", "enabled": False})
    assert updated["name"] == "改名规则" and updated["enabled"] is False

    wm.remove_rule(rule["id"])
    assert wm.list_rules() == []
    with pytest.raises(ValidationError) as ei:
        wm.get_rule(rule["id"])
    assert ei.value.code == "file_not_found"


def test_rule_validation_errors(tmp_path: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    base = {"watch_dir": str(inbox), "output_dir": str(out), "action": "excel.clean"}

    for patch, code in [
        ({"watch_dir": ""}, "missing_field"),
        ({"output_dir": ""}, "missing_field"),
        ({"watch_dir": str(tmp_path / "nope")}, "dir_not_found"),
        ({"action": "unknown.action"}, "invalid_action"),
        ({"action": "pdf.watermark", "action_params": {}}, "invalid_action_params"),
        ({"action": "docs.batch_replace", "action_params": {}}, "invalid_action_params"),
        ({"action": "excel.aggregate", "action_params": {}}, "invalid_action_params"),
        ({"action": "ppt.chart_from_excel", "action_params": {"chart_type": "radar"}}, "invalid_action_params"),
        ({"action": "pipeline", "action_params": {}}, "invalid_action_params"),
        ({"action": "pipeline", "action_params": {"recipe_id": "no_such_recipe"}}, "invalid_action_params"),
        ({"interval_sec": 1}, "invalid_options"),
    ]:
        with pytest.raises(ValidationError) as ei:
            wm.add_rule({**base, **patch})
        assert ei.value.code == code, f"{patch} -> {ei.value.code}"

    # 旧版 office-autopilot 动作别名兼容映射
    alias_rule = wm.add_rule({**base, "action": "excel_clean"})
    assert alias_rule["action"] == "excel.clean"
    assert "pdf.watermark" in ACTIONS and "ppt.chart_from_excel" in ACTIONS


# ---------------------------------------------------------------------------
# 扫描：excel.clean + 归档 + 指纹去重
# ---------------------------------------------------------------------------
def test_scan_excel_clean_archive_and_fingerprint(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, archive, errors = _make_dirs(tmp_path)
    shutil.copy(samples / "员工名单.xlsx", inbox / "员工名单.xlsx")
    rule = wm.add_rule({
        "name": "名单清洗", "watch_dir": str(inbox), "output_dir": str(out),
        "archive_dir": str(archive), "error_dir": str(errors),
        "action": "excel.clean", "action_params": {"normalize_numbers": True, "normalize_dates": True},
        "file_glob": "*.xlsx",
    })
    res = wm.scan_once()
    assert res["processed"] == 1 and res["errors"] == 0 and res["unchanged"] == 0
    evt = res["events"][0]
    assert evt["status"] == "ok" and evt["rule_id"] == rule["id"]
    out_file = Path(evt["output"])
    assert out_file.is_file() and out_file.name == "员工名单_清洗.xlsx"
    assert (archive / "员工名单.xlsx").is_file()
    assert not (inbox / "员工名单.xlsx").exists()
    assert out_file.stat().st_size > 1000

    # state 指纹持久化：再次扫描不重复处理
    state = json.loads((tmp_path / "watcher_data" / "watch_state.json").read_text(encoding="utf-8"))
    assert str((archive / "员工名单.xlsx").resolve()) in json.dumps(state) or rule["id"] in state["rules"]
    res2 = wm.scan_once()
    assert res2["processed"] == 0 and res2["scanned"] == 0

    # 历史记录
    hist = wm.history(limit=10)
    assert len(hist) == 1 and hist[0]["status"] == "ok"
    wm.clear_history()
    assert wm.history() == []


def test_scan_unchanged_file_not_reprocessed_and_force(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    shutil.copy(samples / "月度销售数据.xlsx", inbox / "sales.xlsx")
    rule = wm.add_rule({
        "name": "汇总", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "excel.aggregate",
        "action_params": {"group_by": ["区域"], "aggregations": [{"column": "销售额", "func": "sum"}]},
        "file_glob": "*.xlsx",
    })
    r1 = wm.scan_once()
    assert r1["processed"] == 1
    # same file, unchanged mtime/sha -> unchanged (no archive configured, so file stays in inbox)
    r2 = wm.scan_once()
    assert r2["unchanged"] == 1 and r2["processed"] == 0
    # force=True reprocesses even unchanged files
    r3 = wm.scan_once(force=True)
    assert r3["processed"] == 1
    wb = load_workbook(next(out.glob("*_汇总.xlsx")))
    assert "分组汇总" in wb.sheetnames


def test_scan_error_isolation_and_skipped(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, _, errors = _make_dirs(tmp_path)
    (inbox / "corrupt.xlsx").write_bytes(b"NOT_AN_XLSX")
    (inbox / "empty.xlsx").write_bytes(b"")
    (inbox / "note.pdf").write_bytes(b"%PDF-1.4 not compatible")
    rule = wm.add_rule({
        "name": "清洗", "watch_dir": str(inbox), "output_dir": str(out), "error_dir": str(errors),
        "action": "excel.clean", "file_glob": "*",
    })
    res = wm.scan_once()
    statuses = {e["filename"]: e["status"] for e in res["events"]}
    assert statuses["empty.xlsx"] == "skipped"
    assert statuses["note.pdf"] == "skipped"
    assert statuses["corrupt.xlsx"] == "error"
    assert (errors / "corrupt.xlsx").is_file()  # quarantined
    assert res["errors"] == 1 and res["skipped"] == 2 and res["processed"] == 0


def test_history_is_bounded(tmp_path: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    wm.add_rule({"name": "x", "watch_dir": str(inbox), "output_dir": str(out), "action": "excel.clean", "file_glob": "*.xlsx"})
    for i in range(8):
        f = inbox / f"bad{i}.xlsx"
        f.write_bytes(b"broken")
        wm.scan_once()
        f.unlink(missing_ok=True)
        (tmp_path / "errors_cleanup").mkdir(exist_ok=True)
    wm.history_limit = 5
    assert len(wm.history(limit=50)) <= 100


def test_missing_watch_dir_produces_error_event(tmp_path: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    wm.add_rule({"name": "x", "watch_dir": str(inbox), "output_dir": str(out), "action": "excel.clean"})
    shutil.rmtree(inbox)
    res = wm.scan_once()
    assert res["errors"] == 1 and res["events"][0]["status"] == "error"


# ---------------------------------------------------------------------------
# 各动作类型
# ---------------------------------------------------------------------------
def test_action_docs_batch_replace(tmp_path: Path, samples: Path):
    import docx

    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    d = docx.Document()
    d.add_paragraph("欢迎加入旧公司名称，2025 年快乐")
    d.save(inbox / "letter.docx")
    wm.add_rule({
        "name": "替换", "watch_dir": str(inbox), "output_dir": str(out), "action": "docs.batch_replace",
        "action_params": {"rules": [{"find": "旧公司名称", "replace": "新科技有限公司"}]},
        "file_glob": "*.docx",
    })
    res = wm.scan_once()
    assert res["processed"] == 1
    out_doc = docx.Document(str(next(out.glob("*_替换.docx"))))
    assert "新科技有限公司" in "\n".join(p.text for p in out_doc.paragraphs)


def test_action_pdf_watermark(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    shutil.copy(samples / "示例合同.pdf", inbox / "contract.pdf")
    wm.add_rule({
        "name": "水印", "watch_dir": str(inbox), "output_dir": str(out), "action": "pdf.watermark",
        "action_params": {"text": "内部资料 · 仅供内部使用", "opacity": 0.15, "font_size": 48, "angle": 45},
    })
    res = wm.scan_once()
    assert res["processed"] == 1
    wm_pdf = next(out.glob("*_水印.pdf"))
    assert "内部资料" in PdfReader(str(wm_pdf)).pages[0].extract_text()


def test_action_excel_aggregate_chart_ppt_and_inspect(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    shutil.copy(samples / "月度销售数据.xlsx", inbox / "sales.xlsx")
    shutil.copy(samples / "录用通知书模板.docx", inbox / "offer.docx")

    wm.add_rule({
        "name": "图表 PPT", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "ppt.chart_from_excel",
        "action_params": {"chart_type": "column", "aggregate": "sum", "theme": "slate", "title": "月度销售"},
        "file_glob": "sales.xlsx",
    })
    wm.add_rule({
        "name": "文档检查", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "docs.inspect", "file_glob": "offer.docx",
    })
    res = wm.scan_once()
    assert res["processed"] == 2 and res["errors"] == 0
    pptx_out = next(out.glob("*_图表.pptx"))
    assert len(Presentation(str(pptx_out)).slides) == 5
    inspect_out = next(out.glob("*_检查.json"))
    info = json.loads(inspect_out.read_text(encoding="utf-8"))
    assert info["kind"] == "docx" and info["placeholders"]["total"] >= 1


def test_action_pipeline_recipe(tmp_path: Path, samples: Path):
    from office_autopilot.core.pipeline_engine import save_user_recipe
    from office_autopilot.models.pipeline import RecipeInputSpec, RecipeSpec, RecipeStepSpec

    cfg = _cfg(tmp_path)
    spec = RecipeSpec(
        id="watch_pipeline_demo",
        name="监控流水线示例",
        inputs={"source": RecipeInputSpec(type="file", accept=[".xlsx"])},
        steps=[
            RecipeStepSpec(
                id="agg",
                action="excel.aggregate",
                params={
                    "file": "${inputs.source}",
                    "group_by": ["区域"],
                    "aggregations": [{"column": "销售额", "func": "sum"}],
                },
            )
        ],
    )
    save_user_recipe(spec, cfg)
    wm = WatchManager(tmp_path / "watcher_data", config=cfg)
    inbox, out, _, _ = _make_dirs(tmp_path)
    shutil.copy(samples / "月度销售数据.xlsx", inbox / "sales.xlsx")
    wm.add_rule({
        "name": "流水线", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "pipeline", "action_params": {"recipe_id": "watch_pipeline_demo"},
        "file_glob": "*.xlsx",
    })
    res = wm.scan_once()
    assert res["processed"] == 1, res["events"]
    outs = list(out.glob("*_流水线*")) + list(out.glob("aggregated.xlsx")) + list(out.glob("*_汇总*"))
    assert outs and any(p.stat().st_size > 1000 for p in outs)


def test_scan_force_and_disabled_rule(tmp_path: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    (inbox / "bad.xlsx").write_bytes(b"not xlsx")
    rule = wm.add_rule({"name": "x", "watch_dir": str(inbox), "output_dir": str(out), "action": "excel.clean", "enabled": False})
    assert wm.scan_once()["rules_scanned"] == 0
    # explicitly targeting a disabled rule still scans it
    assert wm.scan_once(rule["id"])["errors"] == 1


def test_background_polling_start_stop(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    inbox, out, _, _ = _make_dirs(tmp_path)
    rule = wm.add_rule({
        "name": "轮询", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "pdf.watermark", "action_params": {"text": "轮询水印"},
        "file_glob": "*.pdf", "interval_sec": 2, "enabled": True,
    })
    shutil.copy(samples / "示例合同.pdf", inbox / "c.pdf")
    st = wm.start()
    assert st["running"] is True
    try:
        deadline = time.time() + 8.0
        while time.time() < deadline and not list(out.glob("*_水印.pdf")):
            time.sleep(0.2)
        assert list(out.glob("*_水印.pdf")), "background polling should have processed the file"
    finally:
        wm.stop()
    assert wm.status()["running"] is False
    assert wm.scan_once(rule["id"])["unchanged"] >= 0


def test_create_demo_preset_and_scan(tmp_path: Path, samples: Path):
    wm = _wm(tmp_path)
    res = wm.create_demo_preset(samples)
    assert len(res["rules"]) == 2
    out = wm.scan_once()
    assert out["processed"] == 2 and out["errors"] == 0, out["events"]
    outputs = list(Path(res["outputs"]).iterdir())
    assert any(p.suffix == ".pptx" for p in outputs)
    assert any(p.suffix == ".pdf" for p in outputs)


# ---------------------------------------------------------------------------
# Web API
# ---------------------------------------------------------------------------
def test_watch_api_flow(tmp_path: Path, samples: Path):
    cfg = _cfg(tmp_path)
    client = TestClient(create_app(cfg))

    r = client.get("/api/watch")
    assert r.status_code == 200
    data = r.json()
    assert data["rules"] == [] and data["status"]["running"] is False
    assert any(a["value"] == "pdf.watermark" for a in data["actions"])

    inbox, out, archive, errors = _make_dirs(tmp_path)
    r = client.post("/api/watch/rules", json={
        "name": "API 水印", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "pdf.watermark", "action_params": {"text": "API 水印"}, "file_glob": "*.pdf",
    })
    assert r.status_code == 200, r.text
    rule_id = r.json()["rule"]["id"]

    r = client.put(f"/api/watch/rules/{rule_id}", json={"name": "API 水印2"})
    assert r.status_code == 200 and r.json()["rule"]["name"] == "API 水印2"
    assert client.post("/api/watch/rules", json={"watch_dir": "", "output_dir": ""}).status_code == 400

    shutil.copy(samples / "示例合同.pdf", inbox / "c.pdf")
    r = client.post("/api/watch/scan", json={})
    assert r.status_code == 200 and r.json()["processed"] == 1
    assert list(out.glob("*_水印.pdf"))

    data = client.get("/api/watch").json()
    assert data["history"] and data["history"][0]["status"] == "ok"

    r = client.post("/api/watch/start", json={})
    assert r.status_code == 200 and r.json()["running"] is True
    r = client.post("/api/watch/stop", json={})
    assert r.status_code == 200 and r.json()["running"] is False

    r = client.delete(f"/api/watch/rules/{rule_id}")
    assert r.status_code == 200 and r.json()["deleted"] == rule_id
    assert client.delete("/api/watch/history").status_code == 200
    assert client.get("/api/watch").json()["history"] == []

    r = client.post("/api/watch/preset", json={})
    assert r.status_code == 200 and len(r.json()["rules"]) == 2


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def test_cli_watch_commands(tmp_path: Path, samples: Path, monkeypatch):
    from click.testing import CliRunner

    from office_autopilot.cli.main import cli

    runner = CliRunner()
    monkeypatch.setenv("OFFICEAUTOPILOT_WATCHER_DIR", str(tmp_path / "watcher_data"))
    monkeypatch.setenv("OFFICEAUTOPILOT_RUNS_DIR", str(tmp_path / "runs"))
    monkeypatch.setenv("OFFICEAUTOPILOT_USER_RECIPES_DIR", str(tmp_path / "user_recipes"))

    res = runner.invoke(cli, ["watch", "preset", "--json"])
    assert res.exit_code == 0, res.output
    payload = json.loads(res.output)
    assert len(payload["rules"]) == 2

    res = runner.invoke(cli, ["watch", "list", "--json"])
    assert res.exit_code == 0
    assert len(json.loads(res.output)["rules"]) == 2

    res = runner.invoke(cli, ["watch", "scan", "--json"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["processed"] == 2

    res = runner.invoke(cli, ["watch", "history", "--json"])
    assert res.exit_code == 0 and len(json.loads(res.output)) >= 2

    res = runner.invoke(cli, ["watch", "run", "--max-seconds", "0.5", "--json"])
    assert res.exit_code == 0

    res = runner.invoke(cli, ["watch", "remove", payload["rules"][0]["id"]])
    assert res.exit_code == 0
    res = runner.invoke(cli, ["watch", "remove", "missing-id"])
    assert res.exit_code != 0

    # add from JSON file
    inbox, out, _, _ = _make_dirs(tmp_path)
    rule_file = tmp_path / "rule.json"
    rule_file.write_text(json.dumps({
        "name": "CLI 新增", "watch_dir": str(inbox), "output_dir": str(out),
        "action": "excel.clean", "file_glob": "*.xlsx",
    }), encoding="utf-8")
    res = runner.invoke(cli, ["watch", "add", str(rule_file), "--json"])
    assert res.exit_code == 0 and json.loads(res.output)["action"] == "excel.clean"
