import json
import shutil
import time
from pathlib import Path

import pytest
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader

import cli
from engine.watcher import ACTIONS, WatchManager
from engine.util import ValidationError


def run_json(capsys, argv):
    code = cli.main(argv)
    out = capsys.readouterr().out
    return code, json.loads(out)


def _rule_body(tmp_path, files=None, **over):
    watch = tmp_path / "inbox"
    out = tmp_path / "out"
    watch.mkdir(parents=True, exist_ok=True)
    body = {
        "name": "测试规则",
        "watch_dir": str(watch),
        "output_dir": str(out),
        "file_glob": "*.*",
        "action": "excel_clean",
        "action_params": {},
        "interval_sec": 2,
        "enabled": True,
    }
    body.update(over)
    return body


def _put(tmp_path, name, src=None, data=None):
    inbox = tmp_path / "inbox"
    inbox.mkdir(parents=True, exist_ok=True)
    target = inbox / name
    if src is not None:
        shutil.copy2(src, target)
        time.sleep(0.01)
    if data is not None:
        target.write_bytes(data)
    return target


# ---------------------------------------------------------------------------
# 规则 CRUD 与校验
# ---------------------------------------------------------------------------
def test_rule_crud_and_persistence(tmp_path):
    mgr = WatchManager(tmp_path / "data")
    body = _rule_body(tmp_path, name="清洗月报")
    rule = mgr.add_rule(body)
    assert rule["id"].startswith("watch_") and rule["name"] == "清洗月报"
    assert rule["action"] == "excel_clean" and rule["interval_sec"] == 2 and rule["enabled"] is True
    assert mgr.list_rules()[0]["id"] == rule["id"]
    # 重新实例化可读回（持久化 JSON）
    mgr2 = WatchManager(tmp_path / "data")
    assert mgr2.get_rule(rule["id"])["name"] == "清洗月报"
    # 更新
    upd = mgr2.update_rule(rule["id"], {"name": "新名字", "interval_sec": 9, "enabled": False})
    assert upd["name"] == "新名字" and upd["interval_sec"] == 9 and upd["enabled"] is False
    assert upd["created_at"] == rule["created_at"]
    with pytest.raises(ValidationError) as ei:
        mgr2.update_rule("nope", {"name": "x"})
    assert ei.value.code == "file_not_found"
    # 删除
    assert mgr2.remove_rule(rule["id"])["deleted"] == rule["id"]
    assert mgr2.list_rules() == []
    with pytest.raises(ValidationError) as ei:
        mgr2.remove_rule(rule["id"])
    assert ei.value.code == "file_not_found"


def test_rule_validation_errors(tmp_path):
    mgr = WatchManager(tmp_path / "data")
    base = _rule_body(tmp_path)
    cases = [
        ({**base, "watch_dir": str(tmp_path / "missing")}, "dir_not_found"),
        ({**base, "output_dir": ""}, "missing_field"),
        ({**base, "action": "teleport"}, "invalid_action"),
        ({**base, "interval_sec": 1}, "invalid_options"),
        ({**base, "interval_sec": "abc"}, "invalid_options"),
        ({**base, "action_params": "not-json"}, "invalid_action_params"),
        ({**base, "action": "word_replace", "action_params": {}}, "invalid_action_params"),
        ({**base, "action": "pdf_watermark", "action_params": {"opacity": 0.2}}, "invalid_action_params"),
        ({**base, "action": "excel_summary", "action_params": {}}, "invalid_action_params"),
        ({**base, "action": "excel_to_chart_ppt", "action_params": {"chart_type": "radar"}}, "invalid_action_params"),
        ({**base, "action": "workflow", "action_params": {}}, "invalid_action_params"),
        ({**base, "action": "workflow", "action_params": {"recipe": {"steps": []}}}, "invalid_recipe"),
    ]
    for body, code in cases:
        with pytest.raises(ValidationError) as ei:
            mgr.add_rule(body)
        assert ei.value.code == code, f"{body} -> {ei.value.code}"
    # 默认值：file_glob 缺省 *.*、enabled 缺省 True、interval 缺省 5
    ok = mgr.add_rule({"watch_dir": base["watch_dir"], "output_dir": base["output_dir"], "action": "excel_clean"})
    assert ok["file_glob"] == "*.*" and ok["enabled"] is True and ok["interval_sec"] == 5 and ok["name"]


# ---------------------------------------------------------------------------
# 单次扫描：指纹去重、归档、输出路径、历史
# ---------------------------------------------------------------------------
def test_scan_excel_clean_archive_and_fingerprint(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    rule = mgr.add_rule({
        **_rule_body(tmp_path, name="清洗", archive_dir=str(tmp_path / "archive"),
                     error_dir=str(tmp_path / "errors"), file_glob="*.xlsx"),
        "action": "excel_clean",
        "action_params": {"trim": True, "remove_empty": True, "dedupe_keys": ["记录编号"],
                          "normalize_dates": True, "normalize_numbers": True},
    })
    src = _put(tmp_path, "月报.xlsx", samples / "多部门月报_A.xlsx")
    orig_rows = load_workbook(src).active.max_row
    res = mgr.scan_once()
    assert res["scanned"] == 1 and res["processed"] == 1 and res["errors"] == 0
    evt = res["events"][0]
    assert evt["status"] == "ok" and evt["filename"] == "月报.xlsx"
    out_path = Path(evt["output"])
    assert out_path.exists() and out_path.name == "月报_清洗.xlsx"
    assert out_path.parent == Path(rule["output_dir"])
    wb = load_workbook(out_path)
    assert wb.active.max_row < orig_rows  # 空行 / 重复行已去除
    # 归档：源文件被移走
    assert not src.exists()
    assert (tmp_path / "archive" / "月报.xlsx").exists()
    assert evt["archived"] and evt["sha256"] and evt["size"] > 0 and evt["duration_ms"] >= 0

    # 再次扫描：没有新文件
    res2 = mgr.scan_once()
    assert res2["processed"] == 0 and res2["events"] == []
    # 同路径同内容重新放入（mtime 改变）→ 视为新版本重新处理
    _put(tmp_path, "月报.xlsx", samples / "多部门月报_A.xlsx")
    time.sleep(0.02)
    (tmp_path / "inbox" / "月报.xlsx").touch()
    res3 = mgr.scan_once()
    # 归档目录已有同名文件 → 自动追加 _2
    assert res3["processed"] == 1
    assert (tmp_path / "archive" / "月报_2.xlsx").exists()
    # 相同内容再次放入但 mtime 不同：指纹变化会被再次处理（已覆盖）

    # 历史
    hist = mgr.history(limit=10)
    assert len(hist) == 2 and all(e["status"] == "ok" for e in hist)
    assert hist[0]["time"] >= hist[1]["time"]


def test_scan_unchanged_file_not_reprocessed(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    mgr.add_rule({**_rule_body(tmp_path, file_glob="*.xlsx"), "action": "excel_clean"})
    src = _put(tmp_path, "a.xlsx", samples / "多部门月报_B.xlsx")
    r1 = mgr.scan_once()
    assert r1["processed"] == 1
    assert src.exists()  # 未配置 archive_dir → 源文件保留
    r2 = mgr.scan_once()
    assert r2["scanned"] == 1 and r2["processed"] == 0 and r2["unchanged"] == 1 and r2["events"] == []
    # 修改内容后指纹变化 → 重新处理，输出不覆盖（追加 _2）
    time.sleep(0.01)
    src.write_bytes((samples / "多部门月报_A.xlsx").read_bytes())
    r3 = mgr.scan_once()
    assert r3["processed"] == 1
    outs = sorted(p.name for p in (tmp_path / "out").glob("*.xlsx"))
    assert outs == ["a_清洗.xlsx", "a_清洗_2.xlsx"]


def test_scan_error_isolation_and_skipped(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    rule = mgr.add_rule({
        **_rule_body(tmp_path, archive_dir=str(tmp_path / "archive"),
                     error_dir=str(tmp_path / "errors")),
        "action": "excel_clean",
    })
    # 损坏的 xlsx → error 并隔离
    bad = _put(tmp_path, "坏文件.xlsx", data=b"this is not xlsx")
    empty = _put(tmp_path, "空文件.xlsx", data=b"")
    pdf = _put(tmp_path, "说明.pdf", samples / "示例合同.pdf")
    res = mgr.scan_once()
    by_name = {e["filename"]: e for e in res["events"]}
    assert by_name["坏文件.xlsx"]["status"] == "error"
    assert by_name["坏文件.xlsx"]["error_code"]
    assert "zip" in by_name["坏文件.xlsx"]["detail"].lower() or by_name["坏文件.xlsx"]["detail"]
    assert not bad.exists() and (tmp_path / "errors" / "坏文件.xlsx").exists()
    assert by_name["坏文件.xlsx"]["quarantined"]
    assert by_name["空文件.xlsx"]["status"] == "skipped" and "空文件" in by_name["空文件.xlsx"]["detail"]
    assert by_name["说明.pdf"]["status"] == "skipped" and ".pdf" in by_name["说明.pdf"]["detail"]
    # 未归档（跳过文件不移动）
    assert pdf.exists() and empty.exists()
    # 再次扫描不会重复处理错误/跳过文件（错误文件已隔离移走，剩 2 个跳过文件）
    res2 = mgr.scan_once()
    assert res2["events"] == [] and res2["unchanged"] == 2
    hist = mgr.history(limit=10)
    statuses = [e["status"] for e in hist]
    assert "error" in statuses and statuses.count("skipped") == 2


def test_history_is_bounded(tmp_path):
    mgr = WatchManager(tmp_path / "data", history_limit=3)
    mgr.add_rule({**_rule_body(tmp_path, file_glob="*.xlsx"), "action": "excel_clean"})
    for i in range(5):
        _put(tmp_path, f"f{i}.xlsx", data=b"not an xlsx")  # 每个都会产生 error 事件
    res = mgr.scan_once()
    assert res["errors"] == 5
    hist = mgr.history(limit=100)
    assert len(hist) == 3
    assert [e["filename"] for e in hist] == ["f4.xlsx", "f3.xlsx", "f2.xlsx"]
    assert mgr.clear_history()["cleared"] is True and mgr.history() == []


def test_missing_watch_dir_produces_error_event(tmp_path):
    mgr = WatchManager(tmp_path / "data")
    rule = mgr.add_rule(_rule_body(tmp_path))
    shutil.rmtree(tmp_path / "inbox")
    res = mgr.scan_once(rule["id"])
    assert res["errors"] == 1 and res["events"][0]["status"] == "error"
    assert "不存在" in res["events"][0]["detail"]


# ---------------------------------------------------------------------------
# 全部动作
# ---------------------------------------------------------------------------
def test_action_word_replace(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    mgr.add_rule({**_rule_body(tmp_path, file_glob="*.docx"), "action": "word_replace",
                  "action_params": {"find": "2025", "replace": "2026"}})
    _put(tmp_path, "手册.docx", samples / "员工手册_2025版.docx")
    res = mgr.scan_once()
    assert res["processed"] == 1
    evt = res["events"][0]
    assert evt["output"].endswith("手册_替换.docx") and "替换" in evt["detail"]
    from docx import Document

    doc = Document(evt["output"])
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "2026" in text and "2025" not in text


def test_action_pdf_watermark(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    mgr.add_rule({**_rule_body(tmp_path, file_glob="*.pdf"), "action": "pdf_watermark",
                  "action_params": {"text": "内部资料 · 机器专用", "opacity": 0.2}})
    _put(tmp_path, "合同.pdf", samples / "示例合同.pdf")
    res = mgr.scan_once()
    assert res["processed"] == 1
    out = res["events"][0]["output"]
    assert out.endswith("合同_水印.pdf")
    r = PdfReader(out)
    assert len(r.pages) == 3 and "内部资料" in r.pages[0].extract_text()


def test_action_excel_summary_and_chart_ppt(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    mgr.add_rule({**_rule_body(tmp_path, name="汇总", file_glob="月报*.xlsx"),
                  "action": "excel_summary",
                  "action_params": {"group_by": "部门", "metrics": "收入:sum,工时:avg"}})
    mgr.add_rule({**_rule_body(tmp_path, name="图表", file_glob="销售*.xlsx"),
                  "action": "excel_to_chart_ppt",
                  "action_params": {"chart_type": "bar", "aggregate": "sum", "theme": "warm"}})
    _put(tmp_path, "月报A.xlsx", samples / "多部门月报_A.xlsx")
    _put(tmp_path, "销售.xlsx", samples / "月度销售数据.xlsx")
    res = mgr.scan_once()
    assert res["processed"] == 2 and res["errors"] == 0
    outs = {Path(e["output"]).name: e for e in res["events"]}
    assert "月报A_汇总.xlsx" in outs and "销售_图表.pptx" in outs
    wb = load_workbook(outs["月报A_汇总.xlsx"]["output"])
    assert "分组汇总" in wb.sheetnames
    prs = Presentation(outs["销售_图表.pptx"]["output"])
    assert len(prs.slides) == 5
    assert any(sh.has_chart for s in prs.slides for sh in s.shapes)


def test_action_workflow_recipe(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    recipe = {
        "name": "按区域拆分",
        "steps": [{"op": "excel.split", "input": "月度销售数据.xlsx", "column": "区域",
                   "output_dir": "split"}],
    }
    mgr.add_rule({**_rule_body(tmp_path, file_glob="月度销售数据.xlsx"), "action": "workflow",
                  "action_params": {"recipe": recipe}})
    _put(tmp_path, "月度销售数据.xlsx", samples / "月度销售数据.xlsx")
    res = mgr.scan_once()
    assert res["processed"] == 1, res["events"]
    evt = res["events"][0]
    assert "工作流" in evt["detail"]
    assert len(evt["outputs"]) >= 3
    exts = {Path(p).suffix for p in evt["outputs"]}
    assert exts <= {".xlsx", ".zip"} and ".xlsx" in exts
    for p in evt["outputs"]:
        assert Path(p).exists() and Path(p).parent == tmp_path / "out"


def test_scan_force_and_disabled_rule(tmp_path):
    mgr = WatchManager(tmp_path / "data")
    rule = mgr.add_rule({**_rule_body(tmp_path, file_glob="*.xlsx", enabled=False),
                         "action": "excel_clean"})
    _put(tmp_path, "a.xlsx", data=b"broken")
    # 默认扫描只扫启用规则
    res = mgr.scan_once()
    assert res["scanned"] == 0 and res["rules_scanned"] == 0
    # 显式指定规则 id 时即使停用也会扫描
    res2 = mgr.scan_once(rule["id"])
    assert res2["errors"] == 1 and res2["rules_scanned"] == 1
    # force 忽略指纹
    res3 = mgr.scan_once(rule["id"], force=True)
    assert res3["errors"] == 1


# ---------------------------------------------------------------------------
# 后台轮询与示例预设
# ---------------------------------------------------------------------------
def test_background_polling_start_stop(tmp_path):
    mgr = WatchManager(tmp_path / "data")
    mgr.add_rule({**_rule_body(tmp_path, file_glob="*.xlsx", interval_sec=2),
                  "action": "excel_clean"})
    st = mgr.start()
    assert st["running"] is True
    try:
        _put(tmp_path, "bg.xlsx", data=b"broken")
        deadline = time.time() + 8
        out = None
        while time.time() < deadline:
            hist = mgr.history()
            if hist:
                out = hist[0]
                break
            time.sleep(0.15)
        assert out is not None and out["filename"] == "bg.xlsx" and out["status"] == "error"
    finally:
        st2 = mgr.stop()
    assert st2["running"] is False
    # 停止后不再轮询
    count = len(mgr.history(limit=100))
    _put(tmp_path, "after.xlsx", data=b"broken")
    time.sleep(1.2)
    assert len(mgr.history(limit=100)) == count


def test_create_demo_preset_and_scan(samples, tmp_path):
    mgr = WatchManager(tmp_path / "data")
    preset = mgr.create_demo_preset(samples)
    assert len(preset["rules"]) == 2
    inbox = Path(preset["inbox"])
    assert (inbox / "月度销售数据.xlsx").exists() and (inbox / "示例合同.pdf").exists()
    # 原示例目录未被移动
    assert (samples / "月度销售数据.xlsx").exists() and (samples / "示例合同.pdf").exists()
    res = mgr.scan_once()
    assert res["processed"] == 2 and res["errors"] == 0
    names = sorted(e["output"].split("/")[-1] for e in res["events"])
    assert names == ["月度销售数据_图表.pptx", "示例合同_水印.pdf"]
    assert Path(preset["outputs"]).joinpath("月度销售数据_图表.pptx").exists()
    assert Path(preset["archive"]).joinpath("月度销售数据.xlsx").exists()
    # 再次预设可重新触发
    mgr.create_demo_preset(samples)
    res2 = mgr.scan_once()
    assert res2["processed"] == 2


# ---------------------------------------------------------------------------
# Web API
# ---------------------------------------------------------------------------
def test_watch_api_flow(app_env, tmp_path):
    c = app_env["client"]
    # 初始为空
    g = c.get("/api/watch").get_json()
    assert g["ok"] is True and g["data"]["rules"] == [] and g["data"]["status"]["running"] is False
    assert {a["value"] for a in g["data"]["actions"]} == set(ACTIONS)

    inbox = tmp_path / "api_inbox"
    inbox.mkdir()
    out_dir = tmp_path / "api_out"
    (inbox / "bad.xlsx").write_bytes(b"broken")
    r = c.post("/api/watch/rules", json={
        "name": "API 规则", "watch_dir": str(inbox), "output_dir": str(out_dir),
        "file_glob": "*.xlsx", "action": "excel_clean", "interval_sec": 2,
    }).get_json()
    assert r["ok"] is True
    rid = r["data"]["rule"]["id"]

    # 校验错误
    r = c.post("/api/watch/rules", json={"watch_dir": str(tmp_path / "nope"),
                                         "output_dir": str(out_dir), "action": "excel_clean"}).get_json()
    assert r["ok"] is False and r["error"]["code"] == "dir_not_found"

    # 手动扫描一次
    r = c.post("/api/watch/scan", json={}).get_json()
    assert r["ok"] is True and r["data"]["errors"] == 1 and r["data"]["events"][0]["filename"] == "bad.xlsx"
    g = c.get("/api/watch").get_json()["data"]
    assert len(g["history"]) == 1 and g["history"][0]["status"] == "error"

    # 更新（停用）
    r = c.put(f"/api/watch/rules/{rid}", json={"enabled": False, "name": "改名规则"}).get_json()
    assert r["ok"] is True and r["data"]["rule"]["enabled"] is False and r["data"]["rule"]["name"] == "改名规则"

    # 启动 / 停止后台轮询
    r = c.post("/api/watch/start", json={}).get_json()
    assert r["ok"] is True and r["data"]["running"] is True
    r = c.post("/api/watch/stop", json={}).get_json()
    assert r["ok"] is True and r["data"]["running"] is False

    # 预设示例 + 扫描
    r = c.post("/api/watch/preset", json={}).get_json()
    assert r["ok"] is True and len(r["data"]["rules"]) == 2
    r = c.post("/api/watch/scan", json={}).get_json()
    assert r["ok"] is True and r["data"]["processed"] == 2
    g = c.get("/api/watch").get_json()["data"]
    assert len(g["rules"]) == 3 and len(g["history"]) >= 3

    # 清空历史 / 删除规则
    assert c.delete("/api/watch/history").get_json()["ok"] is True
    assert c.get("/api/watch").get_json()["data"]["history"] == []
    assert c.delete(f"/api/watch/rules/{rid}").get_json()["ok"] is True
    assert c.delete(f"/api/watch/rules/{rid}").get_json()["ok"] is False


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def test_cli_watch_commands(capsys, samples, tmp_path):
    data_dir = tmp_path / "wdata"
    inbox = tmp_path / "cli_inbox"
    inbox.mkdir()
    out_dir = tmp_path / "cli_out"
    (inbox / "a.xlsx").write_bytes(b"broken")

    code, p = run_json(capsys, [
        "watch", "add", "--name", "CLI 规则", "--watch-dir", str(inbox),
        "--output-dir", str(out_dir), "--error-dir", str(tmp_path / "cli_err"),
        "--glob", "*.xlsx", "--action", "excel_clean", "--interval", "2",
        "--data-dir", str(data_dir), "--json",
    ])
    assert code == 0 and p["ok"] is True
    rid = p["data"]["id"]

    code, p = run_json(capsys, ["watch", "list", "--data-dir", str(data_dir), "--json"])
    assert code == 0 and len(p["data"]["rules"]) == 1 and p["data"]["status"]["running"] is False

    # 人类可读 list
    assert cli.main(["watch", "list", "--data-dir", str(data_dir)]) == 0
    assert "CLI 规则" in capsys.readouterr().out

    code, p = run_json(capsys, ["watch", "scan", "--data-dir", str(data_dir), "--json"])
    assert code == 0 and p["data"]["errors"] == 1
    assert (tmp_path / "cli_err" / "a.xlsx").exists()
    hist = json.loads(capsys.readouterr().out) if False else p["data"]["events"]
    assert hist[0]["status"] == "error"

    # watch run --max-seconds（启动即扫描，迅速完成）
    (inbox / "b.xlsx").write_bytes(b"broken2")
    code, p = run_json(capsys, ["watch", "run", "--max-seconds", "1.5",
                                "--data-dir", str(data_dir), "--json"])
    assert code == 0 and p["data"]["errors"] == 1 and p["data"]["events"]
    assert p["data"]["running"] is False

    code, p = run_json(capsys, ["watch", "remove", rid, "--data-dir", str(data_dir), "--json"])
    assert code == 0 and p["data"]["deleted"] == rid

    # 错误：不存在的规则 / 目录 / 参数
    code, p = run_json(capsys, ["watch", "remove", "missing", "--data-dir", str(data_dir), "--json"])
    assert code == 1 and p["error"]["code"] == "file_not_found"
    code, p = run_json(capsys, ["watch", "add", "--watch-dir", str(tmp_path / "nope"),
                                "--output-dir", str(out_dir), "--action", "excel_clean",
                                "--data-dir", str(data_dir), "--json"])
    assert code == 1 and p["error"]["code"] == "dir_not_found"
    with pytest.raises(SystemExit) as ei:
        cli.main(["watch", "add", "--json"])
    assert ei.value.code == 2
