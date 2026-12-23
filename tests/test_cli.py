import json
import zipfile
from pathlib import Path

import pytest

import cli


def run_json(capsys, argv):
    code = cli.main(argv)
    out = capsys.readouterr().out
    return code, json.loads(out)


def test_cli_doctor_and_version(capsys):
    code, payload = run_json(capsys, ["doctor", "--json"])
    assert code == 0 and payload["ok"] is True
    assert payload["data"]["zero_ai"] is True
    assert payload["data"]["all_required_ok"] is True

    assert cli.main(["doctor"]) == 0
    assert "环境自检" in capsys.readouterr().out

    with pytest.raises(SystemExit) as ei:
        cli.main(["--version"])
    assert ei.value.code == 0


def test_cli_make_samples(capsys, tmp_path):
    out = tmp_path / "s"
    code, payload = run_json(capsys, ["make-samples", "--out", str(out), "--json"])
    assert code == 0 and payload["data"]["count"] == 13
    assert (out / "员工名单.xlsx").exists()


def test_cli_inspect_ok_and_bad(capsys, samples, tmp_path):
    code, payload = run_json(capsys, ["inspect", str(samples / "录用通知书模板.docx"), "--json"])
    assert code == 0 and payload["ok"] is True
    assert payload["data"]["valid"] is True
    assert "姓名" in payload["data"]["placeholders"]["names"]

    code2, payload2 = run_json(capsys, ["inspect", str(samples / "录用通知书模板.docx"), "--strict", "--json"])
    assert code2 == 1 and payload2["ok"] is True and payload2["data"]["strict_failed"] is True

    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"not a docx")
    code3, payload3 = run_json(capsys, ["inspect", str(bad), "--json"])
    assert code3 == 1 and payload3["ok"] is False
    assert payload3["error"]["code"] == "invalid_document"

    code4, payload4 = run_json(capsys, ["inspect", str(tmp_path / "missing.docx"), "--json"])
    assert code4 == 1 and payload4["ok"] is False
    assert payload4["error"]["code"] == "file_not_found"

    assert cli.main(["inspect", str(samples / "录用通知书模板.docx")]) == 0
    assert "占位符" in capsys.readouterr().out


def test_cli_batch_fill(capsys, samples, tmp_path):
    out = tmp_path / "out"
    code, payload = run_json(capsys, [
        "batch-fill", "-t", str(samples / "录用通知书模板.docx"), "-d", str(samples / "员工名单.xlsx"),
        "-o", str(out), "--limit", "2", "--filename-pattern", "通知书_{{姓名}}.docx", "--json",
    ])
    assert code == 0 and payload["ok"] is True
    assert payload["data"]["generated"] == 2
    assert Path(payload["data"]["zip"]).exists()
    assert sorted(p.name for p in out.glob("*.docx")) == ["通知书_林晓彤.docx", "通知书_陈志远.docx"]

    # strict + 手工取消映射 → 未映射报错 → 退出码 1
    code2, payload2 = run_json(capsys, [
        "batch-fill", "-t", str(samples / "录用通知书模板.docx"), "-d", str(samples / "员工名单.xlsx"),
        "-o", str(tmp_path / "o2"), "--mapping", '{"姓名": ""}', "--strict", "--json",
    ])
    assert code2 == 1 and payload2["error"]["code"] == "unmapped_placeholders"

    code3, payload3 = run_json(capsys, [
        "batch-fill", "-t", str(samples / "录用通知书模板.docx"), "-d", str(samples / "员工名单.xlsx"),
        "-o", str(tmp_path / "o3"), "--mapping", "not-json", "--json",
    ])
    assert code3 == 1 and payload3["error"]["code"] == "invalid_json"


def test_cli_excel_commands(capsys, samples, tmp_path):
    merged = tmp_path / "m.xlsx"
    code, p = run_json(capsys, ["excel", "merge", "-i", str(samples / "多部门月报_A.xlsx"),
                                str(samples / "多部门月报_B.xlsx"), str(samples / "客户回款_C.csv"),
                                "-o", str(merged), "--json"])
    assert code == 0 and p["data"]["rows"] == 19

    cleaned = tmp_path / "c.xlsx"
    code, p = run_json(capsys, ["excel", "clean", "-i", str(merged), "-o", str(cleaned),
                                "--dedupe-by", "记录编号", "--normalize-dates", "--normalize-numbers", "--json"])
    assert code == 0 and p["data"]["rows_after"] == 17 and p["data"]["removed_duplicates"] == 2

    summary = tmp_path / "s.xlsx"
    code, p = run_json(capsys, ["excel", "summary", "-i", str(cleaned), "-o", str(summary),
                                "--group-by", "部门", "--metrics", "收入:sum,工时:avg", "--json"])
    assert code == 0 and p["data"]["groups"] == 5
    # JSON 数组形式指标
    code, p = run_json(capsys, ["excel", "summary", "-i", str(cleaned), "-o", str(summary),
                                "--group-by", "部门", "--metrics", '[{"column":"收入","agg":"max"}]', "--json"])
    assert code == 0 and p["data"]["metrics"][0]["agg"] == "max"

    code, p = run_json(capsys, ["excel", "split", "-i", str(cleaned), "--by", "部门", "-o", str(tmp_path / "sp"), "--json"])
    assert code == 0 and len(p["data"]["groups"]) == 5 and Path(p["data"]["zip"]).exists()

    code, p = run_json(capsys, ["excel", "split", "-i", str(cleaned), "--by", "不存在", "-o", str(tmp_path / "sp2"), "--json"])
    assert code == 1 and p["error"]["code"] == "column_not_found"

    # 人类可读输出
    assert cli.main(["excel", "merge", "-i", str(samples / "多部门月报_A.xlsx"), "-o", str(tmp_path / "hm.xlsx")]) == 0
    assert "已合并" in capsys.readouterr().out


def test_cli_word_commands(capsys, samples, tmp_path):
    code, p = run_json(capsys, ["word", "replace", "-i", str(samples / "员工手册_2025版.docx"),
                                str(samples / "培训通知_2025版.docx"), "--find", "2025", "--replace", "2026",
                                "--dry-run", "--json"])
    assert code == 0 and p["data"]["total_replacements"] == 14 and p["data"]["dry_run"] is True

    out_dir = tmp_path / "rep"
    code, p = run_json(capsys, ["word", "replace", "-i", str(samples / "员工手册_2025版.docx"),
                                "--find", "2025", "--replace", "2026", "--output-dir", str(out_dir), "--json"])
    assert code == 0 and p["data"]["total_replacements"] == 6
    assert (out_dir / "员工手册_2025版.docx").exists()

    merged = tmp_path / "m.docx"
    code, p = run_json(capsys, ["word", "merge", "-i", str(samples / "员工手册_2025版.docx"),
                                str(samples / "培训通知_2025版.docx"), "-o", str(merged), "--no-page-break", "--json"])
    assert code == 0 and p["data"]["merged"] == 2 and p["data"]["page_break"] is False

    tables = tmp_path / "t.xlsx"
    code, p = run_json(capsys, ["word", "extract-tables", "-i", str(samples / "录用通知书模板.docx"),
                                "-o", str(tables), "--json"])
    assert code == 0 and p["data"]["count"] == 1

    imgs = tmp_path / "i.zip"
    code, p = run_json(capsys, ["word", "extract-images", "-i", str(samples / "录用通知书模板.docx"),
                                "-o", str(imgs), "--json"])
    assert code == 0 and p["data"]["count"] == 1 and imgs.exists()

    code, p = run_json(capsys, ["word", "merge", "-i", str(samples / "员工名单.xlsx"), "-o", str(merged), "--json"])
    assert code == 1 and p["error"]["code"] == "unsupported_file_type"


def test_cli_ppt_commands(capsys, samples, tmp_path):
    xt = tmp_path / "o.xlsx"
    md = tmp_path / "o.md"
    code, p = run_json(capsys, ["ppt", "extract", "-i", str(samples / "季度汇报模板.pptx"),
                                "-o", str(xt), "--md", str(md), "--json"])
    assert code == 0 and p["data"]["slides_count"] == 4 and xt.exists() and md.exists()

    deck = tmp_path / "deck.pptx"
    code, p = run_json(capsys, ["ppt", "blueprint", str(samples / "演示蓝图.json"), "-o", str(deck),
                                "--theme", "warm", "--json"])
    assert code == 0 and p["data"]["slides"] == 7 and p["data"]["theme"] == "warm" and deck.exists()

    code, p = run_json(capsys, ["ppt", "replace", "-i", str(samples / "季度汇报模板.pptx"),
                                "--find", "2025", "--replace", "2026", "--dry-run", "--json"])
    assert code == 0 and p["data"]["total_replacements"] == 0

    code, p = run_json(capsys, ["ppt", "merge", "-i", str(deck), str(deck), "-o", str(tmp_path / "mm.pptx"), "--json"])
    assert code == 0 and p["data"]["slides"] == 14

    code, p = run_json(capsys, ["ppt", "extract", "-i", str(samples / "季度汇报模板.pptx"), "--json"])
    assert code == 1 and p["error"]["code"] == "missing_output"


def test_cli_workflow_commands(capsys, samples, tmp_path):
    import shutil

    base = tmp_path / "base"
    shutil.copytree(samples, base)
    if (base / "工作流输出").exists():
        shutil.rmtree(base / "工作流输出")
    recipe_path = base / "示例工作流.json"

    code, p = run_json(capsys, ["workflow", "validate", str(recipe_path), "--json"])
    assert code == 0 and p["data"]["valid"] is True and len(p["data"]["steps"]) == 6

    code, p = run_json(capsys, ["workflow", "run", str(recipe_path), "--base-dir", str(base), "--dry-run", "--json"])
    assert code == 0 and p["data"]["dry_run"] is True and not (base / "工作流输出").exists()

    code, p = run_json(capsys, ["workflow", "run", str(recipe_path), "--base-dir", str(base), "--json"])
    assert code == 0 and len(p["data"]["steps"]) == 6 and len(p["data"]["outputs"]) == 19
    assert (base / "工作流输出" / "06_季度汇报.pptx").exists()

    bad = tmp_path / "bad.json"
    bad.write_text('{"steps":[{"op":"nope"}]}', encoding="utf-8")
    code, p = run_json(capsys, ["workflow", "run", str(bad), "--base-dir", str(base), "--json"])
    assert code == 1 and p["error"]["code"] == "invalid_recipe"

    assert cli.main(["workflow", "validate", str(recipe_path)]) == 0
    assert "配方有效" in capsys.readouterr().out


def test_cli_convert_pdf(capsys, samples, tmp_path):
    code = cli.main(["convert-pdf", "-i", str(samples / "员工名单.xlsx"), "-o", str(tmp_path / "pdf"), "--json"])
    out = capsys.readouterr().out
    payload = json.loads(out)
    if code == 1:
        assert payload["ok"] is False and payload["error"]["code"] == "libreoffice_not_found"
    else:
        assert code == 0 and payload["data"]["converted"] == 1


def test_cli_bad_args_exit_2(capsys):
    with pytest.raises(SystemExit) as ei:
        cli.main(["inspect", "--json"])  # 缺少 file
    assert ei.value.code == 2
    out = capsys.readouterr().out
    payload = json.loads(out)
    assert payload["ok"] is False and payload["error"]["code"] == "bad_args"

    with pytest.raises(SystemExit) as ei2:
        cli.main(["no-such-command"])
    assert ei2.value.code == 2

    # 没带子命令时打印帮助（退出码 2）
    assert cli.main(["excel"]) == 2
    capsys.readouterr()
