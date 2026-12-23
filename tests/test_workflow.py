import json
import shutil
from pathlib import Path

import pytest

from engine import workflow as wf
from engine.util import EngineError, ValidationError


def _copy_samples(samples, tmp_path):
    base = tmp_path / "base"
    shutil.copytree(samples, base)
    # 清理可能存在的生成产物
    out = base / "工作流输出"
    if out.exists():
        shutil.rmtree(out)
    return base


def test_validate_recipe_and_aliases():
    rec = wf.validate_recipe({"name": "测试", "steps": [{"op": "excel_merge", "inputs": ["a"], "output": "b"}]})
    assert rec["name"] == "测试"
    assert rec["steps"][0]["op"] == "excel.merge"
    assert wf.normalize_op("batch-fill") == "batch.fill"
    assert wf.normalize_op("convert_pdf") == "convert.pdf"
    with pytest.raises(ValidationError) as ei:
        wf.validate_recipe({"steps": []})
    assert ei.value.code == "invalid_recipe"
    with pytest.raises(ValidationError):
        wf.validate_recipe({"steps": [{"op": "format.disk"}]})
    with pytest.raises(ValidationError):
        wf.validate_recipe("not a dict")
    with pytest.raises(ValidationError):
        wf.validate_recipe({"steps": ["x"]})


def test_load_recipe_from_file_and_inline_json(tmp_path):
    p = tmp_path / "r.json"
    p.write_text(json.dumps({"steps": [{"op": "doctor"}]}), encoding="utf-8")
    with pytest.raises(ValidationError):
        wf.load_recipe(p)  # doctor 不是工作流操作
    p2 = tmp_path / "ok.json"
    p2.write_text(json.dumps({"steps": [{"op": "inspect", "inputs": ["a.docx"]}]}), encoding="utf-8")
    assert wf.load_recipe(p2)["steps"][0]["op"] == "inspect"
    assert wf.load_recipe('{"steps":[{"op":"inspect","input":"a.docx"}]}')["steps"][0]["op"] == "inspect"
    with pytest.raises(ValidationError):
        wf.load_recipe("{bad json")


def test_run_sample_workflow_end_to_end(samples, tmp_path):
    base = _copy_samples(samples, tmp_path)
    res = wf.run_workflow(wf.default_workflow_recipe(), base)
    assert res["ok"] is True and res["dry_run"] is False
    assert len(res["steps"]) == 6
    assert all(s["ok"] for s in res["steps"])
    assert [s["op"] for s in res["steps"]] == ["excel.merge", "excel.clean", "excel.summary",
                                               "batch.fill", "word.replace", "ppt.blueprint"]
    out = base / "工作流输出"
    assert (out / "01_合并月报.xlsx").exists()
    assert (out / "02_清洗后月报.xlsx").exists()
    assert (out / "03_部门收支汇总.xlsx").exists()
    docs = list((out / "04_录用通知书").glob("*.docx"))
    assert len(docs) == 12
    assert (out / "04_录用通知书" / "录用通知书_林晓彤.docx").exists()
    assert (out / "05_年份更新" / "员工手册_2025版.docx").exists()
    assert (out / "06_季度汇报.pptx").exists()
    assert len(res["outputs"]) == 19
    # 源文件保持未改动
    from docx import Document
    assert any("2025" in p.text for p in Document(str(base / "员工手册_2025版.docx")).paragraphs)
    # 第二次运行不报错
    res2 = wf.run_workflow(wf.default_workflow_recipe(), base)
    assert res2["ok"] is True


def test_run_workflow_dry_run_writes_nothing(samples, tmp_path):
    base = _copy_samples(samples, tmp_path)
    res = wf.run_workflow(wf.default_workflow_recipe(), base, dry_run=True)
    assert res["dry_run"] is True and res["ok"] is True
    assert res["outputs"] == []
    assert res["would_outputs"]
    assert not (base / "工作流输出").exists()


def test_workflow_rollback_on_failure(samples, tmp_path):
    base = _copy_samples(samples, tmp_path)
    recipe = {
        "name": "会失败的流程",
        "steps": [
            {"op": "excel.merge", "inputs": ["多部门月报_A.xlsx", "多部门月报_B.xlsx"], "output": "out/合并.xlsx"},
            {"op": "word.merge", "inputs": ["不存在的文件.docx"], "output": "out/合并.docx"},
        ],
    }
    before = sorted(p.relative_to(base).as_posix() for p in base.rglob("*"))
    with pytest.raises(EngineError) as ei:
        wf.run_workflow(recipe, base)
    err = ei.value
    assert err.code == "workflow_failed"
    assert err.details["step"] == 2 and err.details["op"] == "word.merge"
    assert "不存在的文件.docx" in err.message
    after = sorted(p.relative_to(base).as_posix() for p in base.rglob("*"))
    assert after == before  # 第 1 步的产物也没有落盘
    assert not (base / "out").exists()


def test_workflow_invalid_ops_and_missing_fields(samples, tmp_path):
    base = _copy_samples(samples, tmp_path)
    with pytest.raises(EngineError) as ei:
        wf.run_workflow({"steps": [{"op": "excel.merge", "inputs": ["多部门月报_A.xlsx"]}]}, base)
    assert ei.value.details["step"] == 1
    assert "output" in ei.value.message
    with pytest.raises(EngineError) as ei2:
        wf.run_workflow({"steps": [{"op": "inspect", "inputs": ["*.nope"]}]}, base)
    assert ei2.value.code == "workflow_failed"
    assert ei2.value.details["step"] == 1
    assert "没有匹配到" in ei2.value.message
    assert not (base / "工作流输出").exists()


def test_workflow_glob_and_chaining(tmp_path):
    from docx import Document

    base = tmp_path / "g"
    base.mkdir()
    for name in ("a.docx", "b.docx"):
        d = Document()
        d.add_paragraph("年份 2025")
        d.save(base / name)
    recipe = {
        "name": "glob",
        "steps": [
            {"op": "word.replace", "inputs": ["*.docx"], "find": "2025", "replace": "2026", "output_dir": "out/rep"},
            {"op": "word.merge", "inputs": ["out/rep/*.docx"], "output": "out/合并.docx", "page_break": False},
            {"op": "word.extract-tables", "inputs": ["out/合并.docx"], "output": "out/tables.xlsx"},
            {"op": "inspect", "inputs": ["out/合并.docx"]},
        ],
    }
    res = wf.run_workflow(recipe, base)
    assert res["steps"][0]["result"]["total_replacements"] == 2
    assert (base / "out" / "合并.docx").exists()
    assert (base / "out" / "tables.xlsx").exists()
    assert res["steps"][3]["result"]["files"][0]["kind"] == "docx"
    # 原文件未被替换（默认不 in_place）
    assert "2025" in "\n".join(p.text for p in Document(str(base / "a.docx")).paragraphs)


def test_workflow_extra_ops(samples, tmp_path):
    base = _copy_samples(samples, tmp_path)
    recipe = {
        "steps": [
            {"op": "excel.split", "input": "多部门月报_A.xlsx", "by": "部门", "output_dir": "o/split"},
            {"op": "excel.summary", "inputs": ["员工名单.xlsx"], "output": "o/sum.xlsx", "group_by": "部门"},
            {"op": "word.extract-images", "input": "录用通知书模板.docx", "output": "o/img.zip"},
            {"op": "ppt.extract", "inputs": ["季度汇报模板.pptx"], "output": "o/outline.xlsx", "md_output": "o/outline.md"},
            {"op": "word.replace", "inputs": ["培训通知_2025版.docx"], "find": "2025", "replace": "2026",
             "output_dir": "o/rep"},
            {"op": "ppt.replace", "inputs": ["季度汇报模板.pptx"], "find": "2025", "replace": "2026",
             "output_dir": "o/pptrep"},
            {"op": "word.merge", "inputs": ["员工手册_2025版.docx", "培训通知_2025版.docx"], "output": "o/m.docx"},
            {"op": "ppt.merge", "inputs": ["季度汇报模板.pptx"], "output": "o/p.pptx"},
            {"op": "word.extract-tables", "inputs": ["录用通知书模板.docx"], "output": "o/t.xlsx"},
        ],
    }
    res = wf.run_workflow(recipe, base)
    assert len(res["steps"]) == 9
    for rel in ["o/sum.xlsx", "o/img.zip", "o/outline.xlsx", "o/outline.md", "o/m.docx", "o/p.pptx", "o/t.xlsx"]:
        assert (base / rel).exists(), rel
    assert list((base / "o" / "split").glob("*.zip"))
    assert (base / "o" / "rep" / "培训通知_2025版.docx").exists()
    assert res["steps"][5]["result"]["total_replacements"] == 0  # 季度汇报模板里没有 2025
