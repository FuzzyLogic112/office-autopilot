from __future__ import annotations

from pathlib import Path

import docx
import openpyxl
from pptx import Presentation

from office_autopilot.config import AppConfig
from office_autopilot.core import converter
from office_autopilot.core.action_registry import ACTION_REGISTRY, get_action_schemas
from office_autopilot.core.pipeline_engine import (
    delete_user_recipe,
    list_recipes,
    load_recipe,
    run_pipeline,
    save_user_recipe,
    validate_recipe,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.pipeline import RecipeInputSpec, RecipeSpec, RecipeStepSpec
from office_autopilot.samples import generate_all_samples


def test_action_registry_has_25_actions_and_schemas():
    assert len(ACTION_REGISTRY) == 25
    schemas = get_action_schemas()
    assert len(schemas) == 25
    ids = {s["action"] for s in schemas}
    assert {
        "excel.merge",
        "excel.split",
        "excel.clean",
        "excel.diff",
        "excel.aggregate",
        "template.render_word",
        "template.render_ppt",
        "docs.extract_word_tables",
        "docs.batch_replace",
        "docs.merge_word",
        "docs.merge_ppt",
        "docs.convert",
        "pdf.merge",
        "pdf.split",
        "pdf.watermark",
        "pdf.encrypt",
        "pdf.decrypt",
        "pdf.extract_text",
        "pdf.extract_tables",
        "pdf.inspect",
        "ppt.blueprint",
        "ppt.chart_from_excel",
        "ppt.extract_outline",
        "docs.extract_images",
        "docs.inspect",
    } == ids


def test_validate_recipe_rejects_unknown_action_and_forward_step_ref():
    bad_action = RecipeSpec(
        id="bad1",
        name="非法动作",
        steps=[RecipeStepSpec(id="s1", action="shell.exec", params={})],
    )
    errs1 = validate_recipe(bad_action)
    assert any("未注册" in e or "不支持" in e for e in errs1)

    forward_ref = RecipeSpec(
        id="bad2",
        name="前向引用",
        inputs={"f": RecipeInputSpec(type="file")},
        steps=[
            RecipeStepSpec(id="s1", action="excel.clean", params={"file": "${steps.s2.primary_output}"}),
            RecipeStepSpec(id="s2", action="excel.clean", params={"file": "${inputs.f}"}),
        ],
    )
    errs2 = validate_recipe(forward_ref)
    assert any("s2" in e for e in errs2)


def test_pipeline_halts_on_partial_success_and_validation_gate(tmp_path: Path):
    # Case A: partial_success in excel.merge stops downstream step by default (on_partial_success='stop')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["部门", "销售额"])
    ws.append(["华东区", 100])
    good = tmp_path / "good.xlsx"
    wb.save(good)
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"corrupt")

    spec_partial = RecipeSpec(
        id="partial_stop",
        name="部分失败中断测试",
        inputs={"files": RecipeInputSpec(type="file_list")},
        steps=[
            RecipeStepSpec(
                id="m",
                action="excel.merge",
                on_partial_success="stop",
                params={"files": "${inputs.files}"},
            ),
            RecipeStepSpec(
                id="agg",
                action="excel.aggregate",
                params={
                    "file": "${steps.m.primary_output}",
                    "group_by": ["部门"],
                    "aggregations": [{"column": "销售额", "func": "sum"}],
                },
            ),
        ],
    )
    sb1 = RunSandbox.create(tmp_path / "runs1", "pipeline.run")
    rep1 = run_pipeline(spec_partial, {"files": [str(good), str(bad)]}, sb1)
    assert rep1.status == "partial_success"
    assert len(rep1.step_reports) == 1  # downstream step 'agg' did NOT execute

    # Case B: fail_on_anomalies=True halts with blocked_by_validation
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.append(["姓名", "日期"])
    ws2.append(["", "不是日期"])
    dirty = tmp_path / "dirty.xlsx"
    wb2.save(dirty)

    spec_gate = RecipeSpec(
        id="gate_test",
        name="校验门禁测试",
        inputs={"f": RecipeInputSpec(type="file")},
        steps=[
            RecipeStepSpec(
                id="clean",
                action="excel.clean",
                fail_on_anomalies=True,
                params={"file": "${inputs.f}", "required_columns": ["姓名"], "date_columns": ["日期"]},
            ),
            RecipeStepSpec(
                id="split",
                action="excel.split",
                params={"file": "${steps.clean.primary_output}", "split_column": "姓名"},
            ),
        ],
    )
    sb2 = RunSandbox.create(tmp_path / "runs2", "pipeline.run")
    rep2 = run_pipeline(spec_gate, {"f": str(dirty)}, sb2)
    assert rep2.status == "blocked_by_validation"
    assert len(rep2.step_reports) == 1


def test_pipeline_skips_optional_libreoffice_step_when_unavailable(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: None)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["部门", "销售额"])
    ws.append(["研发部", 500])
    f = tmp_path / "a.xlsx"
    wb.save(f)

    spec = RecipeSpec(
        id="opt_lo",
        name="无LO跳过测试",
        inputs={"f": RecipeInputSpec(type="file")},
        steps=[
            RecipeStepSpec(
                id="agg",
                action="excel.aggregate",
                params={
                    "file": "${inputs.f}",
                    "group_by": ["部门"],
                    "aggregations": [{"column": "销售额", "func": "sum"}],
                },
            ),
            RecipeStepSpec(
                id="pdf",
                action="docs.convert",
                optional_if_no_libreoffice=True,
                params={"files": ["${steps.agg.primary_output}"], "target_format": "pdf"},
            ),
        ],
    )
    sb = RunSandbox.create(tmp_path / "runs", "pipeline.run")
    rep = run_pipeline(spec, {"f": str(f)}, sb)
    assert rep.status == "success"
    assert any(w.code == "OPTIONAL_STEP_SKIPPED" for w in rep.warnings)


def test_user_recipe_crud(tmp_path: Path):
    cfg = AppConfig(base_dir=tmp_path, recipes_dir=tmp_path / "recipes", user_recipes_dir=tmp_path / "user_recipes")
    cfg.recipes_dir.mkdir(parents=True, exist_ok=True)
    spec = RecipeSpec(id="custom_demo", name="自定义流程", steps=[])
    saved = save_user_recipe(spec, cfg)
    assert saved.exists()
    listed = list_recipes(cfg)
    assert any(r["id"] == "custom_demo" and r["builtin"] is False for r in listed)
    assert delete_user_recipe("custom_demo", cfg) is True
    assert not saved.exists()


def test_e2e_all_three_builtin_recipes_with_generated_samples(tmp_path: Path):
    repo_root = Path(__file__).resolve().parents[1]
    samples = generate_all_samples(tmp_path / "demo_samples")

    # 1. monthly_report_flow
    r1 = load_recipe(repo_root / "src" / "office_autopilot" / "resources" / "recipes" / "monthly_report_flow.yaml")
    assert validate_recipe(r1) == []
    sb1 = RunSandbox.create(tmp_path / "runs", "pipeline.monthly_report_flow")
    rep1 = run_pipeline(
        r1,
        {
            "dept_excels": [str(p) for p in samples["monthly_dept_excels"]],
            "word_template": str(samples["monthly_word_template"][0]),
            "ppt_template": str(samples["monthly_ppt_template"][0]),
            "report_month": "2026年12月",
        },
        sb1,
    )
    assert rep1.status == "success"
    word_outs = [Path(p) for p in rep1.outputs if p.endswith(".docx")]
    ppt_outs = [Path(p) for p in rep1.outputs if p.endswith(".pptx")]
    assert len(word_outs) >= 1
    assert len(ppt_outs) >= 1
    wdoc = docx.Document(str(word_outs[0]))
    assert "2026年12月" in "\n".join(p.text for p in wdoc.paragraphs)
    pdeck = Presentation(str(ppt_outs[0]))
    assert any("2026年12月" in sh.text_frame.text for sh in pdeck.slides[0].shapes if sh.has_text_frame)

    # 2. hr_batch_docs_flow
    r2 = load_recipe(repo_root / "src" / "office_autopilot" / "resources" / "recipes" / "hr_batch_docs_flow.yaml")
    assert validate_recipe(r2) == []
    sb2 = RunSandbox.create(tmp_path / "runs", "pipeline.hr_batch_docs_flow")
    rep2 = run_pipeline(
        r2,
        {
            "roster_excel": str(samples["hr_roster"][0]),
            "notice_template": str(samples["hr_notice_template"][0]),
            "cert_template": str(samples["hr_cert_template"][0]),
        },
        sb2,
        assets_dir=samples["hr_assets_dir"][0],
        allow_local_image_paths=False,
    )
    assert rep2.status == "success"
    assert any(p.endswith(".docx") for p in rep2.outputs)
    assert any(p.endswith(".pptx") for p in rep2.outputs)
    cleaned_xlsx = [Path(p) for p in rep2.outputs if p.endswith("cleaned.xlsx")][0]
    wb_clean = openpyxl.load_workbook(cleaned_xlsx)
    assert wb_clean["校验异常行"].max_row >= 2  # intentionally bad row quarantined

    # 3. form_collect_flow
    r3 = load_recipe(repo_root / "src" / "office_autopilot" / "resources" / "recipes" / "form_collect_flow.yaml")
    assert validate_recipe(r3) == []
    sb3 = RunSandbox.create(tmp_path / "runs", "pipeline.form_collect_flow")
    rep3 = run_pipeline(
        r3,
        {"word_forms": [str(p) for p in samples["form_word_files"]]},
        sb3,
    )
    assert rep3.status == "success"
    ledger = openpyxl.load_workbook(rep3.primary_output)
    assert ledger["汇总数据"].max_row == 4  # header + 3 forms
    assert ledger["缺漏汇总"].max_row >= 2  # 1 form missing phone
