from __future__ import annotations

import json
import sys
import threading
import time
import webbrowser
from pathlib import Path
from typing import Any

import click

from office_autopilot import __version__
from office_autopilot.config import AppConfig, get_config
from office_autopilot.core.converter import convert_documents, get_capabilities
from office_autopilot.core.doc_tools import (
    batch_replace_docs,
    extract_word_tables,
    merge_ppt_decks,
    merge_word_docs,
)
from office_autopilot.core.excel_ops import (
    aggregate_excel,
    clean_excel,
    diff_excels,
    merge_excels,
    split_excel,
)
from office_autopilot.core.pipeline_engine import (
    list_recipes,
    load_recipe,
    run_pipeline,
    validate_recipe,
)
from office_autopilot.core.ppt_template import inspect_ppt_template, render_ppt_batch
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import inspect_word_template, render_word_batch
from office_autopilot.models.common import RunReport
from office_autopilot.models.docs import (
    BatchReplaceParams,
    ConvertParams,
    MergePptParams,
    MergeWordParams,
    ReplaceRule,
    WordExtractTablesParams,
)
from office_autopilot.models.excel import (
    AggregationSpec,
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)
from office_autopilot.models.template import (
    ChartBinding,
    ImageColumnSpec,
    PptRenderParams,
    TableBinding,
    WordRenderParams,
)
from office_autopilot.core.ported_actions import (
    run_docs_extract_images,
    run_docs_inspect,
    run_pdf_decrypt,
    run_pdf_encrypt,
    run_pdf_extract_tables,
    run_pdf_extract_text,
    run_pdf_inspect,
    run_pdf_merge,
    run_pdf_split,
    run_pdf_watermark,
    run_ppt_blueprint,
    run_ppt_chart_from_excel,
    run_ppt_extract_outline,
)
from office_autopilot.core.watcher import WATCH_ACTIONS, WatchManager
from office_autopilot.samples import generate_all_samples


def _ensure_utf8_stdio() -> None:
    """Force UTF-8 on stdout/stderr when the stream supports it.

    Frozen Windows executables (PyInstaller) ignore PYTHONIOENCODING and keep the
    console/pipe default encoding (often cp1252), so printing Chinese paths/labels
    raises UnicodeEncodeError. Guarded because streams may be closed, replaced, or
    be test capture objects without a working reconfigure().
    """
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None:
            continue
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _write_utf8_bytes(stream: Any, text: str) -> bool:
    """Write text as UTF-8 bytes to a stream's binary buffer, if it has one."""
    buffer = getattr(stream, "buffer", None)
    if buffer is None:
        return False
    try:
        buffer.write((text + "\n").encode("utf-8", errors="replace"))
        flush = getattr(buffer, "flush", None)
        if flush is not None:
            flush()
        return True
    except Exception:
        return False


def _emit_text(text: str, *, err: bool = False) -> None:
    """click.echo that does not crash on a non-UTF-8 stream (e.g. cp1252)."""
    stream = sys.stderr if err else sys.stdout
    try:
        click.echo(text, err=err)
    except UnicodeEncodeError:
        if _write_utf8_bytes(stream, text):
            return
        escaped = text.encode("ascii", errors="backslashreplace").decode("ascii")
        click.echo(escaped, err=err)


def _emit_report(report: RunReport, as_json: bool) -> None:
    if as_json:
        payload = report.model_dump_json(indent=2)
        try:
            click.echo(payload)
        except UnicodeEncodeError:
            if not _write_utf8_bytes(sys.stdout, payload):
                # Valid JSON that any single-byte stream can encode.
                ascii_json = json.dumps(report.model_dump(mode="json"), ensure_ascii=True, indent=2)
                click.echo(ascii_json)
    else:
        _emit_text(f"[{report.status}] {report.action} (run_id={report.run_id}, {report.duration_ms}ms)")
        if report.primary_output:
            _emit_text(f"主输出：{report.primary_output}")
        if report.outputs:
            _emit_text(f"全部产物（{len(report.outputs)}）：")
            for p in report.outputs:
                _emit_text(f"  - {p}")
        if report.warnings:
            _emit_text(f"警告（{len(report.warnings)}）：")
            for w in report.warnings[:10]:
                _emit_text(f"  ! [{w.code}] {w.message}")
        if report.error:
            _emit_text(f"错误：{report.error}", err=True)
    if report.status in {"failed", "blocked_by_validation"}:
        sys.exit(1)


def _make_sandbox(runs_dir: str | None, action: str) -> RunSandbox:
    cfg = get_config()
    base = Path(runs_dir).resolve() if runs_dir else cfg.runs_dir
    return RunSandbox.create(base, action)


def _parse_kv_pairs(items: tuple[str, ...]) -> dict[str, str]:
    out: dict[str, str] = {}
    for item in items:
        if "=" not in item:
            raise click.BadParameter(f"键值对格式应为 key=value，收到：{item}")
        k, v = item.split("=", 1)
        out[k.strip()] = v.strip()
    return out


@click.group(help="OfficeAutoPilot（办公自动驾驶）— 纯本地、零 AI 的 Word/PPT/Excel 自动化工具。")
@click.version_option(version=__version__, prog_name="officeautopilot")
def cli() -> None:
    _ensure_utf8_stdio()


@cli.command("doctor", help="检测运行环境（Python、LibreOffice、中文字体、支持格式）。")
@click.option("--json", "as_json", is_flag=True, help="以 JSON 格式输出检测结果。")
def cmd_doctor(as_json: bool) -> None:
    caps = get_capabilities()
    if as_json:
        _emit_text(json.dumps(caps, ensure_ascii=False, indent=2))
    else:
        _emit_text("OfficeAutoPilot 环境自检：")
        _emit_text(f"  Python 版本      : {caps['python_version']}")
        _emit_text(f"  离线零 AI 模式   : 是（ai_enabled={caps['ai_enabled']}）")
        _emit_text(
            f"  LibreOffice      : {'可用 - ' + str(caps['libreoffice_path']) if caps['libreoffice_available'] else '未检测到（仅禁用转 PDF/旧格式转换）'}"
        )
        _emit_text(f"  中文字体         : {caps['cjk_font'] or '未检测到常见中文字体'}{'（内置字体）' if caps.get('cjk_font_bundled') else ''}")
        _emit_text(f"  PDF 工具箱       : 可用（纯 Python，无需 LibreOffice）")
        _emit_text(f"  PDF 图片渲染器   : {caps['pdf_renderer']}")


@cli.command("init-samples", help="生成 3 套完整中文办公演示样例数据（月报 / 人事制证 / Word 登记表）。")
@click.option("--out", "out_dir", default="demo_data", show_default=True, help="样例输出目录。")
def cmd_init_samples(out_dir: str) -> None:
    target = Path(out_dir).resolve()
    res = generate_all_samples(target)
    total = sum(len(v) for v in res.values())
    _emit_text(f"已在 {target} 生成 {total} 项演示样例。")


@cli.command("serve", help="启动本地离线 Web 工作台。")
@click.option("--host", default="127.0.0.1", show_default=True, help="监听地址（默认仅本机回环）。")
@click.option("--port", default=8765, type=int, show_default=True, help="监听端口。")
@click.option("--no-browser", is_flag=True, help="启动后不自动打开浏览器。")
@click.option("--runs-dir", default=None, help="自定义任务运行与产物存放目录。")
def cmd_serve(host: str, port: int, no_browser: bool, runs_dir: str | None) -> None:
    import uvicorn
    from office_autopilot.web.app import create_app

    if host not in {"127.0.0.1", "localhost", "::1"}:
        _emit_text(
            f"安全提示：你正在将本地工作台绑定到非回环地址 {host}（局域网设备可访问且无登录鉴权），请仅在可信内网使用！"
        )

    cfg = get_config()
    extra_hosts = cfg.trusted_hosts + ((host,) if host not in {"127.0.0.1", "localhost", "::1"} else ())
    if host == "0.0.0.0":
        extra_hosts = extra_hosts + ("0.0.0.0",)
    cfg = AppConfig(
        base_dir=cfg.base_dir,
        runs_dir=Path(runs_dir).resolve() if runs_dir else cfg.runs_dir,
        recipes_dir=cfg.recipes_dir,
        user_recipes_dir=cfg.user_recipes_dir,
        watcher_dir=cfg.watcher_dir,
        trusted_hosts=extra_hosts,
    )

    app = create_app(cfg)
    url = f"http://{'127.0.0.1' if host == '0.0.0.0' else host}:{port}"
    _emit_text(f"OfficeAutoPilot 本地工作台启动中：{url}")

    if not no_browser:
        def _open() -> None:
            time.sleep(0.8)
            webbrowser.open(url)

        threading.Thread(target=_open, daemon=True).start()

    uvicorn.run(app, host=host, port=port, log_level="warning")


# ---------------- Excel Subcommands ----------------


@cli.group("excel", help="Excel 批处理命令（合并 / 拆表 / 清洗 / 对比 / 汇总）。")
def excel_group() -> None:
    pass


@excel_group.command("merge", help="合并多个 Excel 文件。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--sheet-mode", type=click.Choice(["first", "all", "named"]), default="first")
@click.option("--sheet-name", default=None)
@click.option("--header-row", default=1, type=int)
@click.option("--align", type=click.Choice(["union", "intersection"]), default="union")
@click.option("--no-source-cols", is_flag=True)
@click.option("--output-name", default="merged.xlsx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_excel_merge(files, sheet_mode, sheet_name, header_row, align, no_source_cols, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "excel.merge")
    params = ExcelMergeParams(
        sheet_mode=sheet_mode,
        sheet_name=sheet_name,
        header_row=header_row,
        align=align,
        add_source_cols=not no_source_cols,
        output_name=output_name,
    )
    _emit_report(merge_excels([Path(f) for f in files], params, sb), as_json)


@excel_group.command("split", help="按列将单个 Excel 拆分为多个独立表格。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--column", "split_column", required=True, help="拆分依据列名。")
@click.option("--sheet-name", default=None)
@click.option("--header-row", default=1, type=int)
@click.option("--empty-group", default="未分类")
@click.option("--pattern", default="{group}.xlsx")
@click.option("--no-zip", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_excel_split(file, split_column, sheet_name, header_row, empty_group, pattern, no_zip, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "excel.split")
    params = ExcelSplitParams(
        sheet_name=sheet_name,
        header_row=header_row,
        split_column=split_column,
        empty_group_name=empty_group,
        filename_pattern=pattern,
        bundle_zip=not no_zip,
    )
    _emit_report(split_excel(Path(file), params, sb), as_json)


@excel_group.command("clean", help="按规则清洗 Excel 并输出校验异常清单。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--sheet-name", default=None)
@click.option("--header-row", default=1, type=int)
@click.option("--dedup", multiple=True, help="去重依据列（可重复指定）。")
@click.option("--date-col", multiple=True, help="日期规范列。")
@click.option("--date-format", default="%Y-%m-%d")
@click.option("--numeric-col", multiple=True, help="数值清洗列。")
@click.option("--required-col", multiple=True, help="必填非空列。")
@click.option("--drop-invalid", is_flag=True, help="将异常行从清洗结果中隔离移出。")
@click.option("--normalize-dates", is_flag=True, help="自动规范所有日期文本。")
@click.option("--normalize-numbers", is_flag=True, help="自动规范所有数字文本（保留前导零编号）。")
@click.option("--keep-col", "keep_cols", multiple=True, help="仅保留指定列（可重复）。")
@click.option("--rename", "renames", multiple=True, help="列改名，格式 原列名=新列名。")
@click.option("--output-name", default="cleaned.xlsx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_excel_clean(
    file, sheet_name, header_row, dedup, date_col, date_format, numeric_col, required_col, drop_invalid,
    normalize_dates, normalize_numbers, keep_cols, renames, output_name, runs_dir, as_json
):
    sb = _make_sandbox(runs_dir, "excel.clean")
    params = ExcelCleanParams(
        sheet_name=sheet_name,
        header_row=header_row,
        dedup_columns=list(dedup),
        date_columns=list(date_col),
        date_format=date_format,
        numeric_columns=list(numeric_col),
        required_columns=list(required_col),
        drop_invalid_rows=drop_invalid,
        normalize_dates=normalize_dates,
        normalize_numbers=normalize_numbers,
        keep_columns=list(keep_cols),
        rename_columns=_parse_kv_pairs(renames),
        output_name=output_name,
    )
    _emit_report(clean_excel(Path(file), params, sb), as_json)


@excel_group.command("diff", help="按主键列对比两份 Excel 差异。")
@click.argument("old_file", type=click.Path(exists=True, dir_okay=False))
@click.argument("new_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--key", "keys", multiple=True, required=True, help="主键列名（可多次指定复合主键）。")
@click.option("--compare", "compare_cols", multiple=True, help="指定对比列（默认全部公共列）。")
@click.option("--output-name", default="diff_report.xlsx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_excel_diff(old_file, new_file, keys, compare_cols, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "excel.diff")
    params = ExcelDiffParams(
        key_columns=list(keys),
        compare_columns=list(compare_cols),
        output_name=output_name,
    )
    _emit_report(diff_excels(Path(old_file), Path(new_file), params, sb), as_json)


@excel_group.command("aggregate", help="按分组列聚合汇总 Excel。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--group-by", multiple=True, required=True, help="分组列名。")
@click.option("--agg", multiple=True, required=True, help="聚合规则，格式 列名:func（sum|mean|count|min|max）。")
@click.option("--chart", is_flag=True, help="在右侧插入柱状图。")
@click.option("--output-name", default="aggregated.xlsx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_excel_aggregate(file, group_by, agg, chart, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "excel.aggregate")
    specs = []
    for item in agg:
        if ":" not in item:
            raise click.BadParameter(f"聚合规则格式为 列名:func，收到：{item}")
        col, fn = item.split(":", 1)
        specs.append(AggregationSpec(column=col.strip(), func=fn.strip()))
    params = ExcelAggregateParams(
        group_by=list(group_by),
        aggregations=specs,
        add_bar_chart=chart,
        output_name=output_name,
    )
    _emit_report(aggregate_excel(Path(file), params, sb), as_json)


# ---------------- Template Subcommands ----------------


@cli.group("template", help="模板批量生成命令（预检 / Excel→Word / Excel→PPT）。")
def template_group() -> None:
    pass


@template_group.command("inspect", help="扫描 Word 或 PPT 模板变量并对照 Excel 预检。")
@click.argument("template_file", type=click.Path(exists=True, dir_okay=False))
@click.argument("excel_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--sheet-name", default=None)
@click.option("--map", "mappings", multiple=True, help="字段映射 模板变量=Excel列名。")
@click.option("--json", "as_json", is_flag=True)
def cmd_template_inspect(template_file, excel_file, sheet_name, mappings, as_json):
    tp = Path(template_file)
    ep = Path(excel_file)
    cmap = _parse_kv_pairs(mappings)
    if tp.suffix.lower() == ".docx":
        pf = inspect_word_template(tp, ep, sheet_name=sheet_name, column_mapping=cmap)
    elif tp.suffix.lower() == ".pptx":
        pf = inspect_ppt_template(tp, ep, sheet_name=sheet_name, column_mapping=cmap)
    else:
        raise click.BadParameter("仅支持 .docx 或 .pptx 模板")
    if as_json:
        _emit_text(pf.model_dump_json(indent=2))
    else:
        _emit_text(f"模板类型：{pf.template_type}，数据行数：{pf.total_rows}")
        _emit_text(f"已匹配变量：{', '.join(pf.matched_vars) or '无'}")
        _emit_text(f"缺失变量  ：{', '.join(pf.missing_vars) or '无'}")


@template_group.command("render-word", help="使用 Excel 数据按 Word 模板批量套打。")
@click.argument("template_file", type=click.Path(exists=True, dir_okay=False))
@click.argument("excel_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--mode", type=click.Choice(["per_row", "grouped"]), default="per_row")
@click.option("--group-column", default=None)
@click.option("--pattern", default="{_row_index}")
@click.option("--map", "mappings", multiple=True)
@click.option("--extra", multiple=True)
@click.option("--image-col", multiple=True, help="图片列，格式 列名 或 列名:宽度mm。")
@click.option("--assets-dir", default=None, type=click.Path(exists=True, file_okay=False))
@click.option("--allow-local-image-paths", is_flag=True)
@click.option("--export-pdf", is_flag=True)
@click.option("--no-zip", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_render_word(
    template_file,
    excel_file,
    mode,
    group_column,
    pattern,
    mappings,
    extra,
    image_col,
    assets_dir,
    allow_local_image_paths,
    export_pdf,
    no_zip,
    runs_dir,
    as_json,
):
    sb = _make_sandbox(runs_dir, "template.render_word")
    img_specs = []
    for item in image_col:
        if ":" in item:
            col, w = item.split(":", 1)
            img_specs.append(ImageColumnSpec(column=col.strip(), width_mm=float(w)))
        else:
            img_specs.append(ImageColumnSpec(column=item.strip()))
    params = WordRenderParams(
        mode=mode,
        group_column=group_column,
        filename_pattern=pattern,
        column_mapping=_parse_kv_pairs(mappings),
        extra_context=_parse_kv_pairs(extra),
        image_columns=img_specs,
        export_pdf=export_pdf,
        bundle_zip=not no_zip,
    )
    _emit_report(
        render_word_batch(
            Path(template_file),
            Path(excel_file),
            params,
            sb,
            assets_dir=Path(assets_dir) if assets_dir else None,
            allow_local_image_paths=allow_local_image_paths,
        ),
        as_json,
    )


@template_group.command("render-ppt", help="使用 Excel 数据按 PPT 模板生成或刷新看板。")
@click.argument("template_file", type=click.Path(exists=True, dir_okay=False))
@click.argument("excel_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--mode", type=click.Choice(["per_row_files", "per_row_slides", "dashboard_refresh"]), default="per_row_files")
@click.option("--pattern", default="{_row_index}")
@click.option("--output-name", default="generated_deck.pptx")
@click.option("--map", "mappings", multiple=True)
@click.option("--extra", multiple=True)
@click.option("--bindings-json", default=None, help="JSON 字符串，包含 table_bindings / chart_bindings。")
@click.option("--assets-dir", default=None, type=click.Path(exists=True, file_okay=False))
@click.option("--allow-local-image-paths", is_flag=True)
@click.option("--export-pdf", is_flag=True)
@click.option("--export-images", is_flag=True)
@click.option("--no-zip", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_render_ppt(
    template_file,
    excel_file,
    mode,
    pattern,
    output_name,
    mappings,
    extra,
    bindings_json,
    assets_dir,
    allow_local_image_paths,
    export_pdf,
    export_images,
    no_zip,
    runs_dir,
    as_json,
):
    sb = _make_sandbox(runs_dir, "template.render_ppt")
    t_bindings = []
    c_bindings = []
    if bindings_json:
        raw_b = json.loads(bindings_json)
        t_bindings = [TableBinding(**x) for x in raw_b.get("table_bindings", [])]
        c_bindings = [ChartBinding(**x) for x in raw_b.get("chart_bindings", [])]
    params = PptRenderParams(
        mode=mode,
        filename_pattern=pattern,
        output_name=output_name,
        column_mapping=_parse_kv_pairs(mappings),
        extra_context=_parse_kv_pairs(extra),
        table_bindings=t_bindings,
        chart_bindings=c_bindings,
        export_pdf=export_pdf,
        export_images=export_images,
        bundle_zip=not no_zip,
    )
    _emit_report(
        render_ppt_batch(
            Path(template_file),
            Path(excel_file),
            params,
            sb,
            assets_dir=Path(assets_dir) if assets_dir else None,
            allow_local_image_paths=allow_local_image_paths,
        ),
        as_json,
    )


# ---------------- Docs Subcommands ----------------


@cli.group("docs", help="Word / PPT 批量工具命令（表格提取 / 替换 / 合并 / 格式转换）。")
def docs_group() -> None:
    pass


@docs_group.command("extract-tables", help="将多份 Word 登记表反向汇总到 Excel 台账。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--mode", type=click.Choice(["kv_form", "row_table"]), default="kv_form")
@click.option("--direction", type=click.Choice(["right", "below"]), default="right")
@click.option("--table-index", default=0, type=int)
@click.option("--field", "fields", multiple=True, help="要抽取的字段标签。")
@click.option("--required", "required_fields", multiple=True, help="必填校验字段。")
@click.option("--output-name", default="extracted_tables.xlsx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_extract(files, mode, direction, table_index, fields, required_fields, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.extract_word_tables")
    params = WordExtractTablesParams(
        mode=mode,
        label_direction=direction,
        table_index=table_index,
        field_labels=list(fields),
        required_fields=list(required_fields),
        output_name=output_name,
    )
    _emit_report(extract_word_tables([Path(f) for f in files], params, sb), as_json)


@docs_group.command("replace", help="跨多份 Word/PPT 文档批量查找替换。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--rule", "rules", multiple=True, required=True, help="替换规则，格式 查找词=>替换词。")
@click.option("--regex", "use_regex", is_flag=True)
@click.option("--ignore-case", is_flag=True)
@click.option("--dry-run", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_replace(files, rules, use_regex, ignore_case, dry_run, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.batch_replace")
    parsed_rules = []
    for item in rules:
        if "=>" not in item:
            raise click.BadParameter(f"替换规则格式为 查找词=>替换词，收到：{item}")
        fnd, rep = item.split("=>", 1)
        parsed_rules.append(ReplaceRule(find=fnd, replace=rep, use_regex=use_regex, case_sensitive=not ignore_case))
    params = BatchReplaceParams(rules=parsed_rules, dry_run=dry_run)
    _emit_report(batch_replace_docs([Path(f) for f in files], params, sb), as_json)


@docs_group.command("merge-word", help="按顺序合并多份 Word 文档。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--no-page-break", is_flag=True)
@click.option("--output-name", default="merged_word.docx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_merge_word(files, no_page_break, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.merge_word")
    params = MergeWordParams(page_break_between=not no_page_break, output_name=output_name)
    _emit_report(merge_word_docs([Path(f) for f in files], params, sb), as_json)


@docs_group.command("merge-ppt", help="按顺序合并多份 PPT 演示文稿。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--output-name", default="merged_ppt.pptx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_merge_ppt(files, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.merge_ppt")
    params = MergePptParams(output_name=output_name)
    _emit_report(merge_ppt_decks([Path(f) for f in files], params, sb), as_json)


@docs_group.command("convert", help="离线格式转换（PDF / 现代 OOXML / PNG / 长图）。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--to", "target_format", type=click.Choice(["pdf", "docx", "xlsx", "pptx", "png", "long_png"]), default="pdf")
@click.option("--dpi", default=200, type=int)
@click.option("--no-zip", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_convert(files, target_format, dpi, no_zip, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.convert")
    params = ConvertParams(target_format=target_format, dpi=dpi, bundle_zip=not no_zip)
    _emit_report(convert_documents([Path(f) for f in files], params, sb), as_json)


# ---------------- Pipeline Subcommands ----------------


@cli.group("pipeline", help="声明式工作流配方管理与执行。")
def pipeline_group() -> None:
    pass


@pipeline_group.command("list", help="列出内置与自定义工作流配方。")
@click.option("--json", "as_json", is_flag=True)
def cmd_pipeline_list(as_json):
    items = list_recipes()
    if as_json:
        _emit_text(json.dumps(items, ensure_ascii=False, indent=2))
    else:
        for it in items:
            tag = "内置" if it["builtin"] else "自定义"
            _emit_text(f"[{tag}] {it['id']} — {it['name']} ({it['step_count']} 步)")


@pipeline_group.command("validate", help="静态校验 YAML/JSON 配方文件。")
@click.argument("recipe_file", type=click.Path(exists=True, dir_okay=False))
def cmd_pipeline_validate(recipe_file):
    spec = load_recipe(Path(recipe_file))
    errs = validate_recipe(spec)
    if errs:
        for e in errs:
            _emit_text(f"错误：{e}", err=True)
        sys.exit(1)
    _emit_text(f"配方校验通过：{spec.name}（{len(spec.steps)} 步）")


@pipeline_group.command("run", help="运行指定工作流配方。")
@click.argument("recipe_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--input", "raw_inputs", multiple=True, help="输入项，格式 key=value（file_list 可重复传入相同 key）。")
@click.option("--assets-dir", default=None, type=click.Path(exists=True, file_okay=False))
@click.option("--allow-local-image-paths", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pipeline_run(recipe_file, raw_inputs, assets_dir, allow_local_image_paths, runs_dir, as_json):
    spec = load_recipe(Path(recipe_file))
    parsed_inputs: dict[str, Any] = {}
    for item in raw_inputs:
        if "=" not in item:
            raise click.BadParameter(f"输入项格式应为 key=value，收到：{item}")
        k, v = item.split("=", 1)
        k, v = k.strip(), v.strip()
        in_spec = spec.inputs.get(k)
        if in_spec and in_spec.type == "file_list":
            parsed_inputs.setdefault(k, []).append(v)
        elif k in parsed_inputs:
            if isinstance(parsed_inputs[k], list):
                parsed_inputs[k].append(v)
            else:
                parsed_inputs[k] = [parsed_inputs[k], v]
        else:
            parsed_inputs[k] = v

    sb = _make_sandbox(runs_dir, f"pipeline.{spec.id}")
    _emit_report(
        run_pipeline(
            spec,
            parsed_inputs,
            sb,
            assets_dir=Path(assets_dir) if assets_dir else None,
            allow_local_image_paths=allow_local_image_paths,
        ),
        as_json,
    )



# ---------------- PDF Toolbox Subcommands ----------------


@cli.group("pdf", help="PDF 工具箱命令（纯 Python，无需 LibreOffice）。")
def pdf_group() -> None:
    pass


@pdf_group.command("merge", help="按顺序合并多个 PDF。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--password", default="", help="加密 PDF 的打开密码。")
@click.option("--output-name", default="merged.pdf")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_merge(files, password, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.merge")
    _emit_report(run_pdf_merge({"files": list(files), "password": password, "output_name": output_name}, sb, None, False), as_json)


@pdf_group.command("split", help="拆分 PDF（每页 / 页码范围 / 每 N 页一组）。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--mode", type=click.Choice(["single", "ranges", "chunks"]), default="single")
@click.option("--ranges", default="", help="页码范围，如 1-3,5。")
@click.option("--chunk-size", default=None, type=int)
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_split(file, mode, ranges, chunk_size, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.split")
    _emit_report(
        run_pdf_split({"file": file, "mode": mode, "ranges": ranges, "chunk_size": chunk_size, "password": password}, sb, None, False),
        as_json,
    )


@pdf_group.command("watermark", help="给 PDF 每页添加中文半透明水印。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--text", required=True, help="水印文字。")
@click.option("--font-size", default=48.0, type=float)
@click.option("--opacity", default=0.15, type=float)
@click.option("--angle", default=45.0, type=float)
@click.option("--color", default="#6B6A63")
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_watermark(file, text, font_size, opacity, angle, color, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.watermark")
    _emit_report(
        run_pdf_watermark(
            {"file": file, "text": text, "font_size": font_size, "opacity": opacity, "angle": angle, "color": color, "password": password},
            sb, None, False,
        ),
        as_json,
    )


@pdf_group.command("encrypt", help="为 PDF 设置打开密码（AES-256）。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--password", required=True)
@click.option("--owner-password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_encrypt(file, password, owner_password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.encrypt")
    _emit_report(run_pdf_encrypt({"file": file, "password": password, "owner_password": owner_password}, sb, None, False), as_json)


@pdf_group.command("decrypt", help="用密码解除 PDF 加密。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_decrypt(file, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.decrypt")
    _emit_report(run_pdf_decrypt({"file": file, "password": password}, sb, None, False), as_json)


@pdf_group.command("extract-text", help="逐页提取 PDF 文字（txt / md / both）。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--format", "fmt", type=click.Choice(["txt", "md", "both"]), default="txt")
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_extract_text(file, fmt, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.extract_text")
    _emit_report(run_pdf_extract_text({"file": file, "format": fmt, "password": password}, sb, None, False), as_json)


@pdf_group.command("extract-tables", help="识别 PDF 表格并导出 xlsx。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--mode", type=click.Choice(["per_table", "merged"]), default="per_table")
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_extract_tables(file, mode, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.extract_tables")
    _emit_report(run_pdf_extract_tables({"file": file, "mode": mode, "password": password}, sb, None, False), as_json)


@pdf_group.command("inspect", help="检查 PDF 页数、元数据、加密状态与问题列表。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--password", default="")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_pdf_inspect(file, password, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "pdf.inspect")
    _emit_report(run_pdf_inspect({"file": file, "password": password}, sb, None, False), as_json)


# ---------------- PPT Blueprint / Chart PPT / Outline ----------------


@cli.group("ppt", help="PPT 蓝图 / 图表 PPT / 大纲提取命令。")
def ppt_group() -> None:
    pass


@ppt_group.command("blueprint", help="按 JSON 蓝图生成 PPT（6 版式 × 3 主题）。")
@click.argument("blueprint_file", required=False, type=click.Path(exists=True, dir_okay=False))
@click.option("--text", "blueprint_text", default="", help="直接传入蓝图 JSON 文本。")
@click.option("--theme", default="", help="slate / warm / mono。")
@click.option("--output-name", default="presentation.pptx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_ppt_blueprint(blueprint_file, blueprint_text, theme, output_name, runs_dir, as_json):
    if not blueprint_file and not blueprint_text:
        raise click.BadParameter("请提供蓝图 .json 文件或 --text JSON 文本")
    sb = _make_sandbox(runs_dir, "ppt.blueprint")
    _emit_report(
        run_ppt_blueprint(
            {"blueprint_file": blueprint_file, "blueprint_text": blueprint_text, "theme": theme, "output_name": output_name},
            sb, None, False,
        ),
        as_json,
    )


@ppt_group.command("chart-from-excel", help="Excel/CSV 直出 5 页原生可编辑图表 PPT。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--sheet", "sheet_name", default="")
@click.option("--category", "category_column", default="")
@click.option("--values", "value_columns", default="", help="数值列，逗号分隔（留空自动推断）。")
@click.option("--chart-type", type=click.Choice(["column", "bar", "line", "pie"]), default="column")
@click.option("--aggregate", type=click.Choice(["", "sum", "avg", "count"]), default="")
@click.option("--title", default="")
@click.option("--theme", type=click.Choice(["slate", "warm", "mono"]), default="slate")
@click.option("--output-name", default="chart_deck.pptx")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_ppt_chart(file, sheet_name, category_column, value_columns, chart_type, aggregate, title, theme, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "ppt.chart_from_excel")
    vcols = [c.strip() for c in value_columns.replace("，", ",").split(",") if c.strip()]
    _emit_report(
        run_ppt_chart_from_excel(
            {
                "file": file, "sheet_name": sheet_name, "category_column": category_column,
                "value_columns": vcols, "chart_type": chart_type, "aggregate": aggregate,
                "title": title, "theme": theme, "output_name": output_name,
            },
            sb, None, False,
        ),
        as_json,
    )


@ppt_group.command("extract-outline", help="提取 PPT 标题、正文、表格与备注（xlsx / md）。")
@click.argument("files", nargs=-1, required=True, type=click.Path(exists=True, dir_okay=False))
@click.option("--format", "fmt", type=click.Choice(["xlsx", "md", "both"]), default="xlsx")
@click.option("--output-name", default="ppt_outline")
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_ppt_extract_outline(files, fmt, output_name, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "ppt.extract_outline")
    _emit_report(run_ppt_extract_outline({"files": list(files), "format": fmt, "output_name": output_name}, sb, None, False), as_json)


# ---------------- Docs additions ----------------


@docs_group.command("extract-images", help="提取 Word 文档中的内嵌图片并打包 ZIP。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_extract_images(file, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.extract_images")
    _emit_report(run_docs_extract_images({"file": file}, sb, None, False), as_json)


@docs_group.command("inspect", help="统一检查文档（docx/xlsx/pptx/csv/pdf）。")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--strict", is_flag=True)
@click.option("--runs-dir", default=None)
@click.option("--json", "as_json", is_flag=True)
def cmd_docs_inspect(file, strict, runs_dir, as_json):
    sb = _make_sandbox(runs_dir, "docs.inspect")
    _emit_report(run_docs_inspect({"file": file, "strict": strict}, sb, None, False), as_json)


# ---------------- Folder Watcher Subcommands ----------------


@cli.group("watch", help="文件夹监控自动跑（规则、扫描与后台轮询）。")
def watch_group() -> None:
    pass


def _watch_manager() -> WatchManager:
    cfg = get_config()
    return WatchManager(cfg.watcher_dir, config=cfg)


@watch_group.command("list", help="列出监控规则与运行状态。")
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_list(as_json):
    wm = _watch_manager()
    payload = {"rules": wm.list_rules(), "status": wm.status(),
               "actions": [{"value": k, "label": v["label"], "accept": v["accept"]} for k, v in WATCH_ACTIONS.items()]}
    if as_json:
        _emit_text(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        st = payload["status"]
        _emit_text(f"后台轮询：{'运行中' if st['running'] else '未运行'} · 规则 {st['rules_total']} 条（启用 {st['rules_enabled']}）")
        for r in payload["rules"]:
            _emit_text(f"  [{r['id']}] {r['name']} · {r['action']} · {r['watch_dir']} → {r['output_dir']}")


@watch_group.command("add", help="从 JSON 文件添加监控规则。")
@click.argument("rule_file", type=click.Path(exists=True, dir_okay=False))
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_add(rule_file, as_json):
    wm = _watch_manager()
    data = json.loads(Path(rule_file).read_text(encoding="utf-8"))
    rule = wm.add_rule(data)
    _emit_text(json.dumps(rule, ensure_ascii=False, indent=2) if as_json else f"已添加规则：{rule['id']} ({rule['name']})")


@watch_group.command("remove", help="删除监控规则。")
@click.argument("rule_id")
def cmd_watch_remove(rule_id):
    wm = _watch_manager()
    wm.remove_rule(rule_id)
    _emit_text(f"已删除规则：{rule_id}")


@watch_group.command("scan", help="立即扫描一次（默认扫描全部启用规则）。")
@click.option("--id", "rule_id", default=None)
@click.option("--force", is_flag=True, help="忽略已处理指纹强制重跑。")
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_scan(rule_id, force, as_json):
    wm = _watch_manager()
    res = wm.scan_once(rule_id, force=force)
    if as_json:
        _emit_text(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        _emit_text(f"扫描完成：处理 {res['processed']}，失败 {res['errors']}，跳过 {res['skipped']}，未变化 {res['unchanged']}")
        for e in res.get("events", []):
            _emit_text(f"  [{e['status']}] {e['filename']} — {e.get('detail', '')}")


@watch_group.command("run", help="前台轮询运行文件夹监控（Ctrl+C 停止）。")
@click.option("--id", "rule_id", default=None)
@click.option("--max-seconds", default=None, type=float, help="最长运行秒数（测试用）。")
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_run(rule_id, max_seconds, as_json):
    wm = _watch_manager()
    res = wm.run_forever(rule_id, max_seconds=max_seconds)
    if as_json:
        _emit_text(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        _emit_text(f"监控结束：处理 {res['processed']}，失败 {res['errors']}，跳过 {res['skipped']}")


@watch_group.command("preset", help="一键生成示例监控规则与演示收件箱。")
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_preset(as_json):
    wm = _watch_manager()
    res = wm.create_demo_preset()
    if as_json:
        _emit_text(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        _emit_text(f"已创建 {len(res['rules'])} 条示例规则，收件箱：{res['inbox']}")


@watch_group.command("history", help="查看监控历史。")
@click.option("--limit", default=20, type=int)
@click.option("--json", "as_json", is_flag=True)
def cmd_watch_history(limit, as_json):
    wm = _watch_manager()
    hist = wm.history(limit=limit)
    if as_json:
        _emit_text(json.dumps(hist, ensure_ascii=False, indent=2))
    else:
        for e in hist:
            _emit_text(f"[{e['time']}] {e['status']} {e['filename']} — {e.get('detail', '')}")


if __name__ == "__main__":
    cli()
