from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

from office_autopilot.core.converter import convert_documents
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
from office_autopilot.core.ppt_template import render_ppt_batch
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import render_word_batch
from office_autopilot.models.common import RunReport
from office_autopilot.models.docs import (
    BatchReplaceParams,
    ConvertParams,
    MergePptParams,
    MergeWordParams,
    WordExtractTablesParams,
)
from office_autopilot.models.excel import (
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)
from office_autopilot.models.template import PptRenderParams, WordRenderParams


@dataclass(frozen=True)
class ActionDescriptor:
    action: str
    category: str
    label: str
    description: str
    fields: list[dict[str, Any]]
    handler: Callable[[dict[str, Any], RunSandbox, Path | None, bool, Path | None], RunReport]


def _check_sandbox_path(path: Path, allowed_root: Path | None) -> Path:
    resolved = path.resolve()
    if allowed_root is not None:
        root_resolved = allowed_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise ValueError(f"安全拦截：禁止在沙箱模式下读取沙箱外宿主机路径（{path.name}）")
    return resolved


def _as_paths(val: Any, allowed_root: Path | None = None) -> list[Path]:
    if val is None:
        return []
    if isinstance(val, (str, Path)):
        return [_check_sandbox_path(Path(val), allowed_root)]
    if isinstance(val, list):
        out: list[Path] = []
        for item in val:
            if isinstance(item, list):
                out.extend(_check_sandbox_path(Path(x), allowed_root) for x in item if x)
            elif item:
                out.append(_check_sandbox_path(Path(item), allowed_root))
        return out
    raise ValueError(f"无法将参数解析为文件列表：{val!r}")


def _as_path(val: Any, name: str, allowed_root: Path | None = None) -> Path:
    if isinstance(val, list) and val:
        val = val[0]
    if not val:
        raise ValueError(f"缺少必填文件参数：{name}")
    return _check_sandbox_path(Path(val), allowed_root)


def _run_excel_merge(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = ExcelMergeParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_excels(files, params, sb)


def _run_excel_split(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelSplitParams(**{k: v for k, v in raw.items() if k != "file"})
    return split_excel(f, params, sb)


def _run_excel_clean(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelCleanParams(**{k: v for k, v in raw.items() if k != "file"})
    return clean_excel(f, params, sb)


def _run_excel_diff(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    old_f = _as_path(raw.get("old_file"), "old_file", root)
    new_f = _as_path(raw.get("new_file"), "new_file", root)
    params = ExcelDiffParams(**{k: v for k, v in raw.items() if k not in {"old_file", "new_file"}})
    return diff_excels(old_f, new_f, params, sb)


def _run_excel_aggregate(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    f = _as_path(raw.get("file"), "file", root)
    params = ExcelAggregateParams(**{k: v for k, v in raw.items() if k != "file"})
    return aggregate_excel(f, params, sb)


def _run_render_word(raw: dict[str, Any], sb: RunSandbox, assets: Path | None, local: bool, root: Path | None = None) -> RunReport:
    tpl = _as_path(raw.get("template"), "template", root)
    xlsx = _as_path(raw.get("excel_file"), "excel_file", root)
    params = WordRenderParams(**{k: v for k, v in raw.items() if k not in {"template", "excel_file"}})
    return render_word_batch(tpl, xlsx, params, sb, assets_dir=assets, allow_local_image_paths=local)


def _run_render_ppt(raw: dict[str, Any], sb: RunSandbox, assets: Path | None, local: bool, root: Path | None = None) -> RunReport:
    tpl = _as_path(raw.get("template"), "template", root)
    xlsx = _as_path(raw.get("excel_file"), "excel_file", root)
    params = PptRenderParams(**{k: v for k, v in raw.items() if k not in {"template", "excel_file"}})
    return render_ppt_batch(tpl, xlsx, params, sb, assets_dir=assets, allow_local_image_paths=local)


def _run_extract_word_tables(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = WordExtractTablesParams(**{k: v for k, v in raw.items() if k != "files"})
    return extract_word_tables(files, params, sb)


def _run_batch_replace(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = BatchReplaceParams(**{k: v for k, v in raw.items() if k != "files"})
    return batch_replace_docs(files, params, sb)


def _run_merge_word(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = MergeWordParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_word_docs(files, params, sb)


def _run_merge_ppt(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = MergePptParams(**{k: v for k, v in raw.items() if k != "files"})
    return merge_ppt_decks(files, params, sb)


def _run_convert(raw: dict[str, Any], sb: RunSandbox, _assets: Path | None, _local: bool, root: Path | None = None) -> RunReport:
    files = _as_paths(raw.get("files"), root)
    params = ConvertParams(**{k: v for k, v in raw.items() if k != "files"})
    return convert_documents(files, params, sb)


ACTION_REGISTRY: dict[str, ActionDescriptor] = {
    "excel.merge": ActionDescriptor(
        action="excel.merge",
        category="excel",
        label="Excel 多表合并",
        description="合并多个 .xlsx 表格，支持按列名并集/交集对齐并追加来源文件列。",
        fields=[
            {"name": "files", "label": "Excel 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "sheet_mode", "label": "工作表模式", "type": "select", "options": ["first", "all", "named"], "default": "first"},
            {"name": "sheet_name", "label": "指定工作表名", "type": "string", "default": ""},
            {"name": "header_row", "label": "表头行号", "type": "string", "default": "1"},
            {"name": "align", "label": "列对齐策略", "type": "select", "options": ["union", "intersection"], "default": "union"},
            {"name": "add_source_cols", "label": "追加来源文件列", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged.xlsx"},
        ],
        handler=_run_excel_merge,
    ),
    "excel.split": ActionDescriptor(
        action="excel.split",
        category="excel",
        label="Excel 按列拆表",
        description="按指定列把总表拆分为多个保留表头样式的独立表格。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "split_column", "label": "拆分依据列", "type": "string", "required": True},
            {"name": "empty_group_name", "label": "空值分组名", "type": "string", "default": "未分类"},
            {"name": "filename_pattern", "label": "命名模板", "type": "string", "default": "{group}.xlsx"},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_excel_split,
    ),
    "excel.clean": ActionDescriptor(
        action="excel.clean",
        category="excel",
        label="Excel 规则清洗与校验",
        description="去空格、按列去重、统一日期/数值格式并输出校验异常行清单。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "trim_whitespace", "label": "去除首尾及不可见空格", "type": "boolean", "default": True},
            {"name": "dedup_columns", "label": "去重依据列", "type": "string_list", "default": []},
            {"name": "date_columns", "label": "日期规范列", "type": "string_list", "default": []},
            {"name": "date_format", "label": "目标日期格式", "type": "string", "default": "%Y-%m-%d"},
            {"name": "numeric_columns", "label": "数值清洗列", "type": "string_list", "default": []},
            {"name": "required_columns", "label": "必填非空列", "type": "string_list", "default": []},
            {"name": "drop_invalid_rows", "label": "隔离移出异常行", "type": "boolean", "default": False},
            {"name": "normalize_dates", "label": "自动规范所有日期文本", "type": "boolean", "default": False},
            {"name": "normalize_numbers", "label": "自动规范所有数字文本（保留前导零编号）", "type": "boolean", "default": False},
            {"name": "keep_columns", "label": "仅保留指定列（留空保留全部）", "type": "string_list", "default": []},
            {"name": "rename_columns", "label": "列改名（原列名=新列名）", "type": "kv_pairs", "default": {}},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "cleaned.xlsx"},
        ],
        handler=_run_excel_clean,
    ),
    "excel.diff": ActionDescriptor(
        action="excel.diff",
        category="excel",
        label="Excel 双表差异对比",
        description="按主键列对比旧表与新表，标红增删改并导出四页差异报告。",
        fields=[
            {"name": "old_file", "label": "旧版 Excel", "type": "file_or_ref", "required": True},
            {"name": "new_file", "label": "新版 Excel", "type": "file_or_ref", "required": True},
            {"name": "key_columns", "label": "主键列", "type": "string_list", "required": True, "default": []},
            {"name": "compare_columns", "label": "对比列（留空全对比）", "type": "string_list", "default": []},
            {"name": "ignore_whitespace", "label": "忽略首尾空格", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "diff_report.xlsx"},
        ],
        handler=_run_excel_diff,
    ),
    "excel.aggregate": ActionDescriptor(
        action="excel.aggregate",
        category="excel",
        label="Excel 分组汇总统计",
        description="按维度列聚合统计，支持总计行与原生柱状图。",
        fields=[
            {"name": "file", "label": "源 Excel 文件", "type": "file_or_ref", "required": True},
            {"name": "group_by", "label": "分组维度列", "type": "string_list", "required": True, "default": []},
            {"name": "aggregations", "label": "聚合规则列表", "type": "agg_list", "required": True, "default": []},
            {"name": "include_total_row", "label": "添加总计行", "type": "boolean", "default": True},
            {"name": "add_bar_chart", "label": "附带柱状图", "type": "boolean", "default": False},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "aggregated.xlsx"},
        ],
        handler=_run_excel_aggregate,
    ),
    "template.render_word": ActionDescriptor(
        action="template.render_word",
        category="template",
        label="Excel → Word 模板批量套打",
        description="按 Word Jinja2 模板逐行或分组生成合同、通知书与汇总报告。",
        fields=[
            {"name": "template", "label": "Word 模板 (.docx)", "type": "file_or_ref", "required": True},
            {"name": "excel_file", "label": "数据源 Excel", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "渲染模式", "type": "select", "options": ["per_row", "grouped"], "default": "per_row"},
            {"name": "group_column", "label": "分组列（grouped 模式可用 _all_）", "type": "string", "default": ""},
            {"name": "filename_pattern", "label": "命名模板", "type": "string", "default": "{_row_index}"},
            {"name": "column_mapping", "label": "变量列映射", "type": "kv_pairs", "default": {}},
            {"name": "extra_context", "label": "全局附加字段", "type": "kv_pairs", "default": {}},
            {"name": "empty_value_fallback", "label": "空值默认填充", "type": "string", "default": ""},
            {"name": "export_pdf", "label": "联动导出 PDF", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_render_word,
    ),
    "template.render_ppt": ActionDescriptor(
        action="template.render_ppt",
        category="template",
        label="Excel → PPT 模板生成与看板刷新",
        description="支持逐行独立 PPT、单份多页合集与数据看板（表格/图表）刷新。",
        fields=[
            {"name": "template", "label": "PPT 模板 (.pptx)", "type": "file_or_ref", "required": True},
            {"name": "excel_file", "label": "数据源 Excel", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "生成模式", "type": "select", "options": ["per_row_files", "per_row_slides", "dashboard_refresh"], "default": "per_row_files"},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "generated_deck.pptx"},
            {"name": "filename_pattern", "label": "逐行命名模板", "type": "string", "default": "{_row_index}"},
            {"name": "column_mapping", "label": "变量列映射", "type": "kv_pairs", "default": {}},
            {"name": "extra_context", "label": "全局附加字段", "type": "kv_pairs", "default": {}},
            {"name": "table_bindings", "label": "看板表格绑定", "type": "bindings", "default": []},
            {"name": "chart_bindings", "label": "看板图表绑定", "type": "bindings", "default": []},
            {"name": "export_pdf", "label": "联动导出 PDF", "type": "boolean", "default": False},
            {"name": "export_images", "label": "联动导出图片", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_render_ppt,
    ),
    "docs.extract_word_tables": ActionDescriptor(
        action="docs.extract_word_tables",
        category="docs",
        label="Word 登记表反向提取到 Excel",
        description="批量抽取多份 Word 键值表或明细表为统一 Excel 台账，并检查必填漏项。",
        fields=[
            {"name": "files", "label": "Word 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "mode", "label": "提取模式", "type": "select", "options": ["kv_form", "row_table"], "default": "kv_form"},
            {"name": "field_labels", "label": "表单字段标签（留空自动识别）", "type": "string_list", "default": []},
            {"name": "label_direction", "label": "取值方向", "type": "select", "options": ["right", "below"], "default": "right"},
            {"name": "required_fields", "label": "必填校验字段", "type": "string_list", "default": []},
            {"name": "output_name", "label": "输出台账文件名", "type": "string", "default": "extracted_tables.xlsx"},
        ],
        handler=_run_extract_word_tables,
    ),
    "docs.batch_replace": ActionDescriptor(
        action="docs.batch_replace",
        category="docs",
        label="Word / PPT 跨文档批量查找替换",
        description="跨正文、表格、页眉页脚与 PPT 备注保真替换，支持干跑预检。",
        fields=[
            {"name": "files", "label": "Word / PPT 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "rules", "label": "替换规则列表", "type": "replace_rules", "required": True, "default": []},
            {"name": "dry_run", "label": "仅预检命中次数（不生成文件）", "type": "boolean", "default": False},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_batch_replace,
    ),
    "docs.merge_word": ActionDescriptor(
        action="docs.merge_word",
        category="docs",
        label="Word 文档批量合并",
        description="按顺序合并多份 .docx，保留段落、表格与内嵌图片。",
        fields=[
            {"name": "files", "label": "Word 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "page_break_between", "label": "文档间插入分页符", "type": "boolean", "default": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged_word.docx"},
        ],
        handler=_run_merge_word,
    ),
    "docs.merge_ppt": ActionDescriptor(
        action="docs.merge_ppt",
        category="docs",
        label="PPT 演示文稿批量合并",
        description="以首份 PPT 尺寸为基准顺序合并多份幻灯片并检测宽高比差异。",
        fields=[
            {"name": "files", "label": "PPT 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged_ppt.pptx"},
        ],
        handler=_run_merge_ppt,
    ),
    "docs.convert": ActionDescriptor(
        action="docs.convert",
        category="docs",
        label="离线格式转换与长图导出",
        description="基于本机 LibreOffice 与 pypdfium2 批量转 PDF / 现代 OOXML / 逐页 PNG / 纵向长图。",
        fields=[
            {"name": "files", "label": "待转换文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "target_format", "label": "目标格式", "type": "select", "options": ["pdf", "docx", "xlsx", "pptx", "png", "long_png"], "default": "pdf"},
            {"name": "dpi", "label": "图片分辨率 DPI", "type": "string", "default": "200"},
            {"name": "bundle_zip", "label": "打包 ZIP", "type": "boolean", "default": True},
        ],
        handler=_run_convert,
    ),
    # ---------------- PDF 工具箱（纯 Python，无需 LibreOffice） ----------------
    "pdf.merge": ActionDescriptor(
        action="pdf.merge",
        category="pdf",
        label="PDF 合并",
        description="按顺序合并多个 PDF 文件，支持加密 PDF 提供密码。",
        fields=[
            {"name": "files", "label": "PDF 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "merged.pdf"},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_merge,
    ),
    "pdf.split": ActionDescriptor(
        action="pdf.split",
        category="pdf",
        label="PDF 拆分 / 抽页",
        description="每页拆分、按页码范围抽取或每 N 页一组，多文件自动打包 ZIP。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "拆分模式", "type": "select", "options": ["single", "ranges", "chunks"], "default": "single"},
            {"name": "ranges", "label": "页码范围（如 1-3,5,8-10）", "type": "string", "default": ""},
            {"name": "chunk_size", "label": "每 N 页一组", "type": "string", "default": ""},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_split,
    ),
    "pdf.watermark": ActionDescriptor(
        action="pdf.watermark",
        category="pdf",
        label="PDF 中文水印",
        description="为所有页面添加对角半透明文字水印（使用随包内置中文字体嵌入字形）。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "text", "label": "水印文字", "type": "string", "required": True, "default": "内部资料 · 仅供内部使用"},
            {"name": "font_size", "label": "字号", "type": "string", "default": "48"},
            {"name": "opacity", "label": "透明度 (0–1)", "type": "string", "default": "0.15"},
            {"name": "angle", "label": "旋转角度", "type": "string", "default": "45"},
            {"name": "color", "label": "颜色 #RRGGBB", "type": "string", "default": "#6B6A63"},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_watermark,
    ),
    "pdf.encrypt": ActionDescriptor(
        action="pdf.encrypt",
        category="pdf",
        label="PDF 加密（AES-256）",
        description="为 PDF 设置打开密码（AES-256，缺少 cryptography 时回退 AES-128）。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "password", "label": "打开密码（至少 4 位）", "type": "string", "required": True},
            {"name": "owner_password", "label": "所有者密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_encrypt,
    ),
    "pdf.decrypt": ActionDescriptor(
        action="pdf.decrypt",
        category="pdf",
        label="PDF 解密",
        description="用正确密码解除 PDF 密码保护。",
        fields=[
            {"name": "file", "label": "加密 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "password", "label": "密码", "type": "string", "default": ""},
        ],
        handler=run_pdf_decrypt,
    ),
    "pdf.extract_text": ActionDescriptor(
        action="pdf.extract_text",
        category="pdf",
        label="PDF 提取文字",
        description="逐页提取文字并导出 .txt / .md（或两者打包）。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "format", "label": "输出格式", "type": "select", "options": ["txt", "md", "both"], "default": "txt"},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_extract_text,
    ),
    "pdf.extract_tables": ActionDescriptor(
        action="pdf.extract_tables",
        category="pdf",
        label="PDF 提取表格",
        description="识别 PDF 中的表格并导出带样式的 .xlsx。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "mode", "label": "导出模式", "type": "select", "options": ["per_table", "merged"], "default": "per_table"},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_extract_tables,
    ),
    "pdf.inspect": ActionDescriptor(
        action="pdf.inspect",
        category="pdf",
        label="PDF 检查",
        description="检查 PDF 页数、元数据、加密状态、逐页文字长度与问题列表。",
        fields=[
            {"name": "file", "label": "源 PDF 文件", "type": "file_or_ref", "required": True},
            {"name": "password", "label": "加密 PDF 密码（可选）", "type": "string", "default": ""},
        ],
        handler=run_pdf_inspect,
    ),
    # ---------------- PPT 蓝图 / 图表 PPT / 大纲提取 ----------------
    "ppt.blueprint": ActionDescriptor(
        action="ppt.blueprint",
        category="ppt",
        label="PPT JSON 蓝图生成",
        description="按 JSON 蓝图生成 6 种版式（cover/section/kpi/bullets/table/closing）× 3 套主题的演示文稿。",
        fields=[
            {"name": "blueprint_text", "label": "蓝图 JSON 文本", "type": "textarea", "default": ""},
            {"name": "blueprint_file", "label": "或蓝图 .json 文件", "type": "file_or_ref"},
            {"name": "theme", "label": "主题", "type": "select", "options": ["", "slate", "warm", "mono"], "default": ""},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "presentation.pptx"},
        ],
        handler=run_ppt_blueprint,
    ),
    "ppt.chart_from_excel": ActionDescriptor(
        action="ppt.chart_from_excel",
        category="ppt",
        label="Excel/CSV → 原生图表 PPT",
        description="自动分析表格列，生成 5 页带原生可编辑图表的 PPT（支持双轴组合图）。",
        fields=[
            {"name": "file", "label": "数据源 Excel / CSV", "type": "file_or_ref", "required": True},
            {"name": "sheet_name", "label": "工作表名（可选）", "type": "string", "default": ""},
            {"name": "category_column", "label": "类别列（留空自动推断）", "type": "string", "default": ""},
            {"name": "value_columns", "label": "数值列（留空自动推断）", "type": "string_list", "default": []},
            {"name": "chart_type", "label": "图表类型", "type": "select", "options": ["column", "bar", "line", "pie"], "default": "column"},
            {"name": "aggregate", "label": "聚合方式", "type": "select", "options": ["", "sum", "avg", "count"], "default": ""},
            {"name": "title", "label": "标题（可选）", "type": "string", "default": ""},
            {"name": "theme", "label": "主题", "type": "select", "options": ["slate", "warm", "mono"], "default": "slate"},
            {"name": "output_name", "label": "输出文件名", "type": "string", "default": "chart_deck.pptx"},
        ],
        handler=run_ppt_chart_from_excel,
    ),
    "ppt.extract_outline": ActionDescriptor(
        action="ppt.extract_outline",
        category="ppt",
        label="PPT 提取大纲",
        description="提取 PPT 标题、正文、表格与备注，输出 .xlsx / .md 大纲。",
        fields=[
            {"name": "files", "label": "PPT 文件列表", "type": "file_list_or_ref", "required": True},
            {"name": "format", "label": "输出格式", "type": "select", "options": ["xlsx", "md", "both"], "default": "xlsx"},
            {"name": "output_name", "label": "输出文件名（不含扩展名）", "type": "string", "default": "ppt_outline"},
        ],
        handler=run_ppt_extract_outline,
    ),
    # ---------------- Word 提取图片 / 统一文档检查 ----------------
    "docs.extract_images": ActionDescriptor(
        action="docs.extract_images",
        category="docs",
        label="Word 提取内嵌图片",
        description="提取 .docx 中全部内嵌图片（含页眉页脚）并打包 ZIP（附 manifest.json）。",
        fields=[
            {"name": "file", "label": "Word 文件 (.docx)", "type": "file_or_ref", "required": True},
        ],
        handler=run_docs_extract_images,
    ),
    "docs.inspect": ActionDescriptor(
        action="docs.inspect",
        category="docs",
        label="文档统一检查",
        description="检查 docx / xlsx / pptx / csv / pdf 的结构大纲、统计、占位符与问题列表。",
        fields=[
            {"name": "file", "label": "待检查文件", "type": "file_or_ref", "required": True},
            {"name": "strict", "label": "严格模式（有警告即失败）", "type": "boolean", "default": False},
        ],
        handler=run_docs_inspect,
    ),
}


def get_action_schemas() -> list[dict[str, Any]]:
    return [
        {
            "action": desc.action,
            "category": desc.category,
            "label": desc.label,
            "description": desc.description,
            "fields": desc.fields,
        }
        for desc in ACTION_REGISTRY.values()
    ]
