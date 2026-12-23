#!/usr/bin/env python3
"""OfficeAutoPilot 统一命令行入口。

用法示例::

    python cli.py doctor
    python cli.py make-samples
    python cli.py inspect sample_data/录用通知书模板.docx
    python cli.py batch-fill -t 录用通知书模板.docx -d 员工名单.xlsx -o out/
    python cli.py excel merge -i a.xlsx b.xlsx -o 合并.xlsx
    python cli.py ppt blueprint 演示蓝图.json -o deck.pptx --theme slate
    python cli.py workflow run 示例工作流.json --base-dir sample_data
    python cli.py serve

所有子命令都支持 --json 结构化输出；退出码：0 成功，1 业务/校验错误，2 参数错误。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine import APP_NAME, APP_NAME_CN, __version__  # noqa: E402
from engine.util import EngineError, ValidationError  # noqa: E402


class JsonArgumentParser(argparse.ArgumentParser):
    """参数错误时，如带 --json 则输出结构化错误并返回退出码 2。"""

    json_mode = False

    def error(self, message: str):  # type: ignore[override]
        if self.json_mode or "--json" in sys.argv:
            print(json.dumps({"ok": False, "error": {"code": "bad_args", "message": message}},
                             ensure_ascii=False))
            raise SystemExit(2)
        super().error(message)


def _loads_json(text: str, label: str) -> Any:
    try:
        return json.loads(text)
    except json.JSONDecodeError as exc:
        raise ValidationError(f"{label} 不是合法的 JSON：{exc}", code="invalid_json")


def _out(data: Any, as_json: bool, human_fn=None) -> None:
    if as_json:
        print(json.dumps({"ok": True, "data": data}, ensure_ascii=False, indent=2))
    elif human_fn is not None:
        human_fn(data)
    else:
        print(json.dumps(data, ensure_ascii=False, indent=2))


# ---------------------------------------------------------------------------
# 子命令实现
# ---------------------------------------------------------------------------
def cmd_inspect(args) -> int:
    from engine.inspect import inspect_file
    from engine.doctor import doctor_text  # noqa: F401

    info = inspect_file(args.file, strict=args.strict)
    if args.json:
        print(json.dumps({"ok": info["valid"], "data": info,
                          "error": None if info["valid"] else {"code": "invalid_document", "message": "文档无法打开或已损坏"}},
                         ensure_ascii=False, indent=2))
    else:
        print(f"文件：{info['name']}  ({info['kind'].upper()}, {info['size_human']})")
        print(f"状态：{'✓ 可以正常打开' if info['valid'] else '✗ 无法打开'}")
        print("统计：" + json.dumps(info["stats"], ensure_ascii=False))
        outline = info["outline"]
        if info["kind"] == "docx":
            hs = outline.get("headings", [])
            print(f"大纲：{len(hs)} 个标题" + ("".join(f"\n  {'  ' * (h['level'] - 1)}# {h['text']}" for h in hs[:15]) if hs else ""))
        elif info["kind"] == "xlsx":
            print("工作表：" + "、".join(f"{s['name']}({s['dimension']})" for s in outline.get("sheets", [])))
        elif info["kind"] == "pptx":
            for s in outline.get("slides", [])[:20]:
                print(f"  第 {s['index']} 页 · {s['title'] or '（无标题）'}")
        ph = info["placeholders"]
        if ph["names"]:
            print(f"占位符（{ph['total']} 处）：" + "、".join(f"{{{{ {n} }}}}×{ph['counts'][n]}" for n in ph["names"]))
        else:
            print("占位符：无")
        if info["issues"]:
            print("问题：")
            for i in info["issues"]:
                mark = "✗" if i["severity"] == "error" else "!"
                print(f"  [{mark}] {i['message']}")
        else:
            print("问题：无")
    if not info["valid"]:
        return 1
    if args.strict and info["strict_failed"]:
        return 1
    return 0


def cmd_batch_fill(args) -> int:
    from engine.batch_fill import batch_fill

    mapping = _loads_json(args.mapping, "--mapping") if args.mapping else None
    if mapping is not None and not isinstance(mapping, dict):
        raise ValidationError("--mapping 需要 JSON 对象，例如 '{\"姓名\":\"姓名\"}'", code="invalid_mapping")
    res = batch_fill(args.template, args.data, args.out, mapping=mapping,
                     filename_pattern=args.filename_pattern, sheet=args.sheet,
                     limit=args.limit, strict=args.strict)

    def human(r):
        print(f"✓ 批量生成完成：{r['generated']} 份 {r['template_kind'].upper()}（填充器：{r['filler']}）")
        print(f"模板：{r['template']}  数据源：{r['data_source']}（{r['total_rows']} 行）")
        print("映射：" + "，".join(f"{{{{ {k} }}}} → {v}" for k, v in r["mapping"].items()))
        for w in r["warnings"]:
            print(f"  ! {w}")
        print(f"输出目录：{r['out_dir']}")
        print(f"打包 ZIP：{r['zip']}")
        print("生成文件：" + "、".join(r["files"][:12]) + (" …" if len(r["files"]) > 12 else ""))

    _out(res, args.json, human)
    return 0


def cmd_excel(args) -> int:
    from engine import excel_tools as ex

    if args.excel_cmd == "merge":
        res = ex.excel_merge(args.inputs, args.output, mode=args.mode)
        _out(res, args.json, lambda r: print(
            f"✓ 已合并 {len(r['files'])} 个文件 → {r['out']}（模式：{r['mode']}，数据行：{r['rows']}）"
            + ("".join(f"\n  ! {w}" for w in r.get("warnings", [])))))
    elif args.excel_cmd == "split":
        res = ex.excel_split(args.input, args.column, args.out_dir, sheet=args.sheet)
        _out(res, args.json, lambda r: print(
            f"✓ 已按「{r['column']}」拆分为 {len(r['groups'])} 个文件（共 {r['total_rows']} 行）\n"
            f"输出目录：{r['out_dir']}\n打包 ZIP：{r['zip']}\n分组：" +
            "、".join(f"{g['value']}({g['rows']} 行)" for g in r["groups"][:15])))
    elif args.excel_cmd == "clean":
        dedupe = [k.strip() for k in args.dedupe_by.split(",") if k.strip()] if args.dedupe_by else None
        keep = [k.strip() for k in args.keep_cols.split(",") if k.strip()] if args.keep_cols else None
        rename = _loads_json(args.rename, "--rename") if args.rename else None
        res = ex.excel_clean(args.input, args.output, sheet=args.sheet,
                             trim=args.trim, remove_empty=args.remove_empty,
                             dedupe_keys=dedupe, normalize_dates=args.normalize_dates,
                             normalize_numbers=args.normalize_numbers,
                             keep_columns=keep, rename=rename)
        _out(res, args.json, lambda r: print(
            f"✓ 清洗完成 → {r['out']}\n  行数：{r['rows_before']} → {r['rows_after']} 行  "
            f"删除空行 {r['removed_empty_rows']}，去重 {r['removed_duplicates']}，"
            f"去空格 {r['trimmed_cells']} 处，日期规范化 {r['dates_normalized']}，数字规范化 {r['numbers_normalized']}"))
    elif args.excel_cmd == "summary":
        metrics = args.metrics
        if isinstance(metrics, str) and metrics.strip().startswith("["):
            metrics = _loads_json(metrics, "--metrics")
        res = ex.excel_summary(args.inputs, args.output, group_by=args.group_by, metrics=metrics)
        _out(res, args.json, lambda r: print(
            f"✓ 汇总完成 → {r['out']}\n  分组列：{'、'.join(r['group_by'])}；共 {r['groups']} 组，源记录 {r['source_rows']} 条\n"
            f"  指标：" + "、".join(f"{m['label']}({m['column']}:{m['agg']})" for m in r["metrics"])))
    return 0


def _replace_human(r: Dict[str, Any]):
    op = "预览（未写入文件）" if r["dry_run"] else ("原地替换完成" if r["in_place"] else f"输出目录：{r['output_dir']}")
    print(f"✓ 共替换 {r['total_replacements']} 处 —— {op}")
    for f in r["files"]:
        print(f"  · {f['file']}：{f['replacements']} 处")
        for s in f.get("samples", [])[:2]:
            print(f"      - …{s['before']}…  →  …{s['after']}…")
    if r["outputs"]:
        print("输出文件：" + "、".join(Path(p).name for p in r["outputs"]))


def cmd_word(args) -> int:
    from engine import word_tools as wt

    if args.word_cmd == "merge":
        res = wt.word_merge(args.inputs, args.output, page_break=not args.no_page_break)
        _out(res, args.json, lambda r: print(
            f"✓ 已合并 {r['merged']} 个 Word 文档 → {r['out']}（方式：{r['method']}，分页符：{'开' if r['page_break'] else '关'}）"
            + "".join(f"\n  ! {w}" for w in r.get("warnings", []))))
    elif args.word_cmd == "replace":
        res = wt.word_replace(args.inputs, args.find, args.replace, output_dir=args.output_dir,
                              regex=args.regex, ignore_case=args.ignore_case,
                              dry_run=args.dry_run, in_place=args.in_place)
        _out(res, args.json, _replace_human)
    elif args.word_cmd == "extract-tables":
        res = wt.word_extract_tables(args.inputs, args.output)
        _out(res, args.json, lambda r: print(
            f"✓ 提取到 {r['count']} 张表格 → {r['out']}\n" +
            "\n".join(f"  · {t['file']} 表{t['table']}（{t['rows']}×{t['cols']}）→ 工作表「{t['sheet']}」" for t in r["tables"])))
    elif args.word_cmd == "extract-images":
        res = wt.word_extract_images(args.input, args.output)
        _out(res, args.json, lambda r: print(
            f"✓ 提取到 {r['count']} 张图片 → {r['zip']}\n" +
            "\n".join(f"  · {i['name']}（{i['bytes']} 字节，{i['content_type']}）" for i in r["images"])))
    return 0


def cmd_ppt(args) -> int:
    from engine import ppt_tools as pt
    from engine.blueprint import THEMES, generate_deck

    if args.ppt_cmd == "merge":
        res = pt.ppt_merge(args.inputs, args.output)
        _out(res, args.json, lambda r: print(
            f"✓ 已合并 {r['merged']} 个演示文稿 → {r['out']}（共 {r['slides']} 页）"
            + "".join(f"\n  ! {w}" for w in r.get("warnings", []))))
    elif args.ppt_cmd == "replace":
        res = pt.ppt_replace(args.inputs, args.find, args.replace, output_dir=args.output_dir,
                             regex=args.regex, ignore_case=args.ignore_case,
                             dry_run=args.dry_run, in_place=args.in_place)
        _out(res, args.json, _replace_human)
    elif args.ppt_cmd == "extract":
        if not args.output and not args.md:
            raise ValidationError("请至少指定 -o（xlsx）或 --md（md）之一", code="missing_output")
        res = pt.ppt_extract(args.inputs, out_xlsx=args.output, out_md=args.md)
        _out(res, args.json, lambda r: print(
            f"✓ 已提取 {len(r['files'])} 个演示文稿，共 {r['slides_count']} 页"
            + (f"\n  Excel：{r['xlsx']}" if r["xlsx"] else "")
            + (f"\n  Markdown：{r['md']}" if r["md"] else "")))
    elif args.ppt_cmd == "blueprint":
        res = generate_deck(args.blueprint, args.output, theme=args.theme)
        _out(res, args.json, lambda r: print(
            f"✓ 已按蓝图生成 {r['slides']} 页 PPT → {r['out']}\n  主题：{r['theme']}（{r['theme_label']}）；"
            f"版式：{', '.join(r['types'])}" + "".join(f"\n  ! {w}" for w in r.get("warnings", []))))
    elif args.ppt_cmd == "from-excel":
        from engine import chart_ppt as cp

        agg = args.aggregate if args.aggregate not in ("", "none") else None
        res = cp.generate_chart_ppt(
            args.input, args.output, sheet=args.sheet,
            category_column=args.category, value_columns=args.values,
            chart_type=args.chart_type, aggregate=agg,
            title=args.title, subtitle=args.subtitle, theme=args.theme,
        )
        def human(r):
            print(f"✓ 已生成带原生可编辑图表的 PPT → {r['out']}")
            print(f"  页数：{r['slides']} 页 · {r['chart_type_label']} · 主题 {r['theme']}（{r['theme_label']}）")
            print(f"  类别列：{r['category_column']}；数值列：{'、'.join(r['value_columns'])}；口径：{r['aggregate_label']}")
            st = r["stats"]
            print(f"  指标：合计 {st['total']}，平均 {st['avg']}，最高 {st['max']['category']}（{st['max']['value']}），"
                  f"最低 {st['min']['category']}（{st['min']['value']}），共 {st['count']} 个类别")
            for w in r.get("warnings", []):
                print(f"  ! {w}")
        _out(res, args.json, human)
    return 0


def cmd_pdf(args) -> int:
    from engine import pdf_tools as pdft

    if args.pdf_cmd == "merge":
        res = pdft.pdf_merge(args.inputs, args.output, password=args.password)
        _out(res, args.json, lambda r: print(
            f"✓ 已合并 {r['merged']} 个 PDF → {r['out']}（共 {r['pages']} 页，{r['size_human']}）\n" +
            "\n".join(f"  · {f['file']}（{f['pages']} 页）" for f in r["files"])))
    elif args.pdf_cmd == "split":
        res = pdft.pdf_split(args.input, args.out_dir, mode=args.mode,
                             ranges=args.ranges, chunk_size=args.chunk_size,
                             password=args.password)
        _out(res, args.json, lambda r: print(
            f"✓ 已将 {r['total_pages']} 页按 {r['mode']} 拆分为 {r['count']} 个文件 → {r['out']}\n" +
            "\n".join(f"  · {f['name']}（{f['pages']} 页）" for f in r["files"][:20]) +
            ("\n  …" if r["count"] > 20 else "")))
    elif args.pdf_cmd == "watermark":
        res = pdft.pdf_watermark(args.input, args.output, args.text,
                                 font_size=args.font_size, opacity=args.opacity,
                                 angle=args.angle, color=args.color, password=args.password)
        _out(res, args.json, lambda r: print(
            f"✓ 已为 {r['pages']} 页添加水印「{r['text']}」→ {r['out']}\n"
            f"  字体：{r['font']['name']}（{'已嵌入系统字体 ' + str(r['font_path']) if r['font_embedded'] else '内置 CID 字体（未嵌入）'}）" +
            "".join(f"\n  ! {w}" for w in r.get("warnings", []))))
    elif args.pdf_cmd == "encrypt":
        res = pdft.pdf_encrypt(args.input, args.output, args.password,
                               owner_password=args.owner_password, algorithm=args.algorithm)
        _out(res, args.json, lambda r: print(
            f"✓ 已加密 {r['pages']} 页 → {r['out']}（{r['algorithm']}，需密码打开）"))
    elif args.pdf_cmd == "decrypt":
        res = pdft.pdf_decrypt(args.input, args.output, args.password or "")
        _out(res, args.json, lambda r: print(
            f"✓ 已解除密码保护 → {r['out']}（{r['pages']} 页）" +
            "".join(f"\n  ! {w}" for w in r.get("warnings", []))))
    elif args.pdf_cmd == "extract":
        if not any((args.txt, args.md, args.tables)):
            raise ValidationError("请至少指定 --txt / --md / --tables 之一", code="missing_output")
        res: Dict[str, Any] = {"texts": [], "tables": None, "warnings": []}
        for fmt, target in (("txt", args.txt), ("md", args.md)):
            if target:
                t = pdft.pdf_extract_text(args.input, target, fmt=fmt, password=args.password)
                res["texts"].append(t)
                res["warnings"].extend(t.get("warnings", []))
        if args.tables:
            tb = pdft.pdf_extract_tables(args.input, args.tables, mode=args.table_mode, password=args.password)
            res["tables"] = tb
            res["warnings"].extend(tb.get("warnings", []))
        res["warnings"] = sorted(set(res["warnings"]))

        def human(r):
            print("✓ PDF 提取完成")
            for t in r["texts"]:
                print(f"  文字（{t['format']}）：{t['out']} —— {t['pages']} 页，共 {t['total_chars']} 字符")
            tb = r["tables"]
            if tb:
                print(f"  表格：{tb['out']} —— 识别到 {tb['tables']} 张表格（{tb['mode']}）")
            for w in r["warnings"]:
                print(f"  ! {w}")
        _out(res, args.json, human)
    return 0


def cmd_watch(args) -> int:
    import os

    from engine.watcher import WatchManager

    data_dir = args.data_dir or os.environ.get("OAP_DATA_DIR") or str(ROOT / "data")
    mgr = WatchManager(data_dir)
    if args.watch_cmd == "add":
        params = _loads_json(args.params, "--params") if args.params else {}
        if not isinstance(params, dict):
            raise ValidationError("--params 需要 JSON 对象，例如 '{\"text\":\"内部资料\"}'", code="invalid_action_params")
        rule = mgr.add_rule({
            "name": args.name or "", "watch_dir": args.watch_dir, "output_dir": args.output_dir,
            "archive_dir": args.archive_dir, "error_dir": args.error_dir,
            "file_glob": args.glob, "action": args.action, "action_params": params,
            "interval_sec": args.interval, "enabled": not args.disabled,
        })
        _out(rule, args.json, lambda r: print(
            f"✓ 已添加监控规则：{r['name']}（{r['id']}）\n"
            f"  监控目录：{r['watch_dir']}\n  输出目录：{r['output_dir']}\n"
            f"  匹配：{r['file_glob']} · 动作：{r['action']} · 间隔：{r['interval_sec']}s · {'启用' if r['enabled'] else '停用'}"))
    elif args.watch_cmd == "list":
        res = {"rules": mgr.list_rules(), "status": mgr.status(),
               "history": mgr.history(limit=args.history)}
        def human(r):
            print(f"监控规则：{len(r['rules'])} 条（后台轮询：{'运行中' if r['status']['running'] else '未运行'}）")
            for rule in r["rules"]:
                print(f"  · [{rule['id']}] {rule['name']} —— {rule['action']} | {rule['file_glob']} | "
                      f"{rule['watch_dir']} → {rule['output_dir']} | {rule['interval_sec']}s | {'启用' if rule['enabled'] else '停用'}")
            if r["history"]:
                print(f"最近事件（{len(r['history'])} 条）：")
                for e in r["history"][:10]:
                    mark = {"ok": "✓", "error": "✗", "skipped": "○"}.get(e["status"], "·")
                    print(f"  {mark} {e['time']}  {e['filename']}  {e['status']}  {e.get('detail') or ''}")
        _out(res, args.json, human)
    elif args.watch_cmd == "remove":
        res = mgr.remove_rule(args.id)
        _out(res, args.json, lambda r: print(f"✓ 已删除监控规则：{r['deleted']}"))
    elif args.watch_cmd == "scan":
        res = mgr.scan_once(args.id or None)
        def human(r):
            print(f"✓ 扫描完成：检查 {r['scanned']} 个文件，处理 {r['processed']} 个，失败 {r['errors']} 个，"
                  f"跳过 {r['skipped']} 个，未变化 {r['unchanged']} 个")
            for e in r["events"]:
                mark = {"ok": "✓", "error": "✗", "skipped": "○"}.get(e["status"], "·")
                print(f"  {mark} {e['filename']}：{e.get('detail') or ''}" +
                      (f" → {e['output']}" if e.get("output") else ""))
        _out(res, args.json, human)
    elif args.watch_cmd == "run":
        res = mgr.run_forever(args.id or None, max_seconds=args.max_seconds)
        def human(r):
            print(f"✓ 监控轮询结束：处理 {r['processed']} 个，失败 {r['errors']} 个，跳过 {r['skipped']} 个")
            for e in r["events"]:
                mark = {"ok": "✓", "error": "✗", "skipped": "○"}.get(e["status"], "·")
                print(f"  {mark} {e['filename']}：{e.get('detail') or ''}" +
                      (f" → {e['output']}" if e.get("output") else ""))
        _out(res, args.json, human)
    return 0


def cmd_convert_pdf(args) -> int:
    from engine.convert import convert_to_pdf

    res = convert_to_pdf(args.inputs, args.output)
    _out(res, args.json, lambda r: print(
        f"✓ 已转换 {r['converted']} 个 PDF，失败 {r['failed']} 个 → {r['out_dir']}\n" +
        "\n".join(f"  · {f['file']} → {Path(f['output']).name if f['output'] else '失败：' + str(f['error'])}" for f in r["files"])))
    return 1 if res["failed"] else 0


def cmd_workflow(args) -> int:
    from engine import workflow as wf

    if args.workflow_cmd == "validate":
        rec = wf.load_recipe(args.recipe)
        res = {"valid": True, "name": rec["name"], "steps": [s["op"] for s in rec["steps"]]}
        _out(res, args.json, lambda r: print(f"✓ 配方有效：{r['name']}（{len(r['steps'])} 步）\n  " + " → ".join(r["steps"])))
        return 0
    res = wf.run_workflow(args.recipe, args.base_dir, dry_run=args.dry_run)
    def human(r):
        print(f"✓ 工作流「{r['name']}」{'校验通过（未落盘）' if r['dry_run'] else '执行完成'}，用时 {r['elapsed_ms']} ms")
        for s in r["steps"]:
            print(f"  {s['index']}. [{s['op']}] {s['summary']}  ({s['elapsed_ms']} ms)")
        outs = r["outputs"] if not r["dry_run"] else r.get("would_outputs", [])
        if outs:
            print(("将生成： " if r["dry_run"] else "生成文件："))
            for o in outs:
                print(f"  · {o}")
        if r["dry_run"]:
            print("（仅校验模式：以上文件不会真正写入）")
    _out(res, args.json, human)
    return 0


def cmd_doctor(args) -> int:
    from engine.doctor import doctor_report, doctor_text

    rep = doctor_report()
    if args.json:
        print(json.dumps({"ok": rep["all_required_ok"], "data": rep,
                          "error": None if rep["all_required_ok"] else {"code": "missing_dependencies",
                                                                       "message": "有必需依赖未安装"}},
                         ensure_ascii=False, indent=2))
    else:
        print(doctor_text(rep))
    return 0 if rep["all_required_ok"] else 1


def cmd_make_samples(args) -> int:
    from engine.samples import make_all_samples

    if args.out:
        out = Path(args.out)
    elif getattr(sys, "frozen", False):
        # 打包为独立可执行文件时，默认输出到当前工作目录，而不是临时解压目录
        out = Path.cwd() / "sample_data"
    else:
        out = ROOT / "sample_data"
    res = make_all_samples(out)
    _out(res, args.json, lambda r: print(
        f"✓ 已生成 {r['count']} 个示例文件 → {r['out_dir']}\n" +
        "\n".join(f"  · {f['name']}（{f['size_human']}）— {f['description']}" for f in r["files"])))
    return 0


def cmd_serve(args) -> int:
    import server

    server.run(host=args.host, port=args.port, open_browser=not args.no_browser,
               data_dir=args.data_dir)
    return 0


# ---------------------------------------------------------------------------
# 解析器
# ---------------------------------------------------------------------------
def build_parser() -> argparse.ArgumentParser:
    p = JsonArgumentParser(prog="officeautopilot", description=f"{APP_NAME}（{APP_NAME_CN}）· 纯本地零 AI 办公自动化套件 v{__version__}")
    p.add_argument("--version", action="version", version=f"{APP_NAME} {__version__}")
    sub = p.add_subparsers(dest="command", metavar="<命令>")

    # inspect
    sp = sub.add_parser("inspect", help="检查文档：大纲、统计、占位符、问题")
    sp.add_argument("file", help=".docx / .xlsx / .pptx 文件路径")
    sp.add_argument("--strict", action="store_true", help="把警告（如未填充占位符）也视为校验问题（退出码 1）")
    sp.add_argument("--json", action="store_true", help="输出结构化 JSON")
    sp.set_defaults(func=cmd_inspect)

    # batch-fill
    sp = sub.add_parser("batch-fill", help="Excel/CSV 驱动的模板批量生成并打包 ZIP")
    sp.add_argument("-t", "--template", required=True, help="模板文件 .docx / .pptx / .xlsx")
    sp.add_argument("-d", "--data", required=True, help="数据源 .xlsx / .csv")
    sp.add_argument("-o", "--out", required=True, help="输出目录")
    sp.add_argument("--mapping", help='手工映射（JSON），如 \'{"姓名":"姓名","入职日期":"入职时间"}\'')
    sp.add_argument("--filename-pattern", help="输出文件名规则，如 '合同_{{客户名}}_{{日期}}.docx'")
    sp.add_argument("--sheet", help="数据源工作表名（默认第一个）")
    sp.add_argument("--limit", type=int, help="最多生成多少份（调试用）")
    sp.add_argument("--strict", action="store_true", help="存在未映射占位符时报错")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_batch_fill)

    # excel
    ep = sub.add_parser("excel", help="Excel 工具：合并 / 拆分 / 清洗 / 分组汇总")
    esub = ep.add_subparsers(dest="excel_cmd", metavar="<子命令>")
    s = esub.add_parser("merge", help="合并多个 .xlsx/.csv")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--mode", choices=["vertical", "sheets"], default="vertical")
    s.add_argument("--json", action="store_true")
    s = esub.add_parser("split", help="按某列的值拆分为多个 .xlsx 并打包 ZIP")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("--by", "--column", dest="column", required=True, help="分组列（列名 / 列字母 / 序号）")
    s.add_argument("-o", "--out-dir", required=True)
    s.add_argument("--sheet")
    s.add_argument("--json", action="store_true")
    s = esub.add_parser("clean", help="数据清洗：去空格、删空行、去重、规范化日期/数字、选列改名")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--sheet")
    s.add_argument("--trim", action=argparse.BooleanOptionalAction, default=True, help="去除首尾空格（默认开）")
    s.add_argument("--remove-empty", action=argparse.BooleanOptionalAction, default=True, help="删除空行（默认开）")
    s.add_argument("--dedupe-by", help="去重键列（逗号分隔），如 记录编号 或 姓名,日期")
    s.add_argument("--normalize-dates", action="store_true", help="把文本日期规范为 YYYY-MM-DD 日期值")
    s.add_argument("--normalize-numbers", action="store_true", help="把 '1,234.50' / '¥1,200' / '12.5%' 转为数值")
    s.add_argument("--keep-cols", help="只保留这些列（逗号分隔，按给定顺序）")
    s.add_argument("--rename", help='列改名 JSON，如 \'{"旧列名":"新列名"}\'')
    s.add_argument("--json", action="store_true")
    s = esub.add_parser("summary", help="多文件分组汇总 → 带样式的 .xlsx 报表")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--group-by", required=True, help="分组列（多个用逗号分隔）")
    s.add_argument("--metrics", help="汇总指标：'收入:sum,工时:avg' 或 JSON 数组")
    s.add_argument("--json", action="store_true")
    ep.set_defaults(func=cmd_excel, excel_cmd=None)

    # word
    wp = sub.add_parser("word", help="Word 工具：合并 / 批量替换 / 提取表格 / 提取图片")
    wsub = wp.add_subparsers(dest="word_cmd", metavar="<子命令>")
    s = wsub.add_parser("merge", help="合并多个 .docx")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--no-page-break", action="store_true", help="文档之间不插入分页符")
    s.add_argument("--json", action="store_true")
    for nm, hlp in (("replace", "批量查找替换"),):
        s = wsub.add_parser(nm, help=hlp)
        s.add_argument("-i", "--inputs", nargs="+", required=True)
        s.add_argument("--find", required=True)
        s.add_argument("--replace", default="")
        s.add_argument("--output-dir")
        s.add_argument("--in-place", action="store_true", help="原地修改（原子替换，失败自动回滚）")
        s.add_argument("--regex", action="store_true")
        s.add_argument("--ignore-case", action="store_true")
        s.add_argument("--dry-run", action="store_true", help="只预览替换处数与差异，不写文件")
        s.add_argument("--json", action="store_true")
    s = wsub.add_parser("extract-tables", help="提取所有表格到多工作表 .xlsx")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--json", action="store_true")
    s = wsub.add_parser("extract-images", help="提取所有内嵌图片到 .zip")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--json", action="store_true")
    wp.set_defaults(func=cmd_word, word_cmd=None)

    # ppt
    pp = sub.add_parser("ppt", help="PPT 工具：合并 / 批量替换 / 提取大纲 / JSON 蓝图生成")
    psub = pp.add_subparsers(dest="ppt_cmd", metavar="<子命令>")
    s = psub.add_parser("merge", help="合并多个 .pptx")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--json", action="store_true")
    s = psub.add_parser("replace", help="批量查找替换")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("--find", required=True)
    s.add_argument("--replace", default="")
    s.add_argument("--output-dir")
    s.add_argument("--in-place", action="store_true")
    s.add_argument("--regex", action="store_true")
    s.add_argument("--ignore-case", action="store_true")
    s.add_argument("--dry-run", action="store_true")
    s.add_argument("--json", action="store_true")
    s = psub.add_parser("extract", help="提取大纲到 .xlsx 和/或 .md")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", help="输出 .xlsx 路径")
    s.add_argument("--md", help="输出 .md 大纲路径")
    s.add_argument("--json", action="store_true")
    s = psub.add_parser("blueprint", help="JSON 蓝图 → PPTX")
    s.add_argument("blueprint", help="蓝图 JSON 文件路径")
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--theme", choices=["slate", "warm", "mono"], help="主题（默认取蓝图里的 theme 或 slate）")
    s.add_argument("--json", action="store_true")
    s = psub.add_parser("from-excel", help="Excel / CSV → 带原生可编辑图表的 PPT（5 页）")
    s.add_argument("-i", "--input", required=True, help=".xlsx / .csv 文件路径")
    s.add_argument("-o", "--output", required=True, help="输出 .pptx 路径")
    s.add_argument("--sheet", help="工作表名（默认第一个）")
    s.add_argument("--category", help="类别列（默认自动推断）")
    s.add_argument("--values", help="数值列（逗号分隔，默认自动推断数值列）")
    s.add_argument("--chart-type", dest="chart_type", choices=["column", "bar", "line", "pie"], default="column")
    s.add_argument("--aggregate", choices=["sum", "avg", "count", "none"], default="none", help="按类别聚合（默认不聚合）")
    s.add_argument("--title", help="演示文稿主标题")
    s.add_argument("--subtitle", help="演示文稿副标题")
    s.add_argument("--theme", choices=["slate", "warm", "mono"], default="slate")
    s.add_argument("--json", action="store_true")
    pp.set_defaults(func=cmd_ppt, ppt_cmd=None)

    # pdf
    dp = sub.add_parser("pdf", help="PDF 工具箱：合并 / 拆分抽页 / 水印 / 加密解密 / 提取文字表格（无需 LibreOffice）")
    dsub = dp.add_subparsers(dest="pdf_cmd", metavar="<子命令>")
    s = dsub.add_parser("merge", help="按顺序合并多个 PDF")
    s.add_argument("-i", "--inputs", nargs="+", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--password", help="已加密 PDF 的打开密码")
    s.add_argument("--json", action="store_true")
    s = dsub.add_parser("split", help="拆分抽页：每页一个 / 自定义页码范围 / 每 N 页一组")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--out-dir", required=True)
    s.add_argument("--mode", choices=["single", "ranges", "chunks"], default="single")
    s.add_argument("--ranges", help="页码范围，如 '1-3,5,8-10'")
    s.add_argument("--chunk-size", dest="chunk_size", type=int, help="每 N 页一组（chunks 模式）")
    s.add_argument("--password")
    s.add_argument("--json", action="store_true")
    s = dsub.add_parser("watermark", help="添加对角半透明文字水印（支持中文）")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--text", required=True, help="水印文字（中 / 英文）")
    s.add_argument("--font-size", dest="font_size", type=float, default=48)
    s.add_argument("--opacity", type=float, default=0.15)
    s.add_argument("--angle", type=float, default=45)
    s.add_argument("--color", default="#6B6A63", help="颜色 #RRGGBB")
    s.add_argument("--password")
    s.add_argument("--json", action="store_true")
    s = dsub.add_parser("encrypt", help="设置打开密码（默认 AES-256）")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--password", required=True, help="打开密码（至少 4 位）")
    s.add_argument("--owner-password", dest="owner_password", help="所有者密码（默认同打开密码）")
    s.add_argument("--algorithm", default="AES-256", choices=["AES-256", "AES-128", "RC4-128"])
    s.add_argument("--json", action="store_true")
    s = dsub.add_parser("decrypt", help="用正确密码解除 PDF 密码保护")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("-o", "--output", required=True)
    s.add_argument("--password", default="")
    s.add_argument("--json", action="store_true")
    s = dsub.add_parser("extract", help="提取逐页文字（txt / md）与表格（xlsx）")
    s.add_argument("-i", "--input", required=True)
    s.add_argument("--txt", help="输出纯文本 .txt 路径")
    s.add_argument("--md", help="输出 Markdown .md 路径")
    s.add_argument("--tables", help="输出表格 .xlsx 路径")
    s.add_argument("--table-mode", dest="table_mode", choices=["per_table", "merged"], default="per_table")
    s.add_argument("--password")
    s.add_argument("--json", action="store_true")
    dp.set_defaults(func=cmd_pdf, pdf_cmd=None)

    # watch
    gp = sub.add_parser("watch", help="监控文件夹自动跑：规则管理 / 立即扫描 / 前台轮询")
    gsub = gp.add_subparsers(dest="watch_cmd", metavar="<子命令>")
    s = gsub.add_parser("add", help="添加一条监控规则")
    s.add_argument("--name", help="规则名称")
    s.add_argument("--watch-dir", dest="watch_dir", required=True, help="要监控的文件夹")
    s.add_argument("--output-dir", dest="output_dir", required=True, help="处理结果输出目录")
    s.add_argument("--archive-dir", dest="archive_dir", help="成功后源文件移入的归档目录（可选）")
    s.add_argument("--error-dir", dest="error_dir", help="失败源文件隔离目录（可选）")
    s.add_argument("--glob", default="*.*", help="文件名通配符（默认 *.*，可用 ; 分隔多个）")
    s.add_argument("--action", required=True,
                   choices=["excel_clean", "excel_summary", "word_replace", "pdf_watermark", "excel_to_chart_ppt", "workflow"])
    s.add_argument("--params", help="动作参数 JSON，如 '{\"text\":\"内部资料\"}'")
    s.add_argument("--interval", type=int, default=5, help="轮询间隔秒（默认 5，最小 2）")
    s.add_argument("--disabled", action="store_true", help="创建后设为停用")
    s.add_argument("--data-dir", dest="data_dir", help="数据目录（规则 / 指纹 / 历史）")
    s.add_argument("--json", action="store_true")
    s = gsub.add_parser("list", help="列出规则与最近事件")
    s.add_argument("--history", type=int, default=10)
    s.add_argument("--data-dir", dest="data_dir")
    s.add_argument("--json", action="store_true")
    s = gsub.add_parser("remove", help="删除一条监控规则")
    s.add_argument("id", help="规则 ID")
    s.add_argument("--data-dir", dest="data_dir")
    s.add_argument("--json", action="store_true")
    s = gsub.add_parser("scan", help="立即扫描一次（确定性同步触发）")
    s.add_argument("--id", help="只扫描指定规则（默认扫描全部启用规则）")
    s.add_argument("--data-dir", dest="data_dir")
    s.add_argument("--json", action="store_true")
    s = gsub.add_parser("run", help="前台轮询运行（Ctrl+C 或 --max-seconds 退出）")
    s.add_argument("--id", help="只运行指定规则")
    s.add_argument("--max-seconds", dest="max_seconds", type=float, help="最多运行多少秒（测试 / 定时用）")
    s.add_argument("--data-dir", dest="data_dir")
    s.add_argument("--json", action="store_true")
    gp.set_defaults(func=cmd_watch, watch_cmd=None)

    # convert-pdf
    sp = sub.add_parser("convert-pdf", help="批量转换 PDF（需要本机 LibreOffice）")
    sp.add_argument("-i", "--inputs", nargs="+", required=True)
    sp.add_argument("-o", "--output", required=True)
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_convert_pdf)

    # workflow
    fp = sub.add_parser("workflow", help="JSON 批处理工作流：运行 / 校验")
    fsub = fp.add_subparsers(dest="workflow_cmd", metavar="<子命令>")
    s = fsub.add_parser("run", help="执行工作流配方")
    s.add_argument("recipe", help="配方 .json 文件路径")
    s.add_argument("--base-dir", default=".", help="配方中相对路径的基准目录（默认当前目录）")
    s.add_argument("--dry-run", action="store_true", help="仅校验与演练，不写入任何文件")
    s.add_argument("--json", action="store_true")
    s = fsub.add_parser("validate", help="只校验配方结构")
    s.add_argument("recipe")
    s.add_argument("--json", action="store_true")
    fp.set_defaults(func=cmd_workflow, workflow_cmd=None)

    # doctor
    sp = sub.add_parser("doctor", help="环境自检")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_doctor)

    # make-samples
    sp = sub.add_parser("make-samples", help="生成中文业务示例文件")
    sp.add_argument("--out", help="输出目录（默认 ./sample_data）")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_make_samples)

    # serve
    sp = sub.add_parser("serve", help="启动本地 Web 工作台")
    sp.add_argument("--host", default="127.0.0.1")
    sp.add_argument("--port", type=int, default=8765)
    sp.add_argument("--no-browser", action="store_true", help="不自动打开浏览器")
    sp.add_argument("--data-dir", help="数据目录（上传/输出/日志），默认 ./data")
    sp.set_defaults(func=cmd_serve)

    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    raw_argv = list(sys.argv[1:] if argv is None else argv)
    JsonArgumentParser.json_mode = "--json" in raw_argv
    args = parser.parse_args(raw_argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 0
    if not hasattr(args, "func"):
        # 如 `python cli.py excel` 没带子命令
        parser.print_help()
        return 2
    for grp_attr in ("excel_cmd", "word_cmd", "ppt_cmd", "workflow_cmd", "pdf_cmd", "watch_cmd"):
        if hasattr(args, grp_attr) and getattr(args, grp_attr) is None:
            parser.print_help()
            return 2
    as_json = bool(getattr(args, "json", False))
    try:
        return int(args.func(args) or 0)
    except EngineError as exc:
        if as_json:
            print(json.dumps({"ok": False, "error": exc.to_dict()}, ensure_ascii=False, indent=2))
        else:
            print(f"✗ 错误（{exc.code}）：{exc.message}", file=sys.stderr)
        return 1
    except FileNotFoundError as exc:
        if as_json:
            print(json.dumps({"ok": False, "error": {"code": "file_not_found", "message": str(exc)}},
                             ensure_ascii=False))
        else:
            print(f"✗ 错误：文件不存在 —— {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已取消", file=sys.stderr)
        return 130
    except Exception as exc:  # noqa: BLE001
        if as_json:
            print(json.dumps({"ok": False, "error": {"code": "internal_error", "message": str(exc)}},
                             ensure_ascii=False))
        else:
            print(f"✗ 未预期的错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
