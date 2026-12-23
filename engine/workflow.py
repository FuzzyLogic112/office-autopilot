"""JSON 批处理工作流（配方）：把多个 Office 操作串成流水线，原子执行、失败回滚。

配方示例（.json）::

    {
      "name": "月底报表流水线",
      "description": "合并月报 → 清洗 → 分组汇总 → 批量生成录用通知书",
      "steps": [
        {"op": "excel.merge", "inputs": ["a.xlsx", "b.xlsx"], "output": "out/合并.xlsx"},
        {"op": "excel.clean", "input": "out/合并.xlsx", "output": "out/清洗.xlsx",
         "options": {"trim": true, "dedupe_keys": ["记录编号"]}},
        {"op": "excel.summary", "inputs": ["out/清洗.xlsx"], "output": "out/汇总.xlsx",
         "group_by": "部门", "metrics": ["收入:sum", "工时:avg"]},
        {"op": "batch.fill", "template": "模板.docx", "data": "名单.xlsx",
         "output_dir": "out/文档", "filename_pattern": "通知书_{{姓名}}.docx"}
      ]
    }

执行时所有输出先写入临时暂存目录，并记录「逻辑路径 → 暂存路径」映射；后续步骤
读取前面步骤的输出时自动从暂存区读取。只有全部步骤成功才把产物移动到目标位置；
任何一步失败都会丢弃整个暂存区，不会破坏已有文件。
"""
from __future__ import annotations

import glob as _glob
import json
import os
import shutil
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .batch_fill import batch_fill
from .blueprint import generate_deck
from .convert import convert_to_pdf
from .excel_tools import excel_clean, excel_merge, excel_split, excel_summary
from .inspect import inspect_file
from .ppt_tools import ppt_extract, ppt_merge, ppt_replace
from .util import AtomicDir, EngineError, ValidationError, read_json, safe_filename
from .word_tools import word_extract_images, word_extract_tables, word_merge, word_replace

SUPPORTED_OPS = [
    "inspect",
    "batch.fill",
    "excel.merge", "excel.split", "excel.clean", "excel.summary",
    "word.merge", "word.replace", "word.extract-tables", "word.extract-images",
    "ppt.merge", "ppt.replace", "ppt.extract", "ppt.blueprint",
    "convert.pdf",
]

_OP_ALIASES = {
    "batch_fill": "batch.fill", "batch-fill": "batch.fill",
    "excel_merge": "excel.merge", "excel_split": "excel.split",
    "excel_clean": "excel.clean", "excel_summary": "excel.summary",
    "word_merge": "word.merge", "word_replace": "word.replace",
    "word_extract_tables": "word.extract-tables", "word_extract_images": "word.extract-images",
    "ppt_merge": "ppt.merge", "ppt_replace": "ppt.replace",
    "ppt_extract": "ppt.extract", "ppt_blueprint": "ppt.blueprint",
    "convert_pdf": "convert.pdf", "convert-pdf": "convert.pdf",
}


def normalize_op(op: str) -> str:
    o = str(op or "").strip()
    return _OP_ALIASES.get(o, o)


def validate_recipe(recipe: Any) -> Dict[str, Any]:
    """校验并规范化配方结构（不执行）。"""
    if not isinstance(recipe, dict):
        raise ValidationError("工作流配方必须是一个 JSON 对象", code="invalid_recipe")
    steps = recipe.get("steps")
    if not isinstance(steps, list) or not steps:
        raise ValidationError("配方缺少 steps 数组（至少 1 步）", code="invalid_recipe")
    if len(steps) > 100:
        raise ValidationError("配方步骤过多（上限 100 步）", code="invalid_recipe")
    norm_steps: List[Dict[str, Any]] = []
    for i, st in enumerate(steps, 1):
        if not isinstance(st, dict):
            raise ValidationError(f"第 {i} 步必须是对象", code="invalid_recipe")
        op = normalize_op(st.get("op"))
        if op not in SUPPORTED_OPS:
            raise ValidationError(
                f"第 {i} 步：不支持的操作「{st.get('op')}」（支持：{', '.join(SUPPORTED_OPS)}）",
                code="invalid_recipe",
            )
        s2 = dict(st)
        s2["op"] = op
        norm_steps.append(s2)
    out = dict(recipe)
    out["name"] = str(recipe.get("name") or "未命名工作流").strip()
    out["description"] = str(recipe.get("description") or "").strip()
    out["steps"] = norm_steps
    return out


def load_recipe(recipe: Any) -> Dict[str, Any]:
    if isinstance(recipe, dict):
        return validate_recipe(recipe)
    if isinstance(recipe, (str, Path)):
        s = str(recipe).strip()
        p = Path(s)
        if p.suffix.lower() == ".json" and p.exists():
            return validate_recipe(read_json(p))
        try:
            return validate_recipe(json.loads(s))
        except json.JSONDecodeError as exc:
            raise ValidationError(f"无法解析工作流配方：请传入 JSON 对象、JSON 文本或 .json 文件路径（{exc}）",
                                  code="invalid_recipe")
    raise ValidationError("工作流配方必须是 JSON 对象", code="invalid_recipe")


class _Ctx:
    def __init__(self, base: Path, staging: AtomicDir):
        self.base = base
        self.staging = staging
        self.out_map: Dict[str, Path] = {}  # 逻辑绝对路径 -> 暂存路径（文件或目录）
        self.logical_outputs: List[str] = []

    def logical(self, p: str) -> Path:
        pp = Path(os.path.expanduser(str(p)))
        if not pp.is_absolute():
            pp = self.base / pp
        return pp.resolve()

    def _mapped_path(self, logical: Path) -> Optional[Path]:
        """若逻辑路径来自之前步骤的输出（文件或其所在输出目录），返回对应暂存路径。"""
        s = str(logical)
        if s in self.out_map:
            cand = self.out_map[s]
            if cand.exists():
                return cand
        best: Optional[Tuple[str, Path]] = None
        for ldir, sdir in self.out_map.items():
            if s == ldir or s.startswith(ldir + os.sep):
                try:
                    if not sdir.is_dir():
                        continue
                except Exception:
                    continue
                if best is None or len(ldir) > len(best[0]):
                    best = (ldir, sdir)
        if best is not None:
            rel = os.path.relpath(s, best[0])
            cand = best[1] / rel
            if cand.exists():
                return cand
        return None

    def resolve_in(self, p: "str | Path") -> Path:
        logical = self.logical(str(p))
        mapped = self._mapped_path(logical)
        if mapped is not None:
            return mapped
        if not logical.exists():
            raise ValidationError(f"输入文件不存在：{p}（在 {self.base} 下查找）", code="file_not_found")
        return logical

    def _glob_matches(self, p: str) -> List[Path]:
        """展开通配符：既匹配真实输入文件，也匹配前面步骤在暂存区生成的输出。"""
        import fnmatch

        found: List[Path] = []
        seen = set()

        def _add(cand: Path) -> None:
            key = str(cand)
            if key not in seen and cand.is_file():
                seen.add(key)
                found.append(cand)

        pattern = os.path.expanduser(p)
        if not os.path.isabs(pattern):
            pattern = str(self.base / pattern)
        for m in sorted(_glob.glob(pattern, recursive=True)):
            mp = Path(m).resolve()
            if mp.is_file():
                mapped = self._mapped_path(mp)
                _add(mapped if mapped is not None else mp)

        p_norm = p.replace("\\", "/").lstrip("./")
        if not os.path.isabs(p):
            for ldir, sdir in self.out_map.items():
                if not sdir.exists():
                    continue
                try:
                    ldir_rel = Path(ldir).relative_to(self.base).as_posix()
                except ValueError:
                    continue
                if sdir.is_file():
                    if (fnmatch.fnmatchcase(ldir_rel, p_norm)
                            or fnmatch.fnmatchcase(Path(ldir_rel).name, Path(p_norm).name)):
                        _add(sdir)
                    continue
                if p_norm == ldir_rel or fnmatch.fnmatchcase(ldir_rel, p_norm):
                    for c in sorted(sdir.rglob("*")):
                        _add(c)
                elif p_norm.startswith(ldir_rel + "/"):
                    sub = p_norm[len(ldir_rel) + 1:]
                    for c in sorted(sdir.glob(sub)):
                        _add(c)
        else:
            for ldir, sdir in self.out_map.items():
                if sdir.is_file() and fnmatch.fnmatchcase(ldir, p.replace("\\", "/")):
                    _add(sdir)
        if not found:
            raise ValidationError(f"通配符没有匹配到任何文件：{p}", code="no_matches")
        return found

    def resolve_inputs(self, params: Dict[str, Any]) -> List[Path]:
        raw = params.get("inputs")
        if raw is None and "input" in params:
            raw = [params["input"]]
        if isinstance(raw, (str, Path)):
            raw = [raw]
        if not isinstance(raw, list) or not raw:
            raise ValidationError("缺少 inputs（要处理的文件列表）", code="missing_inputs")
        resolved: List[Path] = []
        for item in raw:
            p = str(item)
            if any(ch in p for ch in "*?["):
                resolved.extend(self._glob_matches(p))
            else:
                r = self.resolve_in(p)
                if r.is_dir():
                    raise ValidationError(f"输入是一个目录而不是文件：{p}", code="invalid_input")
                resolved.append(r)
        return resolved

    def resolve_out_file(self, p: str) -> Tuple[Path, Path]:
        logical = self.logical(p)
        try:
            rel = logical.relative_to(self.base)
        except ValueError:
            rel = Path("_external") / logical.name
        staged = self.staging.path(str(rel))
        # 返回文件目标路径（清理 staging.path 已创建的父目录结构无影响）
        self.out_map[str(logical)] = staged
        if str(logical) not in self.logical_outputs:
            self.logical_outputs.append(str(logical))
        return staged, logical

    def resolve_out_dir(self, p: str) -> Tuple[Path, Path]:
        logical = self.logical(p)
        try:
            rel = logical.relative_to(self.base)
        except ValueError:
            rel = Path("_external") / logical.name
        staged = self.staging.root / rel
        staged.mkdir(parents=True, exist_ok=True)
        self.out_map[str(logical)] = staged
        if str(logical) not in self.logical_outputs:
            self.logical_outputs.append(str(logical))
        return staged, logical


def _need(params: Dict[str, Any], *names: str) -> Any:
    for n in names:
        if n in params and params[n] is not None:
            return params[n]
    raise ValidationError(f"缺少必填字段：{names[0]}", code="missing_field")


def _summary_text(kind: str, res: Dict[str, Any]) -> str:
    if kind == "batch.fill":
        return f"生成 {res['generated']} 份（{res['template_kind'].upper()}），打包 {res['zip_name']}"
    if kind == "excel.merge":
        return f"合并 {len(res['files'])} 个文件 → {res['rows']} 行"
    if kind == "excel.split":
        return f"按「{res['column']}」拆成 {len(res['groups'])} 个文件（{res['total_rows']} 行）"
    if kind == "excel.clean":
        return (f"清洗 {res['rows_before']} → {res['rows_after']} 行（去重 {res['removed_duplicates']}，"
                f"空行 {res['removed_empty_rows']}，去空格 {res['trimmed_cells']} 处）")
    if kind == "excel.summary":
        return f"{res['source_rows']} 条记录 → {res['groups']} 组汇总"
    if kind == "word.merge":
        return f"合并 {res['merged']} 个文档"
    if kind == "word.replace":
        return f"替换 {res['total_replacements']} 处（{len(res['files'])} 个文件）"
    if kind == "word.extract-tables":
        return f"提取 {res['count']} 张表格"
    if kind == "word.extract-images":
        return f"提取 {res['count']} 张图片"
    if kind == "ppt.merge":
        return f"合并 {res['merged']} 个演示文稿 → {res['slides']} 页"
    if kind == "ppt.replace":
        return f"替换 {res['total_replacements']} 处（{len(res['files'])} 个文件）"
    if kind == "ppt.extract":
        return f"提取 {res['slides_count']} 页大纲"
    if kind == "ppt.blueprint":
        return f"按蓝图生成 {res['slides']} 页（主题 {res['theme']}）"
    if kind == "convert.pdf":
        return f"转换 {res['converted']} 个 PDF，失败 {res['failed']} 个"
    if kind == "inspect":
        return f"检查 {len(res['files'])} 个文件"
    return "完成"


def _exec_step(op: str, params: Dict[str, Any], ctx: _Ctx, dry_run: bool) -> Tuple[Dict[str, Any], List[str]]:
    """执行单步，返回 (结果摘要, 该步产出的逻辑路径列表)。"""
    produced: List[str] = []

    def _track_file(p: str) -> None:
        produced.append(str(ctx.logical(p)))

    if op == "inspect":
        paths = ctx.resolve_inputs(params)
        files = []
        for p in paths:
            info = inspect_file(p)
            files.append({"file": info["name"], "kind": info["kind"], "valid": info["valid"],
                          "placeholders": info["placeholders"]["names"],
                          "issues": len(info["issues"]), "stats": info["stats"]})
        return {"files": files, "results": files}, []

    if op == "batch.fill":
        template = ctx.resolve_in(_need(params, "template"))
        data = ctx.resolve_in(_need(params, "data"))
        out_logical = str(_need(params, "output_dir", "output"))
        out_staged, _ = ctx.resolve_out_dir(out_logical)
        res = batch_fill(template, data, out_staged,
                         mapping=params.get("mapping"),
                         filename_pattern=params.get("filename_pattern"),
                         sheet=params.get("sheet"),
                         limit=params.get("limit"),
                         strict=bool(params.get("strict", False)))
        out_dir_abs = ctx.logical(out_logical)
        for f in res["files"]:
            produced.append(str(out_dir_abs / f))
        produced.append(str(out_dir_abs / res["zip_name"]))
        res["out_dir"] = str(out_dir_abs)
        res["zip"] = str(out_dir_abs / res["zip_name"])
        return res, produced

    if op == "excel.merge":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = excel_merge(inputs, staged, mode=params.get("mode", "vertical"))
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "excel.split":
        inputs = ctx.resolve_inputs(params)
        inp = inputs[0]
        column = _need(params, "column", "by", "by_column")
        out_logical = str(_need(params, "output_dir", "output"))
        out_staged, _ = ctx.resolve_out_dir(out_logical)
        res = excel_split(inp, column, out_staged, sheet=params.get("sheet"))
        out_dir_abs = ctx.logical(out_logical)
        for g in res["groups"]:
            produced.append(str(out_dir_abs / g["file"]))
        produced.append(str(out_dir_abs / Path(res["zip"]).name))
        res["out_dir"] = str(out_dir_abs)
        res["zip"] = str(out_dir_abs / Path(res["zip"]).name)
        return res, produced

    if op == "excel.clean":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        opts = dict(params.get("options") or {})
        for k in ("sheet", "trim", "remove_empty", "dedupe_keys", "normalize_dates",
                  "normalize_numbers", "keep_columns", "rename"):
            if k in params and k not in opts:
                opts[k] = params[k]
        res = excel_clean(inputs[0], staged, **opts)
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "excel.summary":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = excel_summary(inputs, staged, group_by=_need(params, "group_by"),
                            metrics=params.get("metrics"))
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "word.merge":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = word_merge(inputs, staged, page_break=bool(params.get("page_break", True)))
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "word.replace":
        inputs = ctx.resolve_inputs(params)
        find = _need(params, "find")
        replace = str(params.get("replace", ""))
        if params.get("in_place"):
            res = word_replace(inputs, find, replace, regex=bool(params.get("regex")),
                               ignore_case=bool(params.get("ignore_case")), in_place=True,
                               dry_run=dry_run)
            return res, [str(p) for p in inputs] if not dry_run else []
        out_logical = params.get("output_dir")
        if not out_logical:
            raise ValidationError("word.replace 需要 output_dir（或 in_place: true）", code="missing_field")
        out_staged, _ = ctx.resolve_out_dir(str(out_logical))
        res = word_replace(inputs, find, replace, output_dir=out_staged,
                           regex=bool(params.get("regex")), ignore_case=bool(params.get("ignore_case")),
                           dry_run=dry_run)
        out_dir_abs = ctx.logical(str(out_logical))
        if not dry_run:
            for f in res["outputs"]:
                produced.append(str(out_dir_abs / Path(f).name))
        res["out_dir"] = str(out_dir_abs)
        return res, produced

    if op == "word.extract-tables":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = word_extract_tables(inputs, staged)
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "word.extract-images":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = word_extract_images(inputs[0], staged)
        res["zip"] = str(logical)
        return res, [str(logical)]

    if op == "ppt.merge":
        inputs = ctx.resolve_inputs(params)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = ppt_merge(inputs, staged)
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "ppt.replace":
        inputs = ctx.resolve_inputs(params)
        find = _need(params, "find")
        replace = str(params.get("replace", ""))
        if params.get("in_place"):
            res = ppt_replace(inputs, find, replace, regex=bool(params.get("regex")),
                              ignore_case=bool(params.get("ignore_case")), in_place=True,
                              dry_run=dry_run)
            return res, [str(p) for p in inputs] if not dry_run else []
        out_logical = params.get("output_dir")
        if not out_logical:
            raise ValidationError("ppt.replace 需要 output_dir（或 in_place: true）", code="missing_field")
        out_staged, _ = ctx.resolve_out_dir(str(out_logical))
        res = ppt_replace(inputs, find, replace, output_dir=out_staged,
                          regex=bool(params.get("regex")), ignore_case=bool(params.get("ignore_case")),
                          dry_run=dry_run)
        out_dir_abs = ctx.logical(str(out_logical))
        if not dry_run:
            for f in res["outputs"]:
                produced.append(str(out_dir_abs / Path(f).name))
        res["out_dir"] = str(out_dir_abs)
        return res, produced

    if op == "ppt.extract":
        inputs = ctx.resolve_inputs(params)
        out_logical = params.get("output")
        md_logical = params.get("md_output")
        if not out_logical and not md_logical:
            raise ValidationError("ppt.extract 需要 output（.xlsx）或 md_output（.md）", code="missing_field")
        staged_x = staged_m = None
        if out_logical:
            staged_x, lx = ctx.resolve_out_file(str(out_logical))
            produced.append(str(lx))
        if md_logical:
            staged_m, lm = ctx.resolve_out_file(str(md_logical))
            produced.append(str(lm))
        res = ppt_extract(inputs, out_xlsx=staged_x, out_md=staged_m)
        if staged_x:
            res["xlsx"] = str(ctx.logical(str(out_logical)))
        if staged_m:
            res["md"] = str(ctx.logical(str(md_logical)))
        return res, produced

    if op == "ppt.blueprint":
        bp = _need(params, "blueprint")
        if isinstance(bp, str) and not bp.lstrip().startswith("{"):
            bp = ctx.resolve_in(bp)
        staged, logical = ctx.resolve_out_file(_need(params, "output"))
        res = generate_deck(bp, staged, theme=params.get("theme"))
        res["out"] = str(logical)
        return res, [str(logical)]

    if op == "convert.pdf":
        inputs = ctx.resolve_inputs(params)
        out_logical = str(_need(params, "output_dir", "output"))
        out_staged, _ = ctx.resolve_out_dir(out_logical)
        res = convert_to_pdf(inputs, out_staged, timeout=int(params.get("timeout", 240)))
        out_dir_abs = ctx.logical(out_logical)
        for f in res["files"]:
            if f.get("ok") and f.get("output"):
                f["output"] = str(out_dir_abs / Path(f["output"]).name)
                produced.append(f["output"])
        res["out_dir"] = str(out_dir_abs)
        return res, produced

    raise ValidationError(f"不支持的操作：{op}", code="invalid_recipe")


def _move_replace(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.replace(src, dst)
    except OSError:
        shutil.copy2(src, dst)
        src.unlink(missing_ok=True)


def _commit_staging(ctx: _Ctx) -> List[str]:
    moved: List[str] = []
    done_dirs = set()
    for logical, staged in list(ctx.out_map.items()):
        if logical in done_dirs:
            continue
        if staged.is_dir():
            dest = Path(logical)
            dest.mkdir(parents=True, exist_ok=True)
            for f in sorted(staged.rglob("*")):
                if f.is_file():
                    target = dest / f.relative_to(staged)
                    _move_replace(f, target)
                    moved.append(str(target))
            done_dirs.add(logical)
        elif staged.is_file():
            _move_replace(staged, Path(logical))
            moved.append(logical)
            done_dirs.add(logical)
    return moved


def run_workflow(recipe: Any, base_dir: "str | Path", dry_run: bool = False) -> Dict[str, Any]:
    """执行工作流配方。全部成功才落盘；任何一步失败都会回滚整个暂存区。"""
    rec = load_recipe(recipe)
    base = Path(base_dir).expanduser().resolve()
    if not base.exists():
        raise ValidationError(f"工作目录不存在：{base}", code="file_not_found")

    staging = AtomicDir()
    ctx = _Ctx(base, staging)
    step_results: List[Dict[str, Any]] = []
    t_all = time.time()
    try:
        for i, step in enumerate(rec["steps"], 1):
            op = step["op"]
            t0 = time.time()
            try:
                res, produced = _exec_step(op, step, ctx, dry_run)
                step_results.append({
                    "index": i, "op": op, "ok": True,
                    "elapsed_ms": int((time.time() - t0) * 1000),
                    "summary": _summary_text(op, res),
                    "result": res,
                    "outputs": sorted(set(produced)),
                })
            except Exception as exc:
                msg = exc.message if isinstance(exc, EngineError) else str(exc)
                code = exc.code if isinstance(exc, EngineError) else "step_failed"
                raise EngineError(
                    "workflow_failed",
                    f"第 {i} 步（{op}）失败：{msg}",
                    details={"step": i, "op": op, "code": code,
                             "steps_done": [s["op"] for s in step_results]},
                ) from exc
        outputs = sorted(set(str(ctx.logical(p)) for p in ctx.logical_outputs))
        if dry_run:
            staging.abort()
            return {"ok": True, "name": rec["name"], "dry_run": True, "steps": step_results,
                    "outputs": [], "would_outputs": outputs,
                    "elapsed_ms": int((time.time() - t_all) * 1000)}
        moved = _commit_staging(ctx)
        staging._committed = True
        staging.abort()
        return {"ok": True, "name": rec["name"], "dry_run": False, "steps": step_results,
                "outputs": moved, "elapsed_ms": int((time.time() - t_all) * 1000)}
    except Exception:
        staging.abort()
        raise


def default_workflow_recipe() -> Dict[str, Any]:
    """内置示例配方：在 sample_data 目录下可直接运行。"""
    return {
        "name": "月底报表自动化流水线（示例）",
        "description": "合并两份月报 → 清洗去重 → 按部门汇总 → 批量生成录用通知书 → 合并文档 → 生成季度汇报 PPT",
        "steps": [
            {"op": "excel.merge", "inputs": ["多部门月报_A.xlsx", "多部门月报_B.xlsx", "客户回款_C.csv"],
             "output": "工作流输出/01_合并月报.xlsx", "mode": "vertical"},
            {"op": "excel.clean", "input": "工作流输出/01_合并月报.xlsx", "output": "工作流输出/02_清洗后月报.xlsx",
             "options": {"trim": True, "remove_empty": True, "dedupe_keys": ["记录编号"],
                         "normalize_dates": True, "normalize_numbers": True}},
            {"op": "excel.summary", "inputs": ["工作流输出/02_清洗后月报.xlsx"],
             "output": "工作流输出/03_部门收支汇总.xlsx", "group_by": "部门",
             "metrics": ["收入:sum", "支出:sum", "工时:avg", "项目:count"]},
            {"op": "batch.fill", "template": "录用通知书模板.docx", "data": "员工名单.xlsx",
             "output_dir": "工作流输出/04_录用通知书", "filename_pattern": "录用通知书_{{姓名}}.docx"},
            {"op": "word.replace", "inputs": ["员工手册_2025版.docx", "培训通知_2025版.docx"],
             "find": "2025", "replace": "2026", "output_dir": "工作流输出/05_年份更新"},
            {"op": "ppt.blueprint", "blueprint": "演示蓝图.json", "output": "工作流输出/06_季度汇报.pptx",
             "theme": "slate"},
        ],
    }
