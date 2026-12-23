"""文本级操作：保留 run 格式的段落替换，以及 Word / PPT 段落遍历。

Word 的占位符或待替换文本经常被拆散在多个 run（格式片段）里，直接对单个
run 做 str.replace 会漏掉。这里先把一个段落的所有 run 文本拼起来匹配，再把
替换结果写回第一个重叠的 run，并删掉后续 run 中重叠的片段 —— 这样能最大
程度保留原有的加粗、字号、颜色等行内格式。
"""
from __future__ import annotations

import re
from typing import Any, Callable, Dict, Iterable, Iterator, List, Pattern, Sequence, Tuple

from .util import ValidationError

# {{ name }} / {{name}} / {{ 客户 名 }} —— 不跨行、不含花括号
PLACEHOLDER_RE: Pattern[str] = re.compile(r"\{\{\s*([^{}\n]+?)\s*\}\}")


def placeholder_name(raw: str) -> str:
    return raw.strip()


def build_pattern(find: str, regex: bool = False, ignore_case: bool = False) -> Pattern[str]:
    if find is None or find == "":
        raise ValidationError("查找内容不能为空", code="empty_find")
    flags = re.IGNORECASE if ignore_case else 0
    if regex:
        try:
            return re.compile(find, flags)
        except re.error as exc:
            raise ValidationError(f"正则表达式无效：{exc}", code="invalid_regex")
    return re.compile(re.escape(find), flags)


def make_repl_fn(replace: str, regex: bool = False) -> Callable[[re.Match], str]:
    """构造替换回调。正则模式支持 \\1 / \\g<name> 分组引用。"""
    if regex:
        def _fn(m: re.Match) -> str:
            try:
                return m.expand(replace)
            except re.error as exc:
                raise ValidationError(
                    f"替换文本中的分组引用无效：{exc}", code="invalid_replacement"
                )
        return _fn
    return lambda m: replace


def replace_paragraph(
    paragraph: Any,
    pattern: Pattern[str],
    repl_fn: Callable[[re.Match], str],
    samples: List[Dict[str, str]] | None = None,
    sample_limit: int = 4,
    context: int = 18,
) -> int:
    """在段落内执行正则替换，保留 run 格式。返回替换次数。"""
    runs = list(paragraph.runs)
    if not runs:
        return 0
    full = "".join(r.text or "" for r in runs)
    raw_matches = list(pattern.finditer(full))
    if not raw_matches:
        return 0

    replacements: List[Tuple[int, int, str]] = []
    for m in raw_matches:
        s, e = m.span()
        if s == e:  # 零宽匹配（如 ^ 或 $）跳过，避免死循环式改写
            continue
        rep = repl_fn(m)
        replacements.append((s, e, rep))
        if samples is not None and len(samples) < sample_limit:
            before = full[max(0, s - context): min(len(full), e + context)]
            after = full[max(0, s - context): s] + rep + full[e: min(len(full), e + context)]
            samples.append({"before": before, "after": after})
    if not replacements:
        return 0

    run_spans: List[Tuple[Any, int, int]] = []
    pos = 0
    for r in runs:
        t = r.text or ""
        run_spans.append((r, pos, pos + len(t)))
        pos += len(t)

    # 从后往前替换，保证前面匹配在 run 内的偏移量不受后面修改影响
    for s, e, rep in reversed(replacements):
        first = True
        for r, rs, re_ in run_spans:
            if re_ <= s or rs >= e:
                continue
            t = r.text or ""
            ls = max(s - rs, 0)
            le = min(e - rs, len(t))
            if first:
                r.text = t[:ls] + rep + t[le:]
                first = False
            else:
                r.text = t[:ls] + t[le:]
    return len(replacements)


# ---------------------------------------------------------------------------
# Word 段落遍历
# ---------------------------------------------------------------------------
def _iter_xml_paragraphs(root: Any, parent: Any) -> Iterator[Any]:
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph

    for p_el in root.iter(qn("w:p")):
        yield Paragraph(p_el, parent)


def iter_table_paragraphs(table: Any) -> Iterator[Any]:
    for row in table.rows:
        seen_cells = set()
        for cell in row.cells:
            key = id(cell._tc)
            if key in seen_cells:  # 合并单元格会重复返回
                continue
            seen_cells.add(key)
            for p in cell.paragraphs:
                yield p
            for nested in cell.tables:
                yield from iter_table_paragraphs(nested)


def iter_header_footer_paragraphs(doc: Any) -> Iterator[Any]:
    seen_parts = set()
    for section in doc.sections:
        for hf in (section.header, section.footer, section.first_page_header,
                   section.first_page_footer, section.even_page_header, section.even_page_footer):
            try:
                if hf.is_linked_to_previous:
                    continue
                part_key = id(hf.part)
                if part_key in seen_parts:
                    continue
                seen_parts.add(part_key)
                for p in hf.paragraphs:
                    yield p
                for table in hf.tables:
                    yield from iter_table_paragraphs(table)
            except Exception:
                continue


def iter_docx_paragraphs(doc: Any) -> Iterator[Any]:
    """遍历 Word 文档里的所有段落：正文、嵌套表格、文本框、页眉页脚。"""
    yield from _iter_xml_paragraphs(doc.element.body, doc)
    yield from iter_header_footer_paragraphs(doc)


# ---------------------------------------------------------------------------
# PPT 段落遍历
# ---------------------------------------------------------------------------
def _iter_pptx_shapes(shapes: Any) -> Iterator[Any]:
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type == 6 or hasattr(shape, "shapes"):  # MSO_SHAPE_TYPE.GROUP
                yield from _iter_pptx_shapes(shape.shapes)
        except Exception:
            continue


def iter_pptx_paragraphs(prs: Any, include_notes: bool = True) -> Iterator[Any]:
    for slide in prs.slides:
        for shape in _iter_pptx_shapes(slide.shapes):
            try:
                if getattr(shape, "has_text_frame", False):
                    for p in shape.text_frame.paragraphs:
                        yield p
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for p in cell.text_frame.paragraphs:
                                yield p
            except Exception:
                continue
        if include_notes and getattr(slide, "has_notes_slide", False):
            try:
                tf = slide.notes_slide.notes_text_frame
                if tf is not None:
                    for p in tf.paragraphs:
                        yield p
            except Exception:
                pass


# ---------------------------------------------------------------------------
# 占位符扫描
# ---------------------------------------------------------------------------
def count_placeholders(paragraphs: Iterable[Any]) -> Dict[str, int]:
    counts: Dict[str, int] = {}
    for p in paragraphs:
        try:
            text = p.text
        except Exception:
            continue
        for m in PLACEHOLDER_RE.finditer(text or ""):
            name = placeholder_name(m.group(1))
            counts[name] = counts.get(name, 0) + 1
    return counts


def placeholder_names_from_texts(texts: Iterable[str]) -> List[str]:
    seen: List[str] = []
    for t in texts:
        for m in PLACEHOLDER_RE.finditer(t or ""):
            name = placeholder_name(m.group(1))
            if name not in seen:
                seen.append(name)
    return seen


def normalize_column_key(name: str) -> str:
    """列名/占位符名的宽松比较键：忽略大小写、空白、下划线、连字符。"""
    return re.sub(r"[\s_\-]+", "", str(name)).strip().lower()
