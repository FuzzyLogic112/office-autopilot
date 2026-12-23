"""表格读取适配层：把 office-workbench 的表格读取器包装成图表 PPT 生成器需要的结构。"""
from __future__ import annotations

from pathlib import Path
from typing import Any

from office_autopilot.core.excel_ops import _read_sheet_table, get_tabular_sheet_names
from office_autopilot.core.util import ValidationError


def read_table(path: str | Path, sheet: str | None = None) -> dict[str, Any]:
    p = Path(path)
    if not p.exists():
        raise ValidationError(f"文件不存在：{p}", code="file_not_found")
    if p.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
        raise ValidationError(f"仅支持 .xlsx / .csv：{p.name}", code="unsupported_file_type")
    try:
        sheets = get_tabular_sheet_names(p)
        title, headers, rows, _warnings = _read_sheet_table(p, sheet_name=sheet, header_row=1)
    except KeyError as exc:
        raise ValidationError(f"工作表不存在：{sheet}", code="sheet_not_found") from exc
    except Exception as exc:  # noqa: BLE001
        raise ValidationError(f"读取表格失败：{exc}", code="read_error") from exc
    dict_rows = [dict(zip(headers, r)) for r in rows]
    return {
        "path": str(p),
        "name": p.name,
        "columns": headers,
        "rows": dict_rows,
        "total_rows": len(dict_rows),
        "sheets": sheets,
        "sheet": title,
        "formats": {},
    }
