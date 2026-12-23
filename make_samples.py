#!/usr/bin/env python3
"""生成中文业务示例文件（等价于 `python cli.py make-samples`）。

用法：
    python make_samples.py                 # 生成到 ./sample_data
    python make_samples.py --out 目录名     # 生成到指定目录
    python make_samples.py --json          # 输出 JSON 清单
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.samples import make_all_samples  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser(description="生成 OfficeAutoPilot 中文业务示例文件")
    ap.add_argument("--out", default=str(ROOT / "sample_data"), help="输出目录（默认 ./sample_data）")
    ap.add_argument("--json", action="store_true", help="输出 JSON 清单")
    args = ap.parse_args()

    res = make_all_samples(Path(args.out))
    if args.json:
        print(json.dumps({"ok": True, "data": res}, ensure_ascii=False, indent=2))
    else:
        print(f"✓ 已生成 {res['count']} 个示例文件 → {res['out_dir']}")
        for f in res["files"]:
            print(f"  · {f['name']}（{f['size_human']}）— {f['description']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
