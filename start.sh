#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

PY="${PYTHON:-python3}"
if ! command -v "$PY" >/dev/null 2>&1; then
  PY=python
fi
if ! command -v "$PY" >/dev/null 2>&1; then
  echo "[错误] 未检测到 Python，请先安装 Python 3.11 或以上版本。" >&2
  exit 1
fi

# 源码目录（src 布局）可直接以 PYTHONPATH=src 运行，不强制安装
export PYTHONPATH="$PWD/src${PYTHONPATH:+:$PYTHONPATH}"
if ! "$PY" -c "import office_autopilot, fastapi, docx, pptx, openpyxl, pypdf" >/dev/null 2>&1; then
  echo "[提示] 缺少运行依赖，正在尝试自动安装（pip install -e .）..."
  if ! "$PY" -m pip install -e .; then
    echo "[错误] 自动安装依赖失败。请手动执行：$PY -m pip install -e ." >&2
    exit 1
  fi
fi

echo "正在启动 OfficeAutoPilot（办公自动驾驶）纯离线本地服务..."
exec "$PY" -m office_autopilot.cli.main serve --host 127.0.0.1 --port 8765 "$@"
