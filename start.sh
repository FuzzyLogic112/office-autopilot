#!/usr/bin/env bash
# OfficeAutoPilot 一键启动脚本（macOS / Linux）
set -e
cd "$(dirname "$0")"

PY="${OAP_PYTHON:-python3}"
if [ -x ".venv/bin/python" ]; then
  PY=".venv/bin/python"
fi

if ! "$PY" -c "import flask, docx, pptx, openpyxl, docxtpl, lxml" >/dev/null 2>&1; then
  echo "[OfficeAutoPilot] 首次运行：正在安装依赖（仅需一次）..."
  "$PY" -m pip install -r requirements.txt
fi

PORT="${OAP_PORT:-8765}"
echo "[OfficeAutoPilot] 启动本地工作台：http://127.0.0.1:${PORT}/"
exec "$PY" server.py --port "$PORT" "$@"
