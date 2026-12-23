@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo [错误] 未检测到 Python，请先安装 Python 3.11 或以上版本。
  pause
  exit /b 1
)
set "PYTHONPATH=%CD%\src;%PYTHONPATH%"
python -c "import office_autopilot, fastapi, docx, pptx, openpyxl, pypdf" >nul 2>nul
if errorlevel 1 (
  echo [提示] 缺少运行依赖，正在尝试自动安装（pip install -e .）...
  python -m pip install -e .
  if errorlevel 1 (
    echo [错误] 自动安装依赖失败。请手动执行：python -m pip install -e .
    pause
    exit /b 1
  )
)
echo 正在启动 OfficeAutoPilot（办公自动驾驶）纯离线本地服务...
python -m office_autopilot.cli.main serve --host 127.0.0.1 --port 8765 %*
pause
