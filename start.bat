@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY=python"
if exist ".venv\Scripts\python.exe" set "PY=.venv\Scripts\python.exe"

%PY% -c "import flask, docx, pptx, openpyxl, docxtpl, lxml" 2>nul
if errorlevel 1 (
  echo [OfficeAutoPilot] 首次运行：正在安装依赖（仅需一次）...
  %PY% -m pip install -r requirements.txt
)

if "%OAP_PORT%"=="" set "OAP_PORT=8765"
echo [OfficeAutoPilot] 启动本地工作台：http://127.0.0.1:%OAP_PORT%/
%PY% server.py --port %OAP_PORT% %*
pause
