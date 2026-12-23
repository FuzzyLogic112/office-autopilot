# OfficeAutoPilot v2.0.0 发布说明（打包与 GitHub Actions）

本目录包含 OfficeAutoPilot v2.0.0 的打包配置与发布流水线**模板**。

## 文件

| 文件 | 说明 |
| --- | --- |
| `office-autopilot.spec` | PyInstaller 单文件可执行配置（入口 `packaging/launcher.py`，包含 `src/office_autopilot/resources/`、`docxcompose` 模板、`pdfminer`/`reportlab` 数据与隐藏导入） |
| `launcher.py` | PyInstaller 入口，转交 `office_autopilot.launcher`（CLI 透传 + 桌面/无头自检） |
| `github-workflows/release.yml` | **v2.0.0 统一发布流水线模板**（pytest → Windows / macOS arm64 / Linux 构建 + 内置 LibreOffice 26.2.7 + wqy-zenhei.ttc + 冒烟） |
| `_docx_parts_placeholder.txt` | 让 python-docx / python-pptx 内置模板路径在冻结包内可解析的占位文件 |

## 本地构建（可选）

```bash
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller packaging/office-autopilot.spec --noconfirm --clean
# 产物：dist/OfficeAutoPilot（Windows 为 dist/OfficeAutoPilot.exe）
# 自检：
./dist/OfficeAutoPilot --headless-check --port 8781 --check-file check.json
./dist/OfficeAutoPilot doctor --json
```

便携版 LibreOffice 不进入可执行文件：由工作流解压到 `dist/vendor/libreoffice`（macOS 为 `dist/vendor/LibreOffice.app`），程序会自动在可执行文件旁找到它。

## 更新 GitHub Actions 流程（重要）

当前仓库的 `.github/workflows/release.yml` **仍是 v1.1.2 的旧布局**（引用已移除的 `cli.py` / `server.py`，且缺少 pytest 任务）。
由于 GitHub App token 缺少 `workflows` 权限，v2.0.0 的 `main` 分支推送不包含 `.github/workflows/release.yml` 的改动。

发布 v2.0.0 前请按以下步骤操作：

1. 在 GitHub 网页打开 `FuzzyLogic112/office-autopilot` → `.github/workflows/release.yml` → 编辑；
2. 用本目录 `github-workflows/release.yml` 的完整内容替换并提交到 `main`；
3. 确认 `main` 的 Actions 已能通过 `pytest` 任务（本地测试：158 项）；
4. 创建并推送标签 `v2.0.0`（GitHub 网页 Releases → Draft a new release → tag `v2.0.0`），流水线将：
   - 运行全量 `pytest`；
   - Windows / macOS arm64 / Linux 三端构建单文件可执行，并内置便携 LibreOffice 26.2.7 与 `wqy-zenhei.ttc`；
   - 冒烟校验：`doctor --json`（断言 `version=2.0.0`、`libreoffice_bundled=true`、`cjk_font_bundled=true`、`pdf_toolbox=true`）与真实 `docs convert --to pdf --json`（提取中文文本忽略空白校验）；
   - 生成 `SHA256SUMS.txt` 并发布 GitHub Release 资产：
     - `OfficeAutoPilot-Windows-x64.zip`
     - `OfficeAutoPilot-macOS-arm64.zip` / `.dmg`
     - `OfficeAutoPilot-Linux-x64.tar.gz`
5. `v1.1.2` 标签与 Release 保持原样不动。
