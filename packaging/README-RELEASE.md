# OfficeAutoPilot 发布与多端打包指南

本目录包含 OfficeAutoPilot 的跨平台打包配置：

| 文件 | 用途 |
|---|---|
| `packaging/launcher.py` | 独立可执行文件入口：不带参数启动本地 Web 工作台（自动找空闲端口 + 打开浏览器）；带 CLI 子命令（`doctor` / `inspect` / `batch-fill` / `excel` / `word` / `ppt` / `pdf` / `watch` / `workflow` / `make-samples` / `convert-pdf` / `serve`）时直接透传给 `cli.py`。 |
| `packaging/office-autopilot.spec` | PyInstaller 跨平台单文件打包配置（Windows `.exe` / macOS 可执行 / Linux 可执行），自动打入 `web/`、`sample_data/`、`recipes/`、`officekit/`、`assets/fonts/`（内置中文字体 wqy-zenhei.ttc）、`LICENSE`、`THIRD_PARTY_NOTICES.md`、`README.md`、`使用说明-打开即用.txt`。 |
| `packaging/github-workflows/release.yml` | GitHub Actions 三端构建 + 下载并内置便携版 LibreOffice + 冒烟测试（doctor / 内置字体 / 真实 convert-pdf）+ 自动发布 Release 的工作流模板。 |
| `scripts/ci_smoke_check.py` | CI 冒烟断言脚本：校验 `doctor --json` 报告「内置字体 + 内置 LibreOffice」均命中，并校验真实 `convert-pdf` 输出可提取中文。 |

> **安装包体积说明（v1.1.1 起）**：完整安装包内置官方便携版 LibreOffice（约 700 MB 解压后）与中文字体，压缩后每端约 **300–450 MB**，三端合计约 1–1.3 GB，**远低于 GitHub 单文件 2 GiB 限制**。便携版 LibreOffice 只随 Release 资产分发，`.gitignore` 已忽略 `vendor/`，不会提交到 git 仓库。

> **为什么工作流放在 `packaging/github-workflows/` 而不是 `.github/workflows/`？**
> 当前用于推送的 GitHub App token 没有 `workflows` 权限，直接推送 `.github/workflows/*.yml` 会被 GitHub 拒绝（403）。
> 因此 `main` 分支保持不含工作流文件；请按下面 30 秒步骤在**网页端**提交该文件，即可启用自动打包。

---

## 一、30 秒启用三端自动构建（Windows `.exe` / macOS `.dmg`+`.zip` / Linux `.tar.gz`）

1. 打开仓库：<https://github.com/FuzzyLogic112/office-autopilot>
2. 点 **Add file → Create new file**（添加文件 → 创建新文件）
3. 文件名填写（注意包含斜杠，GitHub 会自动创建目录）：

   ```text
   .github/workflows/release.yml
   ```

4. 打开本仓库中的 `packaging/github-workflows/release.yml`，**全选复制**全部内容，粘贴到网页编辑框，点右上角 **Commit changes… → Commit changes** 提交到 `main`。
5. 打开仓库顶部的 **Actions** 页签 → 左侧点 **Release** → 点 **Run workflow** 按钮：
   - 分支选 `main`
   - `发布标签` 填 `v1.0.0`
   - 点绿色 **Run workflow**

等待约 5–10 分钟，工作流会：

- 在 `windows-latest` 构建 `OfficeAutoPilot.exe`，打包为 **`OfficeAutoPilot-Windows-x64.zip`**（含 `OfficeAutoPilot.exe`、`README.md`、`LICENSE`、`THIRD_PARTY_NOTICES.md`）
- 在 `macos-latest`（Apple Silicon arm64）构建并用 `hdiutil` 生成 **`OfficeAutoPilot-macOS-arm64.zip`** 与 **`OfficeAutoPilot-macOS-arm64.dmg`**
- 在 `ubuntu-latest` 构建 **`OfficeAutoPilot-Linux-x64.tar.gz`**（含 `OfficeAutoPilot`、便捷软链 `office-autopilot`、说明与许可证）
- 每个平台打包前都会先运行编译出的可执行文件做冒烟测试：
  `OfficeAutoPilot doctor --json`，要求**退出码 0** 且 `ok=true`、`all_required_ok=true`、`zero_ai=true`
- 生成 **`SHA256SUMS.txt`**，并通过 `softprops/action-gh-release@v2` 把所有产物发布到 **`v1.0.0`** Release（已存在的 Release 会自动追加/更新附件）

完成后打开 <https://github.com/FuzzyLogic112/office-autopilot/releases/tag/v1.0.0> 即可下载三端安装包。

> 之后每次发版：本地 `git tag -a v1.0.1 -m "OfficeAutoPilot v1.0.1" && git push origin v1.0.1`，推送 `v*` 标签会自动触发同样的三端构建与发布，无需再手动 Run workflow。

---

## 二、本地构建（开发机）

在项目根目录执行（Windows / macOS / Linux 相同）：

```bash
python -m pip install -r requirements.txt
python -m pip install pyinstaller
python -m PyInstaller packaging/office-autopilot.spec --noconfirm --clean
```

产物位于 `dist/`：

- Windows：`dist\OfficeAutoPilot.exe`
- macOS / Linux：`dist/OfficeAutoPilot`

### 本地冒烟测试

```bash
# CLI 透传：环境自检
./dist/OfficeAutoPilot doctor --json          # Windows: dist\OfficeAutoPilot.exe doctor --json

# 生成示例文件到临时目录
./dist/OfficeAutoPilot make-samples --out /tmp/oap-samples --json

# 桌面模式（不打开浏览器，指定端口）
./dist/OfficeAutoPilot --no-browser --port 8793 &
curl -s -o /dev/null -w "%{http_code}\n" http://127.0.0.1:8793/        # 期望 200
curl -s http://127.0.0.1:8793/api/doctor | python -m json.tool | head  # 期望合法 JSON
kill -INT %1                                                            # 干净退出
```

### Linux x64 发行包（本仓库已构建并附在 v1.0.0 / v1.1.0 / v1.1.1 / v1.1.2 Release）

v1.1.1 起发行包是「真零安装」完整包：除可执行文件外，还包含 `vendor/libreoffice/`（官方便携版 LibreOffice，含 `vendor/libreoffice/lib/` 随包共享库）、`assets/fonts/`、`使用说明-打开即用.txt` 与许可证文档。

```bash
# 1) 准备好 vendor/libreoffice/（从官方 deb 包解压，详见 release.yml 的 Linux 步骤）与 assets/fonts/
# 2) 构建可执行文件
python -m PyInstaller packaging/office-autopilot.spec --noconfirm --clean
# 3) 冒烟测试：frozen 可执行文件必须命中内置字体与内置 LibreOffice，并真实转出 PDF
ln -sfn "$(pwd)/vendor" dist/vendor
./dist/OfficeAutoPilot doctor --json > doctor.json
python scripts/ci_smoke_check.py doctor doctor.json
./dist/OfficeAutoPilot convert-pdf -i "sample_data/录用通知书模板.docx" -o /tmp/oap_pdf --json > convert.json
python scripts/ci_smoke_check.py convert convert.json "/tmp/oap_pdf/录用通知书模板.pdf" "录用通知书"
# 4) 打包
mkdir -p stage/OfficeAutoPilot-Linux-x64 dist-release
cp dist/OfficeAutoPilot stage/OfficeAutoPilot-Linux-x64/
ln -sf OfficeAutoPilot stage/OfficeAutoPilot-Linux-x64/office-autopilot
cp -R vendor assets stage/OfficeAutoPilot-Linux-x64/
cp README.md LICENSE THIRD_PARTY_NOTICES.md "使用说明-打开即用.txt" stage/OfficeAutoPilot-Linux-x64/
tar -C stage -czf dist-release/OfficeAutoPilot-Linux-x64.tar.gz OfficeAutoPilot-Linux-x64
(cd dist-release && sha256sum OfficeAutoPilot-Linux-x64.tar.gz > SHA256SUMS.txt)
```

---

## 三、使用说明与常见提示

- 解压后直接运行可执行文件即可：默认在 `127.0.0.1` 上从 `8765` 起寻找空闲端口并自动打开浏览器；`--no-browser` 不打开浏览器，`--port N` 指定端口，`--data-dir DIR` 指定数据目录。
- 可执行文件 100% 本地运行、零 AI、零外部 CDN；用户数据（上传/输出/配方/日志）默认保存在系统用户数据目录：
  - Windows：`%LOCALAPPDATA%\OfficeAutoPilot\data`
  - macOS：`~/Library/Application Support/OfficeAutoPilot/data`
  - Linux：`~/.local/share/office-autopilot/data`
- 命令行子命令与源码版一致：`OfficeAutoPilot doctor --json`、`OfficeAutoPilot inspect 文件.docx`、`OfficeAutoPilot batch-fill ...` 等，所有子命令支持 `--json`。
- **macOS 首次打开提示「无法验证开发者」**：右键 → 打开；若提示安全阻止，在安装包文件夹的终端里执行 `xattr -dr com.apple.quarantine .`（这会同时解除 `OfficeAutoPilot` 与 `vendor/LibreOffice.app` 的隔离属性；产物未做 Apple 公证）。
- **Windows SmartScreen 提示**：点「更多信息 → 仍要运行」（产物未做代码签名）。
- **Linux**：`tar -xzf OfficeAutoPilot-Linux-x64.tar.gz && cd OfficeAutoPilot-Linux-x64 && ./OfficeAutoPilot`（如无可执行权限：`chmod +x OfficeAutoPilot`）。
- **PDF 转换已内置**：完整安装包内置便携版 LibreOffice（`vendor/`），开箱即用；源码运行或精简版才需要本机安装 LibreOffice。
