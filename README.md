# OfficeAutoPilot（办公自动驾驶）v2.0.0

> 纯本地、零 AI、确定性的 **Word / PPT / Excel / PDF** 办公自动化工作台 —— 本地 Web + CLI 双引擎，原文件只读，所有任务写入独立沙箱并留审计日志。

OfficeAutoPilot v2.0.0 把两个自有项目合并为一个代码库：

- **架构底座**：`office-workbench`（FastAPI + Pydantic、只读任务沙箱、动作注册表、YAML 工作流配方、`run_report.json` 审计日志、异步任务队列与持久化运行历史、冰雾 Theme Studio 界面）。
- **能力并入**：`office-autopilot` v1.1.2 的 PDF 工具箱、PPT JSON 蓝图、Excel/CSV → 原生图表 PPT（含双轴组合图）、Word 提取图片、PPT 提取大纲、统一文档检查、文件夹监控自动跑、docxcompose Word 合并、三端内置便携 LibreOffice + 内置文泉驿正黑字体。

---

## 界面截图

| 工作台概览 | PDF 工具箱 |
| --- | --- |
| ![工作台概览](docs/screenshots/v2-overview.png) | ![PDF 工具箱](docs/screenshots/v2-pdf-toolbox.png) |
| **PPT 蓝图 / Word & PPT 工具** | **文件夹监控自动跑** |
| ![PPT 蓝图](docs/screenshots/v2-blueprint-tools.png) | ![文件夹监控](docs/screenshots/v2-watcher.png) |

界面零外部 CDN、零外部字体，使用原生 ES Modules（无构建步骤），6 套冰雾预设 + Theme Studio 实时调色，移动端自适应。

---

## 功能总览

### Excel 批处理
- **多表合并**：首个/全部/指定工作表，列名并集/交集对齐，追加来源文件/工作表列，数据区合并单元格自动填充，未缓存公式告警，重复列名自动消歧。
- **按列拆表**：保留原表头样式与列宽，输出「拆分汇总」+ ZIP。
- **规则清洗与校验**：去空格、按列去重（first/last）、日期/数值规范列、必填列、异常行隔离并在「校验异常行」工作表列出明细；**保留 `00123` 前导零编号**；可选 `normalize_dates` / `normalize_numbers`（千分位、¥、括号负数、百分比）、`keep_columns`、`rename_columns`。
- **双表差异对比**：按主键列对比旧表/新表，输出 4 页报告（汇总统计 / 全量对比视图 / 字段变更明细 / 仅新增与删除），币种、百分号、前导零精确判异，重复主键拒绝。
- **分组汇总统计**：sum/mean/count/min/max，总计行、千分位格式、原生柱状图；比率列均值保留 6 位精度并按 `0.00%` 显示。
- **CSV**：utf-8-sig / utf-8 / gb18030 自动回退；`csv.Sniffer` 自动识别 `,` `;` `\t` 分隔符；**引号内换行完整保留**。

### 模板批量生成
- **Excel → Word（docxtpl）**：逐行 / grouped 分组（`rows`、`summary`、`_group_`、`{%tr for %}`）、InlineImage 图片列（宽高 mm）、文件名模板、模板预检（变量匹配/缺失/空值/预览文件名）、可选联动导出 PDF（导出失败不重复计数、不误报 partial_success）。
- **Excel → PPT**：跨 run 样式保真 `{{var}}`、`{{img:col}}` 等比适配图片、`per_row_files` / `per_row_slides`（克隆单页）/ `dashboard_refresh`（标量/KPI 表/表格扩行绑定/原生图表 `replace_data`/matplotlib 300DPI 占位图图表）、联动 PDF / 逐页 PNG / 纵向长图。

### Word & PPT 批量工具
- **Word 表格反向汇总**：kv 登记表（左键右值/下值）与 row_table 明细表 → Excel 台账 + 「缺漏汇总」质检页。
- **跨文档查找替换**：正文、表格、页眉页脚、超链接、PPT 组合形状/备注，跨 run 保留原样式，正则/忽略大小写/干跑命中片段。
- **合并**：Word 使用 **docxcompose**（保留后续文档图片/编号/样式，失败回退基础合并并告警）；PPT 合并逐页安全重映射关系，**跨包不支持的图表/SmartArt/OLE/音视频会被跳过并写入 warnings，绝不留下悬空 rId**（产物不会损坏）。
- **离线格式转换与长图**：基于 LibreOffice 转 PDF / 现代 OOXML；基于 pypdfium2 导出逐页 PNG / 纵向长图；PDF→PDF 直接复制并提示无需转换。
- **PPT JSON 蓝图生成**（新）：6 种版式（cover / section / kpi / bullets / table / closing）× 3 套主题（slate / warm / mono），带示例蓝图一键填入。
- **Excel/CSV → 5 页原生可编辑图表 PPT**（新）：自动列推断、sum/avg/count 聚合、4 种图表类型、3 套主题；系列量级相差超过 10 倍时自动使用右侧次坐标轴（高对比配色双轴组合图）。
- **Word 提取内嵌图片**（新）：提取 `/word/media/` 图片打包 ZIP + `manifest.json`。
- **PPT 提取大纲**（新）：标题/正文/表格/备注 → Excel 大纲（幻灯片清单 + 表格明细）/ Markdown / 两者打包。
- **文档统一检查**（新）：docx / xlsx / pptx / csv / pdf 的结构大纲、统计、占位符清单与问题列表。

### PDF 工具箱（纯 Python，无需 LibreOffice）
合并、每页/页码范围/每 N 页拆分（多文件自动 ZIP）、中文半透明水印（**随包内置文泉驿正黑并嵌入字形**）、AES-256 加密 / 解密、逐页提取文字（txt / md）、识别表格 → 带样式 xlsx、PDF 体检（页数/元数据/加密/逐页文字量/问题清单）。

### 文件夹监控自动跑
- 规则 CRUD 与持久化（`watcher_data/watchers.json`），后台轮询 + 手动立即扫描；
- 按「路径 + SHA-256 + mtime」去重，同一文件不会重复处理；
- 成功后可归档（`archive_dir`）、失败自动隔离（`error_dir`），最近 100 条事件历史；
- 内置动作：Excel 清洗、Excel 分组汇总、Word/PPT 批量替换、PDF 加水印、Excel→图表 PPT、文档检查、**YAML 工作流配方**；一键示例预设（月度销售 → 图表 PPT、合同 PDF 加水印）。

### 工作流配方（YAML / JSON）
- Schema 驱动的 25 个白名单动作注册表同时驱动 Web 表单、API、CLI、派发器与 YAML 配方；
- `${inputs.x}` / `${steps.id.primary_output|outputs}` 引用、输入默认值、`on_partial_success: stop/continue`、`fail_on_anomalies` 门禁、`optional_if_no_libreoffice`；
- 3 套内置示例配方（月度经营汇报 / 人事批量发函制证 / Word 登记表反向汇总）+ 可视化步骤编辑与 YAML 源码编辑/校验/保存/删除。

### 运行沙箱与审计日志
- 每次任务写入 `runs/<时间戳>_<id>/{inputs,outputs,tmp}`，原始上传文件只读；
- 原子写 `run_report.json`：状态、逐文件明细、警告、指标、产物路径；历史从磁盘恢复；
- 在线预览 xlsx/csv、图片灯箱、ZIP 打包下载、任务删除。

### 环境与打包
- **内置中文字体**：`wqy-zenhei.ttc`（文泉驿正黑，GPLv2 + 字体嵌入例外 / M+ FONTS License），用于 matplotlib 图表中文、PDF 水印与 LibreOffice 转换；
- **内置便携 LibreOffice**：安装包在 `vendor/libreoffice`（macOS 为 `vendor/LibreOffice.app`）携带官方 26.2.7，自动探测；macOS 转换时写入字体替换表（`registrymodifications.xcu` + fontconfig），把微软雅黑/宋体等替换为内置文泉驿正黑；
- 无 LibreOffice 时优雅降级：PDF→PNG / PDF→PDF / PDF 工具箱 / Excel / Word / PPT 核心功能全部可用，仅 Office→PDF 禁用并提示。

---

## 快速开始

### 方式一：源码运行（Python ≥ 3.11）

```bash
# 1) 安装依赖并安装本包
python -m pip install -r requirements.txt
python -m pip install -e .

# 2) 启动本地 Web 工作台（默认 http://127.0.0.1:8765）
./start.sh            # macOS / Linux（会自动检查依赖并在缺失时尝试 pip install -e .）
start.bat             # Windows

# 或直接：officeautopilot serve --port 8765
```

### 方式二：安装包（Release）

从 GitHub Release 下载对应平台压缩包，解压后双击 `OfficeAutoPilot`（Windows 为 `OfficeAutoPilot.exe`）：自动选择空闲端口、启动本地服务并打开浏览器；已内置 Python 运行时、Web 界面、中文字体与便携 LibreOffice，无需安装任何环境。详见 `QUICKSTART-zh-CN.txt`。

### CLI 示例

```bash
officeautopilot doctor --json                              # 环境自检
officeautopilot excel clean 名单.xlsx --normalize-dates --normalize-numbers
officeautopilot template render-word 模板.docx 数据.xlsx --mode grouped --group-column 部门
officeautopilot docs convert a.docx b.pdf --to pdf
officeautopilot docs merge-word a.docx b.docx
officeautopilot pdf watermark 合同.pdf --text "内部资料 · 仅供内部使用"
officeautopilot pdf merge a.pdf b.pdf --json
officeautopilot ppt blueprint 演示蓝图.json --theme slate
officeautopilot ppt chart-from-excel 月度销售数据.xlsx --aggregate sum --theme slate
officeautopilot ppt extract-outline 汇报.pptx --format both
officeautopilot docs inspect 录用通知书模板.docx --json
officeautopilot pipeline list
officeautopilot pipeline run 配方.yaml --input files=数据.xlsx
officeautopilot watch preset && officeautopilot watch scan --json
```

所有任务类命令支持 `--json` 输出 `RunReport` JSON，退出码：`0` 成功 / `1` 业务失败 / `2` 参数错误（Click 默认）。

---

## v2.0.0 合并与修复清单

### 合并底座
- `src/office_autopilot/` 包（FastAPI + Pydantic + `RunSandbox` + `ACTION_REGISTRY` + `pipeline_engine` + `web/`）。
- 资源随包分发：`src/office_autopilot/resources/{static,recipes,fonts,sample_data}`，`pyproject.toml` 声明 `package-data`，`runtime.py` 使用 `importlib.resources` 定位（非 editable `pip install` 后 Web UI、内置配方、字体与示例数据全部可用）。
- 原样收录的 `officekit`（MIT）迁入 `src/office_autopilot/_vendor/officekit/` 并保留许可证。

### 修复的 office-workbench 缺陷（均有回归测试 `tests/test_v2_regressions.py`）
| 编号 | 级别 | 问题 | 修复 |
| --- | --- | --- | --- |
| #1 | 高 | PPT 合并含原生图表时留下悬空 rId，产物损坏却报 success | 移植安全关系处理：跨包跳过 SmartArt/图表/OLE/音视频并写入 `PPT_MERGE_SKIPPED` 警告；未知 rId 一律剥离，不产生损坏文件 |
| #2 | 高 | 非 editable `pip install` 丢失 `static/` 与内置配方 | `package-data` + 资源进包 + `importlib.resources` 加载；回归测试真实执行 `pip wheel --no-deps .`、检查内容并安装到隔离目录启动 TestClient 验证 `/` 200 与 3 套配方 |
| #3 | 中 | CSV 吞掉引号内换行、不识别非逗号分隔符 | `io.StringIO(newline="")` + `csv.reader` + `csv.Sniffer(delimiters=",;\t")` + utf-8-sig/utf-8/gb18030 回退 |
| #4 | 中 | Word `export_pdf` 失败把同一行同时计为 success 与 failed | PDF 导出独立 try/except，失败只追加 `EXPORT_FAILED` 警告，行状态保持 success |
| #5 | 中 | Word 合并只搬图片/超链接关系，图表/脚注/批注丢失 | 改用 `docxcompose.Composer`（PyInstaller 收集其模板数据），不可用时回退基础合并并写 `DOCXCOMPOSE_FALLBACK` 警告 |
| #6 | 中 | 合并表头单元格不向前填充产生 `未命名列_2` | 表头行合并单元格前向填充 + `MERGED_HEADER` 警告 |
| #7 | 中 | 仅 Windows Full-Portable 内置 LibreOffice；全平台无内置 CJK 字体 | 三端 release workflow 统一内置 LibreOffice 26.2.7 + `wqy-zenhei.ttc`；`converter.py` 增加 LO 运行环境（LD_LIBRARY_PATH / AppImage / SAL_FONTPATH）与 macOS 字体替换 xcu/fontconfig；matplotlib 自动注册内置字体 |
| 低 | — | PDF→PDF 无 LibreOffice 时报「缺少 LibreOffice」 | PDF→PDF 直接复制并写 `PDF_PASSTHROUGH` 警告 |
| 低 | — | `excel.clean` 把 `00123` 变成 123、缺少 normalize 选项 | 保留前导零编号；新增 `normalize_dates` / `normalize_numbers` / `keep_columns` / `rename_columns` |
| 低 | — | `api_run_sample` 先建沙箱再 400 | 先校验 recipe_id，不留空运行目录 |
| 低 | — | 本地 FastAPI 无 Origin/Host 校验 | 中间件校验 Host / Origin / Sec-Fetch-Site，拒绝跨站表单提交与 DNS rebinding（测试客户端及 --host 局域网绑定白名单） |
| 低 | — | 新克隆直接 `./start.sh` 失败 | 脚本自动设置 `PYTHONPATH=src`，缺依赖时尝试 `pip install -e .` 并给出明确提示 |

### 从 office-autopilot 并入的能力
- PDF 工具箱 8 个动作 + 8 个 Web 子页签 + CLI `pdf merge/split/watermark/encrypt/decrypt/extract-text/extract-tables/inspect`；
- `ppt.blueprint`、`ppt.chart_from_excel`（含 v1.1.2 高对比双轴组合图修复）、`ppt.extract_outline`、`docs.extract_images`、`docs.inspect`；
- `WatchManager`（`app.state.watch_manager` + FastAPI `/api/watch/*` + Web「文件夹监控」页 + CLI `watch list/add/remove/scan/run/preset/history`）；
- 字体 `wqy-zenhei.ttc`（`assets/fonts/` 与包内 `resources/fonts/` 双份保留）与 `THIRD_PARTY_NOTICES.md` 归属声明。

---

## 打包与发布

- PyInstaller spec：`packaging/office-autopilot.spec`（入口 `packaging/launcher.py` → `office_autopilot.launcher`，包含 `resources/`、`docxcompose` 模板、`pdfminer`/`reportlab` 数据与全部隐藏导入；入口支持 CLI 透传与图形/无头桌面模式）。
- 发布流水线模板：`packaging/github-workflows/release.yml`（pytest → Windows/macOS arm64/Linux 三端构建，内置 LibreOffice 26.2.7 + `wqy-zenhei.ttc` + 冒烟断言内置字体/LibreOffice + 真实 `docs convert --to pdf` 中文提取校验）。
- **重要**：`.github/workflows/release.yml` 目前仍是 v1.1.2 的旧布局（引用已移除的 `cli.py`）。由于 GitHub App token 缺少 `workflows` 权限，本次 v2.0.0 只推送 `main` 分支，**尚未推送 `v2.0.0` 标签**；请先通过 GitHub 网页用 `packaging/github-workflows/release.yml` 更新 `.github/workflows/release.yml`，再打 `v2.0.0` 标签触发发布。

---

## 测试与验证

```bash
# 单元测试（158 项：原 office-workbench 71 项 + 移植/新增 87 项，含真实 wheel 打包与非 editable 安装验证）
python -m pytest -q

# Playwright E2E（遍历 8 个视图 + 9 个 Word&PPT 子页签 + 8 个 PDF 子页签 + 真实蓝图/监控/示例流水线流程）
PYTHONPATH=src python -m office_autopilot.cli.main serve --port 8781 --no-browser &
python scripts/verify_playwright.py --base-url http://127.0.0.1:8781
```

E2E 结果：`console_errors=0 page_errors=0 failed_requests=0 external_urls=0`。

---

## 已知限制（如实说明）

1. **仅本机使用**：默认只监听 `127.0.0.1`，没有登录/鉴权；如绑定到局域网地址（CLI 会提示），请仅在可信内网使用。
2. **Office→PDF / 旧格式转换需要 LibreOffice**：Release 安装包内置便携版；源码运行时需系统安装 LibreOffice 或设置 `OFFICEAUTOPILOT_SOFFICE_PATH`。无 LibreOffice 时其余全部功能（含 PDF 工具箱）可用。
3. **PPT 合并会跳过跨演示文稿的 SmartArt、原生图表、OLE、音视频**：这些元素无法跨包安全复制，会被跳过并在报告 warnings 中逐项列出（不会产生损坏文件）；母版/主题沿用第一份演示文稿。
4. **Word 合并**：页眉/页脚与页面设置以第一份文档为准；复杂主题/编号样式可能被合并或简化。
5. **PDF 表格识别**依赖 PDF 内的线条或对齐结构；扫描件/图片型 PDF 不做 OCR，提取不到文字时会给出 warning。
6. **PDF 水印字体**：优先使用内置文泉驿正黑（嵌入字形）；若被手动移除则回退系统 CJK 字体或 reportlab CID 字体（不嵌入字形）。
7. **Word 模板 grouped 汇总**：`summary` 自动统计数值列；首列为「总计/合计/total」的预置汇总行会被排除以免重复计数。
8. **Excel 公式**：离线读取 `data_only=True`，未缓存计算结果的公式单元格为空，会在报告里提示 `UNCACHED_FORMULA`，请先用 Excel/LibreOffice 重算保存。
9. **excel.clean 的日期/数字规范化**：只处理文本型单元格（跳过公式）；纯数字串仅 8 位 `YYYYMMDD` 会被识别为日期，避免把 `00123` 之类的编号误转成日期。
10. **文件夹监控**：`watch_dir` / `output_dir` 等需填写本机绝对路径；后台轮询间隔最小 2 秒；历史最多保留 100 条。
11. **打包产物**：Windows/macOS 安装包未做代码签名，首次运行可能触发 SmartScreen / Gatekeeper 提示；便携 LibreOffice 体积较大（压缩包约 200–400 MB）。
12. **模板批量生成**：仅支持 `.docx` / `.pptx` 模板（`.xlsx` 模板填充未并入 v2.0.0）；非 Jinja 语法的 `{{...}}` 占位符会保留原样并告警。
13. **离线零 AI**：不调用任何 AI / LLM API，不加载外部 CDN，不上传任何文件。
14. **UI 自动化**：Playwright E2E 脚本不进 CI（需要额外下载 Chromium），作为发布前本地/手动验证。

---

## 目录结构

```
src/office_autopilot/
  __init__.py          # 版本 2.0.0
  config.py runtime.py # 配置、资源定位（importlib.resources / PyInstaller）、便携 LibreOffice 与字体探测
  launcher.py          # 桌面启动器（Tk 控制卡 / --headless-check / CLI 透传）
  cli/main.py          # Click CLI（officeautopilot / oap）
  samples.py           # 中文演示样例生成器 + 示例蓝图
  core/                # 动作注册表、沙箱、Excel/Word/PPT/PDF/蓝图/图表/检查/监控/流水线引擎
  models/              # Pydantic 参数与 RunReport 模型
  web/                 # FastAPI 应用、任务队列、各 API 路由
  resources/           # static/（前端）、recipes/（内置配方）、fonts/、sample_data/
  _vendor/officekit/   # 原样收录的 officekit（MIT）
tests/                 # pytest 158 项
scripts/               # verify_playwright.py、ci_smoke_check.py
packaging/             # PyInstaller spec / launcher / github-workflows/release.yml 模板
assets/fonts/          # wqy-zenhei.ttc 与许可原文
docs/screenshots/      # v2.0.0 界面截图
```

## 许可与第三方声明

本项目代码采用 MIT License（见 `LICENSE`）。第三方库、原样收录的 `officekit`、内置字体 `wqy-zenhei`（GPLv2 + 字体嵌入例外 / M+ FONTS License）与便携 LibreOffice（MPL-2.0）的归属与许可详见 `THIRD_PARTY_NOTICES.md`。
