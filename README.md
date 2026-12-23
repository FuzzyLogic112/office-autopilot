# OfficeAutoPilot（办公自动驾驶）

**100% 本地运行、零 AI、离线可用的 Office 自动化套件** —— 支持 Word `.docx`、Excel `.xlsx`、PowerPoint `.pptx`，以及 **PDF 工具箱**、**Excel → 原生可编辑图表 PPT** 与 **监控文件夹自动跑**。

> 用 Excel / CSV 数据批量生成 Word、PPT、Excel 文档；同时覆盖日常的合并、拆分、清洗、替换、提取、汇总、PDF 处理（合并 / 拆分抽页 / 中文水印 / AES-256 加密解密 / 提取文字与表格）、Excel 直出带可编辑图表的 PPT，以及监控文件夹自动处理流水线。
> 所有规则都是**确定性**的：不调用任何 AI / LLM 接口，不上传任何文件，不加载任何外部 CDN，断网也能用。

> 👉 **不想碰命令行？** 下载 Release 安装包，按 [`使用说明-打开即用.txt`](使用说明-打开即用.txt) 走「小白 3 步」即可——**无需安装 Python / Office / LibreOffice / 字体**，双击打开就能用。

<p align="center">
  <img src="docs/screenshots/editorial-light.png" width="100%" alt="OfficeAutoPilot 本地 Web 工作台 · 社论编辑风（浅色）总览">
  <br><sub>▲ 本地 Web 工作台「01 总览 / 快速上手」——社论编辑风 · 浅色（默认风格）</sub>
</p>

- 本地 Web 工作台（8 个页签，拖拽上传，一键示例）
- 统一命令行 CLI（全部子命令支持 `--json` 与规范退出码 `0/1/2`）
- 纯 Python 引擎（`engine/`），可直接作为库调用
- 基于开源项目 [`dream-zjk/officekit`](https://github.com/dream-zjk/officekit)（MIT）二次开发，许可证与依赖声明见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)

**v1.1.2 修复与打磨**

- 📦 **打包补全 `docxcompose` 模板**：PyInstaller spec 增加 `collect_data_files("docxcompose")`，冻结版 `word merge` 不再因缺少 `templates/*.xml` 回退基础合并（补回「合并后提取图片 = 2 张」）。
- 📊 **百分比 / 比率列汇总精度**：`excel summary` 的 `avg` 识别百分比格式（如 `0.0%`）与 0–1 小数比率列，保留 6 位小数精度并以 `0.00%` 显示（毛利率平均 = 20.56% / 18.10% / 22.00% / 20.09%，不再显示 `0.21`）；「指标说明」工作表 B 列收窄为 45 并自动换行 + 按页宽缩放，导出 PDF 不再横向拆页。
- 📈 **图表配色与双轴**：`ppt from-excel` 图表系列改用高对比度辅色（第二个系列不再是近似深绿）；多系列数值量级相差超过 10 倍时，小量级系列自动切换为右侧次坐标轴折线（原生可编辑组合图，如销售额柱 + 订单数折线）。
- 🍎 **CI 与 macOS 中文渲染**：Windows 便携版 LibreOffice 改用 `curl.exe --retry 5` 下载避免大文件 EOF/卡死；macOS 把内置文泉驿正黑放入 `LibreOffice.app/Contents/Resources/fonts/truetype/`，`convert-to-pdf` 在 macOS 上通过临时字体替换表 / fontconfig 把微软雅黑等常见中文字体映射到内置字体，修复粗体标题提取为「录 录 录 录 录」的问题。

**v1.1.1 新增（真正零安装）**

- 🔤 **内置开源中文字体（文泉驿正黑 `assets/fonts/wqy-zenhei.ttc`）**：随仓库与可执行文件一起分发，PDF 中文水印在裸 Windows / macOS / Linux 上也能稳定渲染并嵌入字形，不依赖任何系统字体；PyInstaller 打包时进入 `_MEIPASS/assets/fonts/`。
- 📦 **内置便携版 LibreOffice（`vendor/libreoffice/`）**：Release 安装包里直接带有官方便携版 LibreOffice（三端 CI 流水线自动下载并装入），Word / Excel / PPT → PDF 转换同样开箱即用、无需用户安装；`doctor` 会明确区分 `bundled`（内置便携版）/ `system` / `missing`。
- 🧑‍🏫 **小白友好总览**：首页新增绿色「开箱即用 · 无需安装 Python / Office，所有运行环境已内置」状态横幅；原始依赖清单折叠进「技术细节 · 内置组件与环境自检（普通用户无需查看）」，并新增 [`使用说明-打开即用.txt`](使用说明-打开即用.txt)。
- 🪟 **更友好的启动提示**：`launcher.py` 出错时用通俗中文提示并等待回车（Windows 双击窗口不会一闪而过；高级用户可设 `OAP_DEBUG=1` 查看堆栈）。

**v1.1.0 新增（零 AI 三件套）**

- 🧰 **PDF 工具箱（`engine/pdf_tools.py`）**：合并、拆分抽页、中文对角半透明水印、AES-256 加密 / 解密、逐页文字与表格提取、PDF 检查（页数 / 元数据 / 逐页文字长度）——**不需要 LibreOffice**。
- 📈 **Excel → 图表 PPT（`engine/chart_ppt.py`）**：`.xlsx` / `.csv` 直出 5 页演示文稿，第 3 页是 **PowerPoint 原生可编辑图表**（柱状 / 条形 / 折线 / 饼图，非静态图片）。
- 📁 **监控文件夹自动跑（`engine/watcher.py`）**：纯 Python 线程轮询 + SHA-256 内容指纹去重 + 归档 / 错误隔离 + 最近 100 条处理记录，支持清洗 / 汇总 / 替换 / 水印 / 图表 PPT / 工作流六类动作。

---

## 界面预览 · 三风格 × 浅 / 深实时换肤

同一套本地工作台内置 **三套设计系统 × 浅 / 深主题 = 6 种组合**，通过顶栏分段器实时切换并持久化到 `localStorage`；零外部字体 / CDN / 脚本，断网照常渲染。

<table>
  <tr>
    <td align="center" width="33%"><img src="docs/screenshots/editorial-light.png" width="100%" alt="社论编辑风 · 浅色总览"><br><sub>🏛️ <b>社论编辑风 · 浅色总览</b></sub></td>
    <td align="center" width="33%"><img src="docs/screenshots/hardware-light.png" width="100%" alt="工程手册风 × Apple.com · 浅色总览"><br><sub>📓 <b>工程手册风 × Apple.com · 浅色总览</b></sub></td>
    <td align="center" width="33%"><img src="docs/screenshots/aurora-dark.png" width="100%" alt="极光暗黑风 · 深色总览"><br><sub>🌌 <b>极光暗黑风 · 深色总览</b></sub></td>
  </tr>
</table>

**功能实拍**

<table>
  <tr>
    <td align="center" width="34%" valign="top"><img src="docs/screenshots/batch-fill.png" width="100%" alt="模板批量生成 12 份 DOCX"><br><sub>📄 <b>模板批量生成</b> —— Excel 名单一次生成 12 份 DOCX</sub></td>
    <td align="center" width="34%" valign="top"><img src="docs/screenshots/ppt-blueprint.png" width="100%" alt="JSON 蓝图生成 7 页汇报 PPT"><br><sub>📊 <b>JSON 蓝图 → PPTX</b> —— 6 种版式、7 页汇报 PPT 一键生成</sub></td>
    <td align="center" width="32%" valign="top"><img src="docs/screenshots/mobile.png" width="240" alt="移动端 390×844 响应式"><br><sub>📱 <b>移动端 390×844 响应式</b> —— 无横向溢出，风格与主题照常切换</sub></td>
  </tr>
</table>

**v1.1 新功能实拍**

<table>
  <tr>
    <td align="center" width="33%" valign="top"><img src="docs/screenshots/pdf-tools.png" width="100%" alt="PDF 工具箱 · 中文文字水印"><br><sub>🧰 <b>PDF 工具箱</b> —— 中文水印、拆分抽页、加密解密、提取文字与表格（无需 LibreOffice）</sub></td>
    <td align="center" width="33%" valign="top"><img src="docs/screenshots/excel-chart-ppt.png" width="100%" alt="Excel → 带原生可编辑图表的 PPT"><br><sub>📈 <b>Excel → 图表 PPT</b> —— 5 页演示文稿，第 3 页为 PowerPoint 原生可编辑图表</sub></td>
    <td align="center" width="34%" valign="top"><img src="docs/screenshots/folder-watch.png" width="100%" alt="文件夹监控自动跑"><br><sub>📁 <b>文件夹监控</b> —— 指纹去重、一键示例扫描、自动归档与处理记录</sub></td>
  </tr>
</table>

---

## 1. 快速开始

### 下载即用（推荐给非技术用户）
打开 Releases 下载对应平台的安装包 → 解压 → 双击 `OfficeAutoPilot`（Windows 为 `.exe`）。详细 3 步见 [`使用说明-打开即用.txt`](使用说明-打开即用.txt)。安装包已内置 Python 运行时、依赖库、中文字体与便携版 LibreOffice，无需安装任何东西。

### 环境要求
- Python **3.9+**（在 3.12 上完成全部测试）
- 依赖见 `requirements.txt`：`python-docx`、`openpyxl`、`python-pptx`、`Jinja2`、`docxtpl`、`docxcompose`、`lxml`、`Flask`、`Pillow`、`pypdf`、`reportlab`、`pdfplumber`
- 可选：**LibreOffice**（仅「Word/Excel/PPT → PDF」转换需要；PDF 工具箱与其它全部功能都不依赖它）

### 一键启动

**macOS / Linux**

```bash
cd office-autopilot
./start.sh            # 首次运行自动 pip install -r requirements.txt，然后打开 http://127.0.0.1:8765/
```

**Windows**

```bat
cd office-autopilot
start.bat
```

**手动启动**

```bash
pip install -r requirements.txt
python server.py                      # 默认 http://127.0.0.1:8765/ （仅监听本机回环地址）
python server.py --port 9000 --no-browser
# 或
python cli.py serve --port 8765
```

启动后在浏览器打开 **http://127.0.0.1:8765/**，点击首页的大按钮 **「生成并体验示例文件」**：
会生成 13 个中文业务示例文件（`员工名单.xlsx`、`录用通知书模板.docx`、`季度汇报模板.pptx`、`多部门月报_A/B.xlsx`、`演示蓝图.json`、`示例工作流.json`、`示例合同.pdf`、`月度销售数据.xlsx` 等），
同时复制到工作区的 `downloads/office-autopilot-samples/` 目录，并自动载入工作台供 8 个页签直接体验。

---

## 2. 目录结构

```
office-autopilot/
├── start.sh / start.bat         一键启动脚本（macOS/Linux、Windows）
├── server.py                    本地 Web 工作台后端（Flask，仅本机）
├── cli.py                       统一命令行入口
├── make_samples.py              示例文件生成器（= cli.py make-samples）
├── requirements.txt
├── README.md / LICENSE / THIRD_PARTY_NOTICES.md
├── 使用说明-打开即用.txt          小白 3 步使用说明（随 Release 安装包分发）
├── assets/fonts/                内置开源中文字体 wqy-zenhei.ttc（GPLv2 + 字体嵌入例外 / M+ FONTS License）与许可文本
├── docs/screenshots/            README 界面预览插图（9 张，三风格 + 功能实拍 + v1.1 新功能 + 移动端）
├── officekit/                   原样收录的 officekit 核心（MIT，保留其 LICENSE）
├── engine/                      纯确定性引擎（零 AI）
│   ├── util.py                  原子暂存 AtomicDir / AtomicBatch、ZIP、文件名清洗… 
│   ├── textops.py               保留 run 格式的段落替换、Word/PPT 段落遍历、占位符扫描
│   ├── inspect.py               统一检查与校验（大纲/统计/占位符/空单元格/问题，含 PDF 检查）
│   ├── batch_fill.py            Excel/CSV 驱动的模板批量生成
│   ├── excel_tools.py           合并 / 拆分 / 清洗 / 分组汇总
│   ├── word_tools.py            合并 / 批量替换 / 提取表格 / 提取图片
│   ├── ppt_tools.py             合并 / 批量替换 / 提取大纲
│   ├── blueprint.py             JSON 蓝图 → PPTX（slate / warm / mono）
│   ├── chart_ppt.py             Excel / CSV → 带原生可编辑图表的 5 页 PPT（v1.1）
│   ├── pdf_tools.py             PDF 合并 / 拆分 / 中文水印 / 加密解密 / 提取文字表格 / 检查（v1.1）
│   ├── watcher.py               监控文件夹自动跑：规则 / 指纹去重 / 归档隔离 / 后台轮询（v1.1）
│   ├── workflow.py              JSON 批处理配方引擎（失败回滚）
│   ├── convert.py               LibreOffice PDF 转换（优先内置便携版 vendor/libreoffice，其次系统安装）
│   ├── doctor.py                环境自检（含 PDF 依赖、内置水印字体与 LibreOffice bundled/system/missing 状态）
│   ├── samples.py               中文业务示例生成器
│   └── jobs.py                  本地任务日志
├── web/                         单页前端（原生 HTML/CSS/JS，无框架、无 CDN）
│   ├── index.html
│   ├── styles.css
│   └── app.js
├── sample_data/                 已生成的示例文件（可直接使用）
├── recipes/                     示例工作流配方
├── scripts/verify_playwright.py Playwright 无头浏览器端到端验证脚本
├── scripts/ci_smoke_check.py    CI 冒烟断言（内置字体 / 内置 LibreOffice / 真实 convert-pdf）
├── tests/                       pytest 测试套件（154 个测试）
└── data/                        运行时数据（上传 uploads/、输出 outputs/、日志 jobs.json、用户配方 recipes/、监控规则与历史）——可随时删除
```

---

## 3. 本地 Web 工作台

界面采用 **三合一实时换肤设计系统（3 风格 × 浅 / 深 = 6 组合）**，通过顶栏分段切换器实时换肤并持久化到 `localStorage`（`oap_style` / `oap_theme`，首帧内联脚本恢复，刷新不闪屏）：

- 🏛️ **Editorial 社论编辑风（默认）**：暖羊皮纸 `#FAF6EE` / `#FFFDF9` + 深林绿 `#1B4332` + 古铜金 `#C5A46D`，衬线大标题与 4px 微倒角；深色为夜间书房 `#12100E` / `#1B1815` + `#52B788`。
- 📓 **Hardware 工程手册风 × Apple.com**：工业纸 `#F5F5F7` + 48px CSS 坐标网格 + 16px 发丝卡 + Signal Orange `#FF4D00` 胶囊按钮（顶部镜面高光 + 按压缩放）；深色 `#000000` / `#1D1D1F` + `#FF5A1F` / `#30D158`。
- 🌌 **Aurora 极光暗黑风**：深空 `#07070D` + 纯 CSS 三重径向紫青极光网格 + 玻璃拟态卡片（`backdrop-blur(18px)`）+ 紫罗兰渐变标题与按钮光晕；浅色 `#F6F7FE` 玻璃变体。

顶栏包含当前分区面包屑、风格 / 主题滑动分段器（指示块按激活按钮实测位移弹簧滑动）、2px 滚动进度线（古铜金 / 信号橙 / 紫青渐变）；Excel / Word / PPT / PDF 子标签同样使用滑动指示器；所有按钮具备悬停上浮、`active:scale(0.97)` 按压反馈与 `cubic-bezier(0.22, 1, 0.36, 1)` 缓动，并尊重 `prefers-reduced-motion`。
适配桌面与手机（390×844 无横向溢出），**没有任何外部字体 / CDN / 脚本**。

| 页签 | 功能 |
|---|---|
| **01 总览 / 快速上手** | 开箱即用绿色状态横幅、小白友好自检（核心环境 / 中文字体 / PDF 转换）+ 可折叠的技术细节（依赖库、LibreOffice 状态）、零 AI 离线声明、**一键「生成并体验示例文件」**、八个工作区入口、最近任务日志 |
| **02 模板批量生成** | 拖拽上传模板（.docx/.pptx/.xlsx）+ 数据源（.xlsx/.csv）→ 自动识别 `{{占位符}}` → 列映射表（可手动改）→ 数据预览 → 文件名规则（如 `录用通知书_{{姓名}}.docx`）→ 一键生成 N 份并下载 ZIP；内置 Word / PPT 示例预设 |
| **03 Excel 工具** | 合并（纵向追加按表头对齐 / 一文件一工作表）、按列拆分（自动打包 ZIP）、数据清洗（去空格 / 删空行 / 按列去重 / 日期与数字规范化）、多文件分组汇总（sum/avg/count/min/max，带样式报表） |
| **04 Word 工具** | 合并（分页符可选）、批量查找替换（预览差异 / 正则 / 忽略大小写 / 保留 run 格式）、提取全部表格到多工作表 `.xlsx`、提取内嵌图片为 ZIP、文档检查（大纲 / 统计 / 占位符 / 问题） |
| **05 PPT 工具** | 合并多个演示文稿、批量替换、提取大纲（xlsx / md / 两者打包）、**JSON 蓝图 → PPTX**（cover / section / kpi / bullets / table / closing 六种版式，slate / warm / mono 三套主题）、**Excel → 图表 PPT**（自动识别工作表/类别列/数值列 → 5 页 PPT，第 3 页为可编辑原生图表，支持分组聚合 sum/avg/count） |
| **06 批处理工作流** | 编辑 / 校验 / 运行 / 另存复用 JSON 配方，内置「月底报表自动化流水线」示例；可选 LibreOffice PDF 转换；完整任务日志 |
| **07 PDF 工具** | 合并、拆分抽页（每页一个 / 自定义页码范围如 `1-3,5,8-10` / 每 N 页一组）、对角中文半透明水印、AES-256 加密 / 解密、逐页文字提取（txt / md）、表格识别导出带样式 `.xlsx`、PDF 检查（页数 / 元数据 / 逐页文字长度）——**无需 LibreOffice** |
| **08 文件夹监控** | 规则增删改 / 启停，后台轮询服务（可启停，关闭服务时优雅退出），一键示例预设，手动「立即扫描一次」，SHA-256 指纹去重，归档 / 错误隔离，最近 100 条处理记录；动作：Excel 清洗 / 分组汇总、Word 替换、PDF 水印、Excel → 图表 PPT、工作流配方 |

**上传与任务机制**：所有上传先落到本机 `data/uploads/<job_id>/`，产物写到 `data/outputs/<job_id>/<动作>/`，
通过 `/api/download/...` 直接下载。示例文件生成后会同步复制到 `downloads/office-autopilot-samples/`（`/workspace/downloads/office-autopilot-samples/`）。

### 主要 Web API（全部返回 `{"ok": true, "data": ...}` / `{"ok": false, "error": {"code", "message"}}`）

`GET /api/health` · `GET /api/doctor` · `GET /api/jobs` · `GET /api/samples` · `POST /api/samples/generate` · `POST /api/upload` ·
`POST /api/table/preview` · `POST /api/inspect` · `POST /api/batch-fill/preview` · `POST /api/batch-fill/run` ·
`POST /api/excel/merge|split|clean|summary` · `POST /api/word/merge|replace|extract-tables|extract-images` ·
`POST /api/ppt/merge|replace|extract|blueprint` · `POST /api/ppt/chart-preview` · `POST /api/ppt/chart-ppt` · `GET /api/ppt/blueprint/sample` · `GET|POST /api/workflows` · `DELETE /api/workflows/<id>` ·
`POST /api/workflow/run` · `POST /api/convert/pdf` ·
`POST /api/pdf/merge|split|watermark|encrypt|decrypt|extract-text|extract-tables|inspect` ·
`GET /api/watch` · `POST /api/watch/rules` · `PUT|PATCH /api/watch/rules/<id>` · `DELETE /api/watch/rules/<id>` · `POST /api/watch/scan|start|stop|preset` · `DELETE /api/watch/history` ·
`GET /api/download/<job_id>/<relpath>`

---

## 4. 命令行 CLI

所有子命令都支持 `--json` 结构化输出（`{"ok": true, "data": ...}` / `{"ok": false, "error": {...}}`）。
退出码：**`0` 成功，`1` 业务/校验错误，`2` 参数错误**（带 `--json` 时参数错误也会输出 JSON）。

```bash
# 环境自检 / 生成示例
python cli.py doctor
python cli.py make-samples --out sample_data

# 统一检查（大纲、统计、占位符、问题）；--strict 把警告也视为校验问题（退出码 1）
python cli.py inspect sample_data/录用通知书模板.docx --json
python cli.py inspect sample_data/多部门月报_A.xlsx

# Excel/CSV 驱动批量生成（docx / pptx / xlsx 模板通用）
python cli.py batch-fill -t sample_data/录用通知书模板.docx -d sample_data/员工名单.xlsx \
  -o out/录用通知书 --filename-pattern "录用通知书_{{姓名}}.docx"
python cli.py batch-fill -t sample_data/季度汇报模板.pptx -d sample_data/季度数据.xlsx \
  -o out/pptx --filename-pattern "{{公司}}_{{季度}}.pptx"
# 手工覆盖映射 / 仅生成前 3 份 / 未映射占位符严格报错
python cli.py batch-fill -t tpl.docx -d data.xlsx -o out --mapping '{"姓名":"负责人"}' --limit 3 --strict

# Excel 工具
python cli.py excel merge -i sample_data/多部门月报_A.xlsx sample_data/多部门月报_B.xlsx sample_data/客户回款_C.csv -o out/合并月报.xlsx
python cli.py excel merge -i a.xlsx b.xlsx -o out/分表.xlsx --mode sheets
python cli.py excel split -i out/合并月报.xlsx --by 部门 -o out/拆分
python cli.py excel clean -i out/合并月报.xlsx -o out/清洗.xlsx \
  --dedupe-by 记录编号 --normalize-dates --normalize-numbers --keep-cols 记录编号,部门,收入 --rename '{"部门":"业务部门"}'
python cli.py excel summary -i out/清洗.xlsx -o out/部门汇总.xlsx --group-by 部门 --metrics "收入:sum,支出:sum,工时:avg,项目:count"

# Word 工具
python cli.py word merge -i sample_data/员工手册_2025版.docx sample_data/培训通知_2025版.docx -o out/合并.docx
python cli.py word replace -i docs/*.docx --find 2025 --replace 2026 --output-dir out/replaced   # 支持 --regex / --ignore-case / --dry-run / --in-place
python cli.py word extract-tables -i sample_data/录用通知书模板.docx -o out/tables.xlsx
python cli.py word extract-images -i sample_data/录用通知书模板.docx -o out/images.zip

# PPT 工具
python cli.py ppt merge -i a.pptx b.pptx -o out/merged.pptx
python cli.py ppt replace -i deck.pptx --find 旧文案 --replace 新文案 --output-dir out --dry-run
python cli.py ppt extract -i sample_data/季度汇报模板.pptx -o out/outline.xlsx --md out/outline.md
python cli.py ppt blueprint sample_data/演示蓝图.json -o out/季度汇报.pptx --theme slate   # slate | warm | mono
python cli.py ppt from-excel -i sample_data/月度销售数据.xlsx -o out/销售图表.pptx \
  --category 区域 --values 销售额,订单数 --chart-type column --aggregate sum --theme slate
#   --chart-type column|bar|line|pie · --aggregate sum|avg|count|none · --sheet / --title / --subtitle

# PDF 工具箱（无需 LibreOffice）
python cli.py pdf merge -i a.pdf b.pdf c.pdf -o out/合并.pdf
python cli.py pdf split -i out/合并.pdf -o out/拆分 --mode ranges --ranges "1-3,5,8-10"   # single | ranges | chunks
python cli.py pdf watermark -i out/合并.pdf -o out/水印.pdf --text "内部资料 · 仅供内部使用" --opacity 0.15 --angle 45
python cli.py pdf encrypt -i out/合并.pdf -o out/加密.pdf --password mypass1234     # AES-256
python cli.py pdf decrypt -i out/加密.pdf -o out/已解密.pdf --password mypass1234
python cli.py pdf extract -i out/合并.pdf --txt out/文字.txt --md out/文字.md --tables out/表格.xlsx
python cli.py inspect sample_data/示例合同.pdf --json      # PDF 检查已集成到统一 inspect

# 文件夹监控（规则 / 指纹 / 历史保存在 --data-dir，默认 ./data）
python cli.py watch add --name "月报清洗" --watch-dir ./inbox --output-dir ./out --archive-dir ./archive \
  --glob "*.xlsx" --action excel_clean --params '{"dedupe_keys":["记录编号"],"normalize_dates":true}' --interval 5
python cli.py watch list
python cli.py watch scan                              # 确定性同步扫描一次
python cli.py watch run --max-seconds 60              # 前台轮询（Ctrl+C 退出）
python cli.py watch remove <规则ID>

# 批处理工作流
python cli.py workflow validate sample_data/示例工作流.json
python cli.py workflow run sample_data/示例工作流.json --base-dir sample_data --dry-run
python cli.py workflow run sample_data/示例工作流.json --base-dir sample_data --json

# 可选 PDF 转换（需要本机 LibreOffice）
python cli.py convert-pdf -i out/合并.docx out/合并月报.xlsx -o out/pdf

# 启动本地 Web 工作台
python cli.py serve --port 8765
```

---

## 5. 核心引擎细节

### 5.1 模板批量生成（`engine/batch_fill.py`）
- 自动扫描 `{{变量}}`（容忍空格 `{{ 姓名 }}`）：
  - **Word**：正文、嵌套表格、文本框、页眉、页脚；
  - **PPT**：文本框、组合形状、表格、演讲者备注；
  - **Excel**：全部工作表的单元格（含公式字符串里的占位符）。
- 数据源：`.xlsx`（可选工作表）与 `.csv`（自动尝试 `utf-8-sig / utf-8 / gb18030`，自动识别分隔符）。
- 自动列名匹配：精确 → 忽略大小写 / 空格 / 下划线 / 连字符；支持 `mapping` 手工覆盖与取消映射。
- **Word**：优先 `docxtpl`（Jinja2，`autoescape=True`，支持 `{%tr for %}` 等模板语法）；遇到非 Jinja 语法的 `{{...}}`（如 `{{2026年}}`、`{{客户 名}}`）自动退回**保留 run 格式的安全替换**（占位符被拆分到多个 run 也能替换并保留加粗等格式）。
- **PPT / Excel**：逐段落 / 逐单元格替换，保留 run 格式、公式与样式；Excel 整格单个占位符若对应数字会写入数值而非文本。
- 文件名规则：`{{列名}}` + `{{序号}}`（1 起），非法字符自动替换，重名自动追加 `_2`、`_3`…
- 全部产物先写暂存目录，任一行失败整体回滚，最后统一提交并打包 `ZIP`。

### 5.2 Excel 工具（`engine/excel_tools.py`）
- **合并**：`vertical` 按表头名称对齐（后出现的新列追加在右侧）；`sheets` 一文件一工作表。
- **拆分**：按列名 / 列字母（`C`）/ 序号分组（分组键自动去首尾空格），每组一个带样式 `.xlsx` 并打包 ZIP；最多 500 组。
- **清洗**：去首尾空格、删空行、按单列/多列去重（保留首条）、日期规范化（`2026/1/5`、`2026.1.18`、`2026年1月15日`、`20260115` → 日期值）、数字规范化（`1,234.50`、`¥1,200`、`12.5%`→0.125 百分比格式、`(1,200)`→-1200；保留 `00123` 这类前导零编号）、列筛选（按原列名）与列改名、其余工作表原样保留。
- **分组汇总**：多文件纵向合并 → 分组 → `sum / avg / count / min / max` → 带样式报表（深绿表头、隔行浅色、合计行加粗 + 粗上边框、自动列宽、冻结窗格）+「指标说明」工作表；不指定指标时自动对所有数值列求和。

### 5.3 Word 工具（`engine/word_tools.py`）
- **合并**：`docxcompose`（保留样式、图片、表格、编号）；`docxcompose` 不可用时退回基础合并（会提示图片无法复制）；页眉/页脚/页面设置以第一个文档为准。
- **批量替换**：正文、表格、文本框、页眉、页脚；保留 run 格式；`--dry-run` 输出每文件替换处数与前后差异片段；`--in-place` 使用原子批处理（失败回滚）。
- **提取表格**：含嵌套表格（工作表名 `文件_表1-2`），写入多工作表 `.xlsx`。
- **提取图片**：只取 `/word/media/` 中真正嵌入的图片（排除缩略图），附 `manifest.json`。

### 5.4 PPT 工具（`engine/ppt_tools.py`）
- **合并**：逐页复制形状树并重映射关系 ID，支持文本、形状、表格、图片（含组合内部）、背景、超链接、演讲者备注文本；**SmartArt / 图表 / OLE / 音视频会被跳过并在 `warnings` 中列出**；母版与主题沿用第一个演示文稿。
- **批量替换**：文本框、组合内文本、表格单元格、演讲者备注，保留 run 格式，同样支持预览 / 正则 / 忽略大小写 / 原地原子替换。
- **提取大纲**：每页标题、正文、表格二维内容、备注 → `.xlsx`（幻灯片清单 + 表格明细）与/或 `.md`。没有标题占位符时按「字号大且靠上」启发式选主标题。

### 5.5 JSON 蓝图 → PPTX（`engine/blueprint.py`）
确定性排版引擎（16:9），主题：`slate`（石板绿，默认）、`warm`（暖陶色）、`mono`（黑白灰）。

```json
{
  "title": "2026 年度业务复盘",
  "subtitle": "增长、效率与下一步布局",
  "theme": "slate",
  "footer": "战略与运营部 · 内部资料",
  "slides": [
    {"type": "cover", "title": "2026 年度业务复盘", "subtitle": "副标题", "meta": "2026 年 12 月"},
    {"type": "kpi", "title": "Q4 核心指标", "items": [
      {"label": "季度营收", "value": "¥1,280 万", "delta": "+18.2%", "note": "同比"}
    ]},
    {"type": "bullets", "title": "本季度三件大事", "bullets": [
      "一级要点", {"text": "二级要点", "level": 1}
    ]},
    {"type": "table", "title": "区域业绩", "columns": ["区域", "Q4 实际"], "rows": [["华东", "588"]], "note": "单位：万元"},
    {"type": "section", "title": "下一步计划", "subtitle": "2027 Q1 重点"},
    {"type": "closing", "title": "谢谢", "subtitle": "让每一份文档自动就位"}
  ]
}
```
- 每页可选 `notes` 写入演讲者备注；`kpi` 卡片 1–8 个（>4 自动换行），`bullets` 自动按条数/长度缩放字号，`table` 自动按内容宽度分配列宽并适配字号。
- 校验：缺 `title`/`slides`、未知 `type`、kpi 缺 `value`、表格行列不一致（自动补齐并 warning）等都会给出明确中文错误。

### 5.6 批处理工作流（`engine/workflow.py`）
配方是 JSON：`{"name", "description", "steps": [{"op": "...", ...}]}`。相对路径以 `base_dir` 为基准，`inputs` 支持通配符（`*.docx`、`out/rep/*.docx`），后续步骤可直接引用前面步骤在暂存区的输出。

支持的操作（别名也可用，如 `excel_merge`）：

| op | 关键字段 |
|---|---|
| `inspect` | `inputs` |
| `batch.fill` | `template`, `data`, `output_dir`/`output`, `mapping?`, `filename_pattern?`, `sheet?`, `limit?`, `strict?` |
| `excel.merge` | `inputs`, `output`, `mode?` |
| `excel.split` | `input`, `column`/`by`, `output_dir`, `sheet?` |
| `excel.clean` | `input`, `output`, `options{trim, remove_empty, dedupe_keys, normalize_dates, normalize_numbers, keep_columns, rename, sheet}` |
| `excel.summary` | `inputs`, `output`, `group_by`, `metrics?` |
| `word.merge` | `inputs`, `output`, `page_break?` |
| `word.replace` | `inputs`, `find`, `replace`, `output_dir`（或 `in_place: true`）, `regex?`, `ignore_case?` |
| `word.extract-tables` | `inputs`, `output` |
| `word.extract-images` | `input`, `output` |
| `ppt.merge` | `inputs`, `output` |
| `ppt.replace` | `inputs`, `find`, `replace`, `output_dir`（或 `in_place: true`）, `regex?`, `ignore_case?` |
| `ppt.extract` | `inputs`, `output?`（xlsx）, `md_output?`（md） |
| `ppt.blueprint` | `blueprint`（路径或对象）, `output`, `theme?` |
| `convert.pdf` | `inputs`, `output_dir`, `timeout?` |

**原子性**：全部步骤在系统临时目录执行并记录「逻辑路径 → 暂存路径」；全部成功后才移动产物到目标位置；任一步失败会丢弃整个暂存区，已有文件完全不受影响，错误信息会指出第几步、哪个 op、原因。

示例配方：`sample_data/示例工作流.json` / `recipes/示例_月底报表自动化.json`（合并 3 份月报 → 清洗去重 → 部门汇总 → 生成 12 份录用通知书 → 年份批量替换 → 生成 7 页季度汇报 PPT）。

### 5.7 PDF 转换（`engine/convert.py`）
调用 `soffice --headless --convert-to pdf`。查找顺序：环境变量 `OAP_SOFFICE`（显式指定）→ **随程序内置的便携版 LibreOffice**（`vendor/libreoffice/program/soffice`、`vendor/libreoffice/soffice`、`vendor/LibreOffice.AppImage`；Windows 为 `vendor/libreoffice/program/soffice.exe` / `vendor/LibreOfficePortable/App/libreoffice/program/soffice.exe`；macOS 为 `vendor/LibreOffice.app/Contents/MacOS/soffice`，支持 `_MEIPASS` / 可执行文件旁 / 仓库根目录）→ 系统安装的 LibreOffice。
`doctor` 会明确报告 `libreoffice.source`：`bundled`（内置便携版，开箱即用）/ `system` / `env` / `null`（missing）。未找到时 Web 与 CLI 返回明确的 `libreoffice_not_found` 提示，**不会崩溃，不影响其它功能**。

### 5.8 PDF 工具箱（`engine/pdf_tools.py` · v1.1，无需 LibreOffice）

全部纯 Python 本地完成，复用开源库：`pypdf`（BSD-3，合并 / 拆分 / AES-256 加密解密 / 水印叠加）、`reportlab`（BSD-3，水印透明叠加层）、`pdfplumber`（MIT，逐页文字与表格识别）。

- **合并**：按顺序合并多个 PDF，保留原页面内容；加密 PDF 提供 `password` 可自动解密后合并，否则明确报 `pdf_encrypted`。
- **拆分抽页**：`single` 每页一个 PDF；`ranges` 按 `1-3,5,8-10`（支持中文逗号 / 破折号 / 全角数字）每段一个 PDF；`chunks` 每 N 页一组；产出多于 1 个文件自动打包 ZIP。
- **文字水印**：所有页面居中叠加半透明对角文字（默认 45°、透明度 0.15、字号 48），支持中文 / 英文；过长自动等比缩小。中文优先嵌入**随程序内置的文泉驿正黑字体（`assets/fonts/wqy-zenhei.ttc`）**，在裸系统上开箱即用；也可用 `OAP_CJK_FONT` 指定其它 `.ttf`/`.ttc`（其次才查找系统 CJK 字体），实在找不到时退回 reportlab 内置 `STSong-Light` CID 字体并在结果 / doctor 中如实提示（不嵌入字形）。
- **加密 / 解密**：默认 AES-256（缺少 cryptography 时自动回退 AES-128）；密码错误返回 `wrong_password`；对未加密 PDF 解密会原样另存并提示。
- **提取文字**：pdfplumber 逐页提取 → `.txt`（`===== 第 N 页 =====` 分隔）或 `.md`（`## 第 N 页` 标题）；无文字（扫描件）时给出 warning。
- **提取表格**：pdfplumber 表格识别 → 带样式 `.xlsx`：`per_table` 每表一个工作表（另附「目录」表：页码 / 表序号 / 行数 / 列数 / 工作表），`merged` 全部合并到一个工作表；表头深绿白字、隔行浅色、数值千分位格式、自动列宽；无表格时生成说明表并 warning。
- **PDF 检查**：已集成到统一 `inspect`（CLI / `/api/inspect`）与专用 `/api/pdf/inspect`：页数、元数据（title / author / subject / creator / producer / 创建时间 / 修改时间）、是否加密、页面尺寸、逐页文字长度与前 60 字预览、问题列表（加密 / 无文字 / 损坏）。`doctor` 同步报告 `pypdf` / `reportlab` / `pdfplumber` 与水印字体状态。

### 5.9 Excel → 图表 PPT（`engine/chart_ppt.py` · v1.1）

纯 `openpyxl` + `python-pptx`，零图片截屏：图表通过 `CategoryChartData` + `add_chart` 写入，是 **PowerPoint 原生可编辑图表**（可在 PowerPoint 中右键「编辑数据」修改）。

- 输入：`.xlsx` / `.csv` + 工作表（默认第一个）+ 类别列 + 1 个或多个数值列 + 图表类型（`column` 簇状柱状图 | `bar` 条形图 | `line` 折线图 | `pie` 饼图）+ 可选分组聚合（`sum` / `avg` / `count`）+ 标题 / 副标题 + 主题（`slate` / `warm` / `mono`）。
- 自动推断：数值列（≥80% 非空单元格可解析为数字）、类别列（优先月份 / 季度 / 区域 / 部门 / 产品等）、建议数值列（优先销售额 / 收入 / 订单等）。预览 API：`POST /api/ppt/chart-preview` 返回工作表、列、数值列、列信息与 5 行样例，Web 端直接下拉选择。
- 输出 5 页 16:9 演示文稿：
  1. **封面**：标题、副标题、数据来源（文件名 + 工作表）、生成日期；
  2. **KPI 摘要**：合计、平均、最高项（带类别）、最低项（带类别）、类别数 / 原表行数，以及其他数值列摘要；
  3. **原生可编辑图表**：系列名 / 类别 / 数值缓存完整，三主题配色、图例、数据标签（柱 / 条 / 线显示数值，饼图显示类别名 + 百分比）、网格线、倾斜类别标签防重叠，并附带演讲者备注说明数据口径；
  4. **带样式数据表**：前 10 行 + 合计行（表头深绿、隔行浅色、合计行加粗 + 上边框、数值千分位）；
  5. **结论页**：由数字确定性推导的要点（共 N 条记录 / M 个类别、合计与平均、最高 / 最低及占比、前 3 名集中度、下一数值列摘要），零 AI。
- 确定性规则：不聚合时若超过 30 行只展示前 30 个类别并 warning；聚合后按主指标降序保留前 30 个类别；饼图只使用第一个数值列并 warning。

### 5.10 监控文件夹自动跑（`engine/watcher.py` · v1.1）

纯 Python `threading`，零外部守护进程。规则持久化在 `data/watchers.json`，已处理指纹在 `data/watch_state.json`，最近 100 条事件在 `data/watch_history.json`。

- **规则字段**：`id`、`name`、`watch_dir`、`output_dir`、`archive_dir?`、`error_dir?`、`file_glob`（默认 `*.*`，可用 `;` 分隔多个通配符）、`action`、`action_params`、`interval_sec`（默认 5，最小 2）、`enabled`。
- **动作**：`excel_clean` | `excel_summary` | `word_replace` | `pdf_watermark` | `excel_to_chart_ppt` | `workflow`（引用 JSON 配方路径或对象）。
- **指纹去重**：按「绝对路径 + SHA-256 + mtime(ns) + 大小」记录；文件未变化不重复处理；内容或修改时间变化则视为新版本重新处理；输出重名自动追加 `_2`、`_3`…
- **原子性 / 隔离**：每个动作先在暂存目录执行，成功后才移动到 `output_dir`；失败记 `error` 事件，若配置 `error_dir` 则将源文件隔离移入（重名自动避让）；配置 `archive_dir` 时成功后将源文件归档移入。空文件与不匹配当前动作扩展名的文件记为 `skipped` 并记录指纹，不重复打扰。
- **处理记录**：最近 100 条事件，包含时间、规则、文件名、状态 `ok/error/skipped`、说明、输出路径、耗时、错误码 / 隔离路径、SHA-256、大小。
- **运行方式**：`POST /api/watch/scan` 或 `cli.py watch scan` 确定性同步扫描一次；`POST /api/watch/start|stop` 或「启动后台轮询」在 `server.py` 中由后台线程按规则间隔轮询，服务退出（SIGINT / SIGTERM）时优雅停止；上次开启状态会在下次启动服务时恢复。
- **一键示例预设**：`POST /api/watch/preset` 将 `sample_data/月度销售数据.xlsx` 与 `示例合同.pdf` 复制到 `data/watch_demo/inbox`（不动原示例），生成「月度销售 → 图表 PPT」与「合同 PDF 加水印」两条规则并归档到 `data/watch_demo/archive`。

---

## 6. 示例数据（`sample_data/`，由 `make_samples.py` 生成）

| 文件 | 说明 |
|---|---|
| `员工名单.xlsx` | 12 名员工（工号/姓名/部门/职位/月薪/入职日期/邮箱/手机） |
| `录用通知书模板.docx` | Word 模板：正文 + 表格 + 页眉页脚 + Logo，`{{姓名}}` `{{工号}}` `{{职位}}` `{{部门}}` `{{月薪}}` `{{入职日期}}` |
| `季度汇报模板.pptx` | 4 页 PPT 模板：`{{公司}}` `{{季度}}` `{{汇报人}}` `{{营收}}` `{{客户数}}` `{{人数}}` `{{区域1}}`… |
| `季度数据.xlsx` | 2 家公司的季度数据（PPT 批量生成的数据源） |
| `多部门月报_A.xlsx` / `_B.xlsx` | 含多余空格、文本日期（`2026/1/5`、`2026年1月15日`、`2026.1.18`）、千分位/货币数字、重复记录、空行 |
| `客户回款_C.csv` | UTF-8 BOM 的 CSV 回款记录 |
| `员工手册_2025版.docx` / `培训通知_2025版.docx` | 含多处「2025」的文档（替换 / 合并演示） |
| `演示蓝图.json` | 7 页经营汇报蓝图（cover / kpi / bullets / table / section / bullets / closing） |
| `示例工作流.json` | 6 步自动化流水线配方 |
| `示例合同.pdf` | 3 页中文技术服务合同（含双方信息表与费用明细表，可直接测试 PDF 拆分 / 水印 / 加密 / 提取 / 检查） |
| `月度销售数据.xlsx` | 18 行月度销售数据（6 个月 × 3 个区域，销售额 / 订单数 / 成本，可直接生成图表 PPT 或用于监控预设） |

---

## 7. 测试与验证

### 7.1 pytest（163 个测试全部通过）

```bash
python -m pytest -q          # 163 passed（v1.0 原有 104 个 + v1.1 新增 43 个 + v1.1.1 新增 7 个 + v1.1.2 新增 9 个）
```

覆盖：`engine/util.py`（格式化、清洗、ZIP、AtomicDir / AtomicBatch 回滚，含替换中途失败恢复）、`inspect`（docx/pptx/xlsx/csv/pdf、损坏文件、占位符扫描）、
`batch_fill`（docx/pptx/xlsx 填充、docxtpl 与降级替换、跨 run 格式、特殊字符转义、公式保留、手工映射、strict、文件名规则、失败回滚）、
`excel_tools`（合并/拆分/清洗/汇总全部选项与错误分支、样式检查）、`word_tools`（合并/替换/预览/原地回滚/正则/页眉表格/跨 run、提取表格含嵌套、提取图片）、
`ppt_tools`（合并含图片与备注、替换/正则/原地、提取 xlsx+md）、`blueprint`（三主题、全部版式、校验错误矩阵、行列不一致告警）、
`pdf_tools`（合并、三种拆分模式与页码范围解析、中文 / 英文水印与文字可提取校验、AES-256 加密解密与错误密码、文字 txt/md 与表格 per_table/merged 导出及样式、PDF 检查含加密与损坏文件、doctor 字体状态、全部 Web 端点与 CLI 子命令）、
`chart_ppt`（预览与列推断、四种图表类型与原生 chart XML / 系列 / 数值校验、sum/avg/count 聚合与分组、三主题、饼图多系列告警、CSV、超过 30 行截断、错误矩阵、API 与 CLI）、
`watcher`（规则 CRUD 与校验矩阵、指纹去重与修改后重处理、归档 / 错误隔离 / skipped、100 条历史上限、六种动作、后台轮询启停、示例预设、API 与 CLI）、
`workflow`（校验、别名、样例 6 步端到端、dry-run 不落盘、失败整体回滚、通配符与步骤间暂存衔接、全部 op）、
`convert`（假 soffice 脚本验证成功/失败路径与未安装提示、内置便携版 LibreOffice 优先探测与 `source=bundled`、无内置时回退系统、Linux 下自动追加 `vendor/libreoffice/lib` 到 `LD_LIBRARY_PATH`）、`pdf_tools` 内置字体优先（无系统字体、`_MEIPASS` 冻结模式、doctor 报告 bundled）、`doctor`、`samples`、`jobs`、`使用说明`与小白友好总览静态结构、全部 CLI 子命令的 `--json` 与退出码 0/1/2、全部 Web API 端点（含上传校验、路径穿越防护、下载内容校验、工作流 CRUD、监控规则与历史、安全测试）。

### 7.2 Playwright 无头 Chromium 端到端验证（116/116 通过）

验证环境：Chromium (Playwright 1.66.1) 无头模式；v1.1.1 直接针对 **Linux x64 发行版可执行文件**（`dist-release/OfficeAutoPilot-Linux-x64/OfficeAutoPilot --no-browser --port 8791 --data-dir ...`，内置中文字体 + 内置便携版 LibreOffice）运行。

```bash
./OfficeAutoPilot --no-browser --port 8791 --data-dir /tmp/oap_pwdata &
# 若系统缺少浏览器依赖库，可指定：
#   export LD_LIBRARY_PATH=/path/to/sysroot/usr/lib/x86_64-linux-gnu
#   export PLAYWRIGHT_BROWSERS_PATH=/path/to/browsers
python scripts/verify_playwright.py --url http://127.0.0.1:8791 \
  --out-dir ../office-autopilot-screenshots
```

验证结果（`office-autopilot-screenshots/verify-report.json`，脚本同时将 4 张截图发布到 `docs/screenshots/`，其中 `editorial-light.png` 为 v1.1.1 新版总览）：

- **116 项检查全部通过**：**开箱即用绿色横幅「开箱即用 · 无需安装 Python / Office，所有运行环境已内置」/ 技术细节折叠默认收起且可展开 12+ 行内置组件清单 / 小白自检显示内置中文字体（文泉驿正黑）与内置便携版 LibreOffice / 完整版显示「全部功能（含 Word/Excel/PPT 转 PDF）均已内置，打开即用」**、三风格 × 浅 / 深 6 组合 token（纸色、圆角、展示字体、48px 网格、极光渐变标题、玻璃 blur(18px)、进度线、主题色 meta）、`localStorage` 刷新恢复、风格 / 主题 / Excel·Word·PPT·PDF 子标签滑动指示器对齐、滚动进度线与粘性顶栏、标题、环境自检、无外部链接、13 个示例文件生成并复制到本机 downloads 目录、6 个占位符映射、建议文件名含 `{{姓名}}`、批量生成 12 份 DOCX、真实下载 ZIP 并校验包含 12 个按姓名命名的 docx、Excel 合并 19 行、Excel 分组汇总报表、Word 预览替换 14 处、执行替换并下载 ZIP、文档检查识别占位符与问题、PPT 蓝图生成 7 页并下载合法 PPTX、**Excel → 图表 PPT 自动识别 3 个数值列 / 预览 5 行 / 生成 5 页条形图并校验 pptx 内含 `ppt/charts/chart*.xml` 原生图表与缓存数值**、**PDF 按页码范围拆分为 2 个文件 ZIP / 中文水印应用到 3 页且使用内置中文字体嵌入、下载后可提取「内部资料」/ 提取 2 张表格导出 xlsx / PDF 检查显示页数与逐页文字长度**、**文件夹监控一键预设生成 2 条规则并扫描处理 2 个文件（图表 PPT + 水印 PDF）/ 再次扫描指纹去重（处理 0）/ 后台轮询启停状态切换**、工作流演练通过、工作流运行产出 19 个文件、移动端三风格切换与各页面（含 PDF 工具、文件夹监控、PPT 图表子标签）无横向溢出
- **0 个 console error**、**0 个 page error**、**0 个失败请求**、**0 个 4xx/5xx 响应**、**0 个外部请求**（完全离线）

截图（运行时输出到 `../office-autopilot-screenshots/`，其中 3 张新版功能截图同步保存在仓内 `docs/screenshots/`）：

| 文件 | 内容 |
|---|---|
| `01-desktop-overview.png` / `02-desktop-overview-samples.png` | 桌面端总览（生成示例文件前后） |
| `03-desktop-batch-fill-preview.png` / `04-desktop-batch-fill-result.png` | 模板批量生成：映射预览、生成结果 |
| `05-desktop-excel-merge.png` / `06-desktop-excel-summary.png` | Excel 合并、分组汇总 |
| `07-desktop-word-replace-preview.png` / `08-desktop-word-inspect.png` | Word 预览替换、文档检查 |
| `09-desktop-ppt-blueprint.png` | PPT JSON 蓝图生成 |
| `docs/screenshots/excel-chart-ppt.png` | **v1.1 Excel → 图表 PPT**：预览列 / 图表选项 / 生成结果与核心发现 |
| `docs/screenshots/pdf-tools.png` | **v1.1 PDF 工具**：中文水印结果（已嵌入系统 CJK 字体）与下载 |
| `docs/screenshots/folder-watch.png` | **v1.1 文件夹监控**：一键示例扫描结果、规则列表与处理记录 |
| `10-desktop-workflow-editor.png` / `11-desktop-workflow-dryrun.png` / `12-desktop-workflow-result.png` | 工作流编辑器、演练、运行结果 |
| `13-mobile-overview.png` / `14-mobile-batch-fill.png` / `15-mobile-workflow.png` / `16-mobile-pdf.png` / `16-mobile-watch.png` | 移动端（390×844）总览、模板批量生成、工作流、PDF 工具、文件夹监控 |
| `v2-editorial-light.png` / `v2-hardware-light.png` / `v2-aurora-dark.png` | v2 设计系统三风格总览对照（社论浅色 / 工程手册浅色 / 极光深色） |
| `v2-batch-fill-hardware.png` / `v2-mobile-editorial.png` | v2 工程手册风批量生成结果、移动端社论风总览 |

> 仓库内仅保留用于 README 展示的 `docs/screenshots/` 图片；完整 25 张验证截图与 `verify-report.json` 位于运行脚本时的 `--out-dir`（默认 `../office-autopilot-screenshots/`）。

---

## 8. 零 AI / 离线 / 隐私

- **无任何 AI / LLM 调用**：没有 API Key、没有云端 SDK、没有模型推理；填充、替换、合并、拆分、清洗、汇总、PDF 处理（含中文水印 / 加密 / 提取）、图表 PPT、文件夹监控与蓝图排版全部是确定性规则。
- **零外部资源**：前端不引用 Google Fonts / CDN / 统计脚本；`tests/test_web.py` 与 Playwright 均断言页面无外部链接与外部请求。
- **数据不出本机**：服务器默认绑定 `127.0.0.1`，上传与产物只写入本机 `data/` 目录；不收集遥测。
- 不使用 Cookie 登录体系，请勿把服务暴露到公网（`--host 0.0.0.0` 需自行评估风险）。

---

## 9. 已知限制（如实说明）

1. **PDF 转换**：Release 完整安装包已内置便携版 LibreOffice，开箱即用；若使用源码运行或精简版，则需要本机安装 LibreOffice（或在 `OAP_SOFFICE` 指定路径）。本仓库开发环境未安装系统 LibreOffice，因此源码测试用假 `soffice` 脚本验证调用逻辑；Linux 发行包已在容器中用真实内置便携版 LibreOffice 做过 `.docx → .pdf` 端到端冒烟测试。
2. **PPT 合并**：SmartArt（diagram）、图表（chart）、嵌入 OLE、音视频不会复制（跳过并在 warnings 中提示）；母版/主题/字体沿用第一个演示文稿，后续文稿的特殊配色可能被统一；所有复制页使用空白版式，演讲者备注只复制纯文本，动画/切换不复制。
3. **Word 合并**：页眉/页脚/页面设置以第一个文档为准；`docxcompose` 不可用时退回基础合并（不复制图片）。复杂域、题注编号在合并后可能需要重新更新。
4. **Word 模板填充**：`docxtpl` 渲染失败（非 Jinja 语法的占位符）时退回逐段安全替换，此模式不支持 `{% %}` 控制语句，只替换 `{{变量}}`。
5. **Excel 清洗**：仅接受 `.xlsx`；只重写目标工作表（其余工作表原样保留），目标表的批注、条件格式、合并单元格等复杂格式不保留（会重新套用标准表头样式与列宽）。数字规范化对 `00123` 这类前导零字符串保持文本。
6. **Excel 模板填充与公式**：公式文本保留，占位符替换不会触发重算；用 Excel / LibreOffice 打开后会自动重算。
7. **PPT 大纲提取的标题**：没有标题占位符时按「字号大且靠上」的启发式选择主标题（对文本框排版的自制模板足够，但对特殊版式可能不准，正文/备注/表格仍完整提取）。
8. **旧版二进制格式**：不支持 `.doc` / `.xls` / `.ppt`（仅 `.docx` / `.xlsx` / `.pptx`，需要时请先用 Office/LibreOffice 另存为 OOXML）。
9. **规模上限**：单次批量生成 5000 行、单次最多处理 60 个文件、单次上传 200 MB、Excel 拆分最多 500 组。
10. **PPT 蓝图**：表格最多 10 列 × 30 行、KPI 卡片最多 8 个、要点最多 12 条、整份蓝图最多 60 页。
11. **CSV 编码**：自动尝试 `utf-8-sig` / `utf-8` / `gb18030`，其它编码请先转 UTF-8。
12. **PDF 工具箱**：不支持扫描件 OCR（只提取 PDF 内已有文字）；表格识别依赖线条或对齐结构，复杂合并单元格可能需人工校对；中文水印优先使用随程序内置的文泉驿正黑字体（`assets/fonts/wqy-zenhei.ttc`，已嵌入字形），仅当内置字体缺失且找不到系统 CJK 字体时才退回内置 CID 字体（不嵌入字形，显示由阅读器负责）；加密 / 解密需要提供正确密码；不支持数字签名验证。
13. **Excel → 图表 PPT**：饼图仅使用第一个数值列；不聚合时超过 30 行仅展示前 30 个类别，聚合后超过 30 个类别按主指标降序保留前 30 个（均有 warning）；表格页仅展示前 10 行 + 合计行；图表为 PowerPoint 原生对象，个别旧版阅读器可能显示为简化样式。
14. **文件夹监控**：仅监控规则目录顶层（不递归子目录），跳过以 `.` / `~$` 开头的临时文件与 `.tmp` / `.part` / `.crdownload`；轮询为 sleep 式（最小间隔 2 秒），不是操作系统的文件系统事件；需要本机服务处于运行状态；同一路径 + 相同 SHA-256 + 相同 mtime 的文件不会重复处理。

---

## 10. 第三方与许可

- 本项目基于 [`dream-zjk/officekit`](https://github.com/dream-zjk/officekit)（MIT，© 2026 ZHANG8）扩展，`officekit/` 目录原样收录其核心代码；根目录 `LICENSE` 为 MIT 并保留原版权声明。
- 依赖库许可：python-docx (MIT)、openpyxl (MIT)、python-pptx (MIT)、Jinja2 (BSD-3-Clause)、docxtpl (LGPL-2.1-only，通过公开 API 调用)、docxcompose (MIT)、lxml (BSD-3-Clause)、Flask (BSD-3-Clause)、Pillow (MIT-CMU)、pypdf (BSD-3-Clause)、reportlab (BSD-3-Clause)、pdfplumber (MIT)、pdfminer.six (MIT)、pypdfium2 / PDFium (Apache-2.0 / BSD-3-Clause)、cryptography (Apache-2.0 / BSD-3-Clause)。
- 内置字体：WenQuanYi Zen Hei（文泉驿正黑）`assets/fonts/wqy-zenhei.ttc`，GPLv2 with Font embedding exception + M+ FONTS License（许可原文见 `assets/fonts/wqy-zenhei.LICENSE.txt` 与 `assets/fonts/GPL-2.txt`）。
- 内置便携版 LibreOffice（仅随 Release 安装包分发，不进入 git 仓库）：Mozilla Public License Version 2.0（MPL-2.0），下载自 documentfoundation.org。
- 完整声明见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)。

---

## 11. 常见问题

**Q：端口被占用？** `python server.py --port 9000` 或 `OAP_PORT=9000 ./start.sh`。
**Q：数据存在哪里？** 默认 `./data/`（`uploads/`、`outputs/`、`recipes/`、`samples/`、`jobs.json`），可随时删除或通过 `--data-dir` 指定。
**Q：如何卸载？** 删除目录即可；程序不会写入系统其它位置（`pip install` 的依赖除外）。
**Q：PDF 转换不可用？** 安装 LibreOffice 后重启服务；或在 `OAP_SOFFICE` 环境变量指定 `soffice` 可执行文件路径。PDF 工具箱、Excel → 图表 PPT、文件夹监控等其余功能不受影响。
**Q：PDF 中文水印字体怎么指定？** 默认已内置文泉驿正黑字体（`assets/fonts/wqy-zenhei.ttc`），裸系统开箱即用；也可用环境变量 `OAP_CJK_FONT=/path/to/font.ttf`（或 `.ttc`）指定其它字体，`doctor` 会显示当前水印字体来源与是否嵌入。
**Q：监控规则去哪里了？** 保存在数据目录 `data/watchers.json`（已处理指纹 `watch_state.json`、最近 100 条事件 `watch_history.json`），Web 「08 文件夹监控」与 `cli.py watch list` 均可查看。
