# 第三方组件与参考项目声明（THIRD_PARTY_NOTICES）

OfficeAutoPilot（办公自动驾驶）v2.0.0 遵循「先复用、再开发」原则：核心架构与功能均建立在成熟开源库之上，**100% 本地运行、零 AI**：不调用任何 AI / LLM API、不上传任何文件、不加载任何外部 CDN。除下文注明原样收录的 `officekit` 外，其余组件均作为 pip 依赖动态导入（未修改源码，也未再分发其源码）。

---

## 1. 原样收录源码的开源项目

### officekit（`src/office_autopilot/_vendor/officekit/`）
- 来源：https://github.com/dream-zjk/officekit （commit `fe397bd28c5711c6372e939e661041c2354b8658`）
- 许可证：MIT License，Copyright (c) 2026 ZHANG8（原文见 `src/office_autopilot/_vendor/officekit/LICENSE`）
- 收录内容：`core.py`、`view.py`、`ops.py`、`batch.py`、`cli.py`、`importer.py`、`__init__.py`、`_version.py`（未收录 `mcp_server.py`，本项目不使用 MCP）。
- 使用方式：`core/inspect_tools.py` 调用 `officekit.core.validate_document`、`officekit.view.view_stats`、`officekit.view.view_outline` 做统一文档检查；openpyxl 3.1 只读工作表缺少 `.dimensions` 时由 `inspect_tools._fallback_outline` 提供结构等价兜底，未修改 officekit 源码。

### 上一代自有项目 office-workbench（MIT）
- 本项目 v2.0.0 的架构底座来自同一作者的自有项目 `FuzzyLogic112/office-workbench`（MIT，Copyright 2026 FuzzyLogic112），已整体迁入 `src/office_autopilot/` 并完成品牌重命名与缺陷修复；其原仓库保持不动。

---

## 2. 参考了设计理念、未复制代码的项目

### iOfficeAI / OfficeCLI
- 参考点：面向自动化的 Office CLI 理念（统一命令面、路径寻址、结构化 JSON 输出）与「蓝图重放（blueprint replay）」的确定性文档生成思路。
- 本项目 `core/blueprint.py`（JSON 蓝图 → PPTX）与 `core/pipeline_engine.py`（原子配方流水线）为独立实现的 Python 版本，未使用其任何代码。
- 链接：https://github.com/iOfficeAI/OfficeCLI

### elapouya / python-docx-template (docxtpl)
- 通过 pip 依赖调用其公开 API 在 Word 模板中渲染 Jinja2（`{{ 变量 }}`、`{%tr for %}` 等）。
- 许可证：LGPL-2.1-only · 链接：https://github.com/elapouya/python-docx-template

---

## 3. 运行时依赖（通过 pip 安装，均未修改）

| 组件 | 验证版本 | 许可证 | 用途 |
|---|---|---|---|
| FastAPI | 0.168.x | MIT | 本地 Web 工作台后端 |
| Starlette | — | BSD-3-Clause | FastAPI 底座 |
| Uvicorn | 0.58.x | BSD-3-Clause | 本地 ASGI 服务 |
| Pydantic | 2.14.x | MIT | 参数校验与 RunReport 模型 |
| python-multipart | — | Apache-2.0 | 表单上传解析 |
| Click | 8.5.x | BSD-3-Clause | CLI (`officeautopilot` / `oap`) |
| PyYAML | 6.0.x | MIT | YAML 工作流配方 |
| python-docx | 1.2.0 | MIT | Word `.docx` 读写 |
| docxtpl | 0.20.2 | LGPL-2.1-only | Word Jinja2 模板渲染 |
| docxcompose | 2.2.0 | MIT | Word 多文档合并（保留编号/图片/样式） |
| Jinja2 | 3.1.x | BSD-3-Clause | docxtpl 模板引擎 |
| lxml | 6.1.x | BSD-3-Clause | Office XML 处理 |
| openpyxl | 3.1.5 | MIT | Excel `.xlsx` 读写、样式与图表 |
| pandas | 3.1.x | BSD-3-Clause | Excel 合并/汇总数据帧处理 |
| numpy | 2.x | BSD-3-Clause | pandas / matplotlib 依赖 |
| python-pptx | 1.0.2 | MIT | PowerPoint `.pptx` 读写与原生图表 |
| matplotlib | 3.11.x | PSF-based (Matplotlib License) | 看板占位图图表渲染 |
| Pillow | 13.0.0 | MIT-CMU (HPND) | 图片处理与 PDF 页面拼接 |
| pypdfium2（含 PDFium） | 5.16.0 | Apache-2.0 / BSD-3-Clause（PDFium） | PDF 逐页 PNG / 长图渲染 |
| pypdf | 6.21.x | BSD-3-Clause | PDF 合并/拆分/水印叠加/AES 加密解密 |
| reportlab | 5.1.0 | BSD-3-Clause | PDF 中文水印透明叠加层与 CID 字体 |
| pdfplumber | 0.11.x | MIT | PDF 文字提取与表格识别 |
| pdfminer.six | 20260107 | MIT | pdfplumber 底层 PDF 解析 |
| cryptography | 50.0.x | Apache-2.0 / BSD-3-Clause | pypdf AES-256 加密（可选，缺失回退 AES-128） |
| pytest（仅开发/测试） | 9.2.0 | MIT | 单元测试 |
| httpx（仅开发/测试） | 0.29.x | BSD-3-Clause | FastAPI TestClient |
| playwright（仅端到端验证） | 1.66.1 | Apache-2.0 | 无头 Chromium 界面验证（不随程序运行） |
| PyInstaller（仅打包） | — | GPL-2.0-with-bootloader-exception | 构建免安装可执行文件 |

---

## 4. 字体与前端资源

- 界面不加载任何外部字体或 CDN；CSS 使用系统本地字体栈（PingFang SC / Microsoft YaHei 等）。
- 生成的 Office 文档内声明的中文字体为系统常见的 `Microsoft YaHei`（微软雅黑），在未安装该字体的系统上由 Office / LibreOffice 自动回退或（macOS 转换时）由字体替换表映射到内置文泉驿正黑。
- **内置开源中文字体**：随仓库与程序分发 `assets/fonts/wqy-zenhei.ttc` 与包内副本 `src/office_autopilot/resources/fonts/wqy-zenhei.ttc`（WenQuanYi Zen Hei / 文泉驿正黑，约 17 MB），用于 PDF 中文水印（字形嵌入）、matplotlib 图表中文与 LibreOffice 转换。
  - 版权：2007–2009 Qianqian Fang and The WenQuanYi Project Board of Trustees；1998–2004 Koanughi Un；1999–2004 Tsong-Min Wu, Tsong-Huey Wu；2005 Tsong-Min Wu, Tsong-Huey Wu and Edward G.J. Lee；2004 Firefly；2002–2008 M+ FONTS PROJECT。
  - 许可证：**GPL-2 with Font embedding exception and M+ FONTS License**。字体嵌入例外允许将本字体（或未修改部分）嵌入文档而不导致文档被 GPL 覆盖；本项目仅原样分发未修改的字体文件。
  - 许可原文：`assets/fonts/wqy-zenhei.LICENSE.txt`（Debian `fonts-wqy-zenhei` copyright 原文）与 `assets/fonts/GPL-2.txt`（GPLv2 全文）；上游项目：<http://wenq.org/>。
- PDF 中文水印字体优先级：环境变量 `OAP_CJK_FONT` → 内置 `wqy-zenhei.ttc` → 本机系统 CJK 字体（Linux：文泉驿 / Noto CJK；macOS：PingFang / STHeiti；Windows：微软雅黑 / 黑体 / 宋体）→ reportlab 内置 CID 字体 `STSong-Light`（不嵌入字形，由阅读器字体回退）。

---

## 5. 随 Release 安装包分发的便携版 LibreOffice

- Release 的三端安装包（Windows `.zip` / macOS `.zip`+`.dmg` / Linux `.tar.gz`）内包含从官方下载的便携版 LibreOffice（`vendor/libreoffice/` 或 `vendor/LibreOffice.app`），由 GitHub Actions 构建流水线下载官方发行包并解压/行政安装得到；**不进入 git 仓库**（`.gitignore` 已忽略 `vendor/`）。
- 版本：LibreOffice `26.2.7`（<https://download.documentfoundation.org/libreoffice/stable/>）。
- 许可证：Mozilla Public License Version 2.0（MPL-2.0），版权归 The Document Foundation 及贡献者所有；许可原文见 `vendor/libreoffice/LICENSE`（或冻结包内的 `LICENSE` / `NOTICE`）。
- 用途：让非技术用户无需安装任何环境即可使用「Word / Excel / PPT → PDF」转换与旧格式升级；程序通过 `core/converter.py` 以无头模式（`--headless --convert-to`）调用。
- Linux 便携包另附从 Debian 官方仓库提取的少量运行时共享库（`vendor/libreoffice/lib/`），用于在缺少这些库的精简 Linux 系统上运行 LibreOffice；各库版权与许可证见其各自开源许可（LGPL-2.1 / MPL-2.0 / BSD-3-Clause / MIT / Apache-2.0 等兼容许可）。

---

## 6. 示例数据

`src/office_autopilot/resources/sample_data/` 与 `sample_data/` 中的示例文件（合同 PDF、员工名单、通知书模板等）由本项目自研生成器（`samples.py` 与 office-autopilot v1.1.x 的样例生成代码）创建，不含任何真实个人或商业数据。
