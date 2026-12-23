# 第三方组件与参考项目声明（THIRD_PARTY_NOTICES）

OfficeAutoPilot（办公自动驾驶）遵循「先复用、再开发」原则：在立项时先克隆并审阅了开源项目
[`dream-zjk/officekit`](https://github.com/dream-zjk/officekit)（MIT，commit `fe397bd28c5711c6372e939e661041c2354b8658`），
把它的核心代码原样收入本项目 `officekit/` 目录（保留其 MIT `LICENSE`），并在其上扩展出批量生成、
Excel / Word / PPT 工具箱、JSON 蓝图排版、工作流引擎与本地 Web 工作台。

**本项目 100% 本地运行、零 AI**：不调用任何 AI / LLM API、不上传任何文件、不加载任何外部 CDN。
以下组件均为本地运行的纯 Python 库，作为依赖被动态导入（未修改其源码，docxtpl 除外——它只通过公开 API 调用，未做任何修改或再分发）。

---

## 1. 直接收入源码的开源项目

### officekit（本项目 `officekit/` 目录，原样收录）
- 来源：https://github.com/dream-zjk/officekit （commit `fe397bd28c5711c6372e939e661041c2354b8658`）
- 许可证：MIT License，Copyright (c) 2026 ZHANG8（原文见 `officekit/LICENSE` 与根目录 `LICENSE`）
- 收录内容：`officekit/` 包下的 `core.py`、`view.py`、`ops.py`、`batch.py`、`cli.py`、`importer.py`、`__init__.py`、`_version.py`（`mcp_server.py` 未收录，因为本项目不使用 MCP）。
- 使用方式：
  - `engine/inspect.py` 调用 `officekit.core.validate_document`、`officekit.view.view_stats`、`officekit.view.view_outline` 做统一文档检查；
  - 沿用其「`--json` 结构化输出 + 退出码 0/1/2」「原子 batch（临时副本 + 成功才替换原文件）」等设计思路，在 `engine/util.py` 的 `AtomicDir` / `AtomicBatch`、`cli.py`、`engine/workflow.py` 中扩展为整套流水线的原子回滚；
  - 兼容性修补：openpyxl 3.1 的只读工作表没有 `.dimensions` 属性，`officekit.view.view_outline` 在部分 `.xlsx` 上会抛异常，本项目在 `engine/inspect.py::_fallback_outline` 中提供了结构等价的兜底实现，未改动 `officekit/` 源码。

## 2. 参考了设计理念、未复制代码的项目

### iOfficeAI / OfficeCLI
- 参考点：面向自动化的 Office CLI 理念 —— 统一命令面、路径寻址、原子批量编辑、结构化 `--json` 输出；以及「蓝图重放（blueprint replay）」的确定性文档生成思路。
- 本项目 `engine/blueprint.py`（JSON 蓝图 → PPTX）与 `engine/workflow.py`（原子批处理 + 配方重放）是按该理念独立实现的 Python 版本，未使用其任何代码。
- 链接：https://github.com/iOfficeAI/OfficeCLI

### elapouya / python-docx-template (docxtpl)
- 参考点：在 Word 模板中用 Jinja2 语法（`{{ 变量 }}`、`{%tr for %}` 等）渲染填充。
- 本项目通过 `pip` 依赖调用 docxtpl 公开 API；当模板里出现非 Jinja 语法的 `{{...}}` 时自动退回自研的「保留 run 格式」替换器。
- 许可证：LGPL-2.1-only · 链接：https://github.com/elapouya/python-docx-template

## 3. 运行时依赖（通过 pip 安装，均未修改）

| 组件 | 版本（验证环境） | 许可证 | 用途 |
|---|---|---|---|
| python-docx (`scanny/python-docx`) | 1.2.0 | MIT | Word `.docx` 读写 |
| openpyxl | 3.1.5 | MIT | Excel `.xlsx` 读写、样式与报表 |
| python-pptx (`scanny/python-pptx`) | 1.0.2 | MIT | PowerPoint `.pptx` 读写 |
| Jinja2 | 3.1.6 | BSD-3-Clause | docxtpl 的模板引擎 |
| docxtpl (`elapouya/python-docx-template`) | 0.20.2 | LGPL-2.1-only | Word 模板 Jinja2 渲染 |
| docxcompose | 2.2.0 | MIT | Word 多文档合并（缺失时退回基础合并） |
| lxml | 6.1.3 | BSD-3-Clause | Office XML 处理 |
| Flask（含 Werkzeug / itsdangerous / Jinja2 / click / blinker） | 3.1.3 | BSD-3-Clause | 本地 Web 工作台 |
| Pillow | 13.0.0 | MIT-CMU (HPND) | 生成示例 Logo 图片（可选） |
| et-xmlfile | 2.0.0 | MIT | openpyxl 的 XML 写入依赖 |
| pypdf | 6.21.4 | BSD-3-Clause | PDF 合并 / 拆分抽页 / AES-256 加密解密 / 水印叠加（v1.1） |
| reportlab | 5.1.0 | BSD-3-Clause | PDF 中文水印透明叠加层生成（v1.1） |
| pdfplumber | 0.11.11 | MIT | PDF 逐页文字提取与表格识别（v1.1） |
| pdfminer.six | 20260107 | MIT | pdfplumber 的底层 PDF 解析依赖 |
| pypdfium2（含 PDFium） | 5.16.0 | Apache-2.0 / BSD-3-Clause（PDFium） | pdfplumber 的渲染依赖（本地动态库） |
| cryptography（pypdf AES 加密依赖） | 50.0.2 | Apache-2.0 / BSD-3-Clause | 为 PDF 提供 AES-256 加密（可选，缺失时回退 AES-128） |
| pytest（仅开发/测试） | 9.2.0 | MIT | 单元测试 |
| playwright（仅端到端验证） | 1.66.1 | Apache-2.0 | 无头 Chromium 界面验证（不随程序运行） |

## 4. 示例与文档中引用的开源资料

- `dream-zjk/officekit` README 中的 CLI 风格与 JSON 输出格式示例（MIT）。
- `iOfficeAI/OfficeCLI` 的蓝图/原子批量概念（仅理念参考）。

## 5. 字体与前端资源

- 界面不加载任何外部字体或 CDN；CSS 使用操作系统本地字体栈（PingFang SC / Microsoft YaHei 等）。
- 生成的 Office 文档内声明的中文字体为系统常见的 `Microsoft YaHei`（微软雅黑），在未安装该字体的系统上由 Office / LibreOffice 自动回退，不涉及字体文件分发。
- **内置开源中文字体（v1.1.1）**：随仓库与程序分发 [`assets/fonts/wqy-zenhei.ttc`](assets/fonts/wqy-zenhei.ttc)（WenQuanYi Zen Hei / 文泉驿正黑，约 17 MB），用于 PDF 中文水印，在没有任何系统 CJK 字体的 Windows / macOS / Linux 上也能稳定渲染并嵌入字形（PyInstaller 打包后位于 `_MEIPASS/assets/fonts/`）。
  - 版权：2007–2009 Qianqian Fang and The WenQuanYi Project Board of Trustees；1998–2004 Koanughi Un；1999–2004 Tsong-Min Wu, Tsong-Huey Wu；2005 Tsong-Min Wu, Tsong-Huey Wu and Edward G.J. Lee；2004 Firefly；2002–2008 M+ FONTS PROJECT。
  - 许可证：**GPL-2 with Font embedding exception and M+ FONTS License**。其中字体嵌入例外允许将本字体（或未修改部分）嵌入文档而不导致文档被 GPL 覆盖；本项目仅原样分发未修改的字体文件。
  - 许可原文：`assets/fonts/wqy-zenhei.LICENSE.txt`（Debian `fonts-wqy-zenhei` copyright 原文）与 `assets/fonts/GPL-2.txt`（GPLv2 全文）；上游项目：<http://wenq.org/>。
- PDF 中文水印（v1.1 起）：优先级为环境变量 `OAP_CJK_FONT` → 内置 `assets/fonts/wqy-zenhei.ttc` → 本机系统 CJK 字体（Linux：文泉驿 / Noto CJK，macOS：PingFang / STHeiti，Windows：微软雅黑 / 黑体 / 宋体）→ reportlab 内置 CID 字体 `STSong-Light`（不嵌入字形，由阅读器字体回退）。

## 6. 随 Release 安装包分发的便携版 LibreOffice（v1.1.1）

- Release 的三端安装包（Windows `.zip` / macOS `.zip`+`.dmg` / Linux `.tar.gz`）内包含从官方下载的便携版 LibreOffice（`vendor/libreoffice/` 或 `vendor/LibreOffice.app`），由 GitHub Actions 构建流水线下载官方发行包并解压/行政安装得到；**不进入 git 仓库**（`.gitignore` 已忽略 `vendor/`）。
- 版本：LibreOffice `26.2.7`（<https://download.documentfoundation.org/libreoffice/stable/>）。
- 许可证：Mozilla Public License Version 2.0（MPL-2.0），版权归 The Document Foundation 及贡献者所有；许可原文见 `vendor/libreoffice/LICENSE`（或冻结包内的 `LICENSE` / `NOTICE`）。
- 用途：让非技术用户无需安装任何环境，即可使用「Word / Excel / PPT → PDF 转换」；程序通过 `engine/convert.py` 以无头模式（`--headless --convert-to pdf`）调用。
- Linux 便携包另附少量从 Debian 官方仓库提取的运行时共享库（`vendor/libreoffice/lib/`，约 6 MB），用于在缺少这些库的精简 Linux 系统上也能运行 LibreOffice；各库版权与许可证见其各自开源许可（均为 LGPL-2.1 / MPL-2.0 / BSD-3-Clause / MIT / Apache-2.0 等兼容许可）。
