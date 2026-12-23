"""OfficeAutoPilot 核心引擎 —— 纯确定性、零 AI、完全本地运行。

模块划分：
- util       通用工具（原子暂存、ZIP、文件名清洗、取值格式化）
- textops    Word / PPT 段落级（保留 run 格式）文本替换与遍历
- inspect    统一检查与校验（大纲、统计、占位符、问题）
- batch_fill Excel/CSV 驱动的模板批量生成（docx / pptx / xlsx）
- excel_tools Excel 合并 / 拆分 / 清洗 / 分组汇总
- word_tools  Word 合并 / 批量替换 / 提取表格 / 提取图片
- ppt_tools   PPT 合并 / 批量替换 / 提取大纲
- blueprint   JSON 蓝图 → PPTX（确定性排版，多主题）
- workflow    JSON 批处理配方（原子执行，可回滚）
- convert     LibreOffice（soffice）可选 PDF 转换
- doctor      环境自检
- samples     中文业务示例文件生成器
- jobs        本地任务日志
"""

__version__ = "1.0.0"
APP_NAME = "OfficeAutoPilot"
APP_NAME_CN = "办公自动驾驶"
