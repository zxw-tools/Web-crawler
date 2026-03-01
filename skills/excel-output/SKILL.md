---
name: excel-output
description: Excel 报告输出技能。用于将网页抓取与归纳后的结构化数据写入多工作表 Excel（raw_data、summary、errors），便于交付、复核与后续分析。当用户要求导出 Excel 报告时使用。
---

# Excel Output

1. 创建输出目录并初始化 Excel writer。
2. 写入 `raw_data`：全量字段。
3. 写入 `summary`：核心字段（站点、状态、标题、长度、摘要）。
4. 写入 `errors`：仅失败记录（站点、URL、错误原因）。
5. 保证列名稳定，便于后续自动化处理。
