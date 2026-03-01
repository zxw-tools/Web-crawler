---
name: web-crawl
description: 网页数据抓取技能。用于从指定 URL 列表抓取 HTML 页面内容、抽取标题与正文、处理异常状态，并产出结构化原始数据记录（含时间、状态、错误信息）。当任务涉及批量网页采集或监控抓取时使用。
---

# Web Crawl

1. 读取 `config/sites.yaml` 的站点列表。
2. 对每个 URL 发起 HTTP 请求并设置超时与 User-Agent。
3. 按 `content_selectors` 优先级抽取正文，失败时回退到 `body`。
4. 记录抓取状态、异常原因、标题、正文长度。
5. 输出统一字段，供后续清洗与导出。
