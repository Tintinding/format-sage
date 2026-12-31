---
name: pdf
version: 0.1.0
description: "PDF（文字型）同格式重排：读取结构、版面级重排、转图自检（客户端 workbuddy-pdf）。已启用（v0.1.1 基础能力）。"
description_en: "Reformat text-based PDFs: structure extraction, layout-level reflow, rasterized self-checks via bundled workbuddy-pdf. Script not enabled in this version."
---

# pdf：文字型 PDF 重排（本版未启用）

参考 `references/pdf.md`。

## 当前状态（2026-12-31）

**已启用（v0.1.1）**：`extract` 用 `workbuddy-pdf` 抽纯文本并解析；模型按通用规范写重排 Markdown（`content_path`）；`apply` 用文档引擎（`create_doc` + `doc_insert_markdown` + 统一样式/页边距）重建并 `save_file(output_format="pdf")` 导出 PDF；`verify` 用 `workbuddy-pdf` 抽文本查令牌保真，并把输出 PDF 转 PNG 逐页图。注意：`workbuddy-pdf` 在含中文的路径上会报 cannot read，脚本内部已先复制成 ASCII 临时路径。

## 红线

仅文字型 PDF（扫描件不支持）；只改版面不改文字；不重画图形；输出 `-重排`。
