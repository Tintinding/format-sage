---
name: pptx
version: 0.1.0
description: "PowerPoint（.pptx）同格式重排：沿用 Anthropic 官方 pptx skill 的统一版式方法（母版/字号层级/页序/文本溢出）。已启用（v0.1.1 基础能力）。"
description_en: "Reformat .pptx with unified layout rules (master, font hierarchy, slide order, overflow). Script not enabled in this version."
---

# pptx：PowerPoint 重排（本版未启用）

方法与规范沿用 Anthropic 官方 pptx skill，参考 `references/pptx.md`（脱敏摘要）。

## 当前状态（2026-12-31）

**已启用（v0.1.1）**：`extract` 用 `slide_get_info` + `slide_get_page_info` 读页与形状文本；`apply` 支持 `default_font`（`slide_set_default_font`）、`shapes[]`（逐形状统一 `font_size` / `font_name` / `bold` / `italic` / `color`，`slide_set_text_property`）、`moves[]`（`slide_move_slide`，`from`/`to` 为当前页序索引）、`page_numbers`（`slide_add_page_number`）；`verify` 查令牌保真与页数未变。

## 红线

同格式进出；只改版式不改文案；不删除页面内容；不覆盖原件；输出 `-重排`。
