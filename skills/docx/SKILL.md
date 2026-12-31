---
name: docx
version: 0.1.0
description: "Word（.docx）同格式重排：按统一模板重建式重排——清直接格式、统一标题/正文样式、真列表、表格边框列宽、目录页码，必要时拆段与移动段落。"
description_en: "Reformat .docx in place with a unified template: clear direct formatting, apply heading/body styles, real lists, table borders, TOC and page numbers."
---

# docx：按统一模板重排 Word 文档

方法沿用 Anthropic 官方 docx skill（统一模板、逐级定义样式、目录用内置标题级别、列表不手打符号、表格双宽度），**工具层换成 WorkBuddy 客户端自带的 `editor_sdk`**（零安装）。规范与坑清单见 `references/docx.md`。

## 一、做法（v0.1.1 重建式重排）

打开副本后按序执行（脚本 `formatsage/docx.py` 的 `apply_plan`）：

1. 文档默认样式、页边距（`doc_set_document_style` / `doc_modify_section`）
2. 更新内置命名样式：`HEADING_1/2/3`、`TOC 1`（逐级给字体、字号、加粗、段前后距、`keep_with_next`、中文 eastAsia 字体）
3. 移动段落/表格（`doc_apply_edit_plan` 的 `move_paragraph`）——重排章节、待办、结论
4. **清直接字符格式**（`doc_clear_format`）：清掉原文档的字体/字号/颜色/加粗/高亮等，全部继承样式
5. 拆段（`split_paragraph`）：把挤在同段的标题切出来、把超长段按语义切分
6. 段落套命名样式（`doc_apply_named_style`）
7. 正文归一（`doc_modify_paragraph`）：两端对齐、1.5 倍行距、段后 6pt、首行/左右缩进清零
8. 手打列表符号换真列表：`lists`（`strip_marker` 去符号 + Word 编号/项目符号，同组共享列表定义）
9. 表格：`mode=auto` 按版心均分、居中、首行跨页重复、`borders` 加边框
10. 目录（插在指定段后）、页脚页码、另存新文件

## 二、计划字段（`plan.json` 的 docx 部分）

`document_defaults` / `page` / `styles` / `blocks` / `tables` / `toc` / `page_number` +
**`clean_format` / `body` / `lists` / `splits` / `moves`**（示例与说明见 `../format-sage/SKILL.md` 第四节）。

## 三、自检（`verify`）

`fidelity.tokens`、`docx.single_h1`、`docx.heading_levels`、`docx.style_applied`、`docx.page_margins`、`docx.page_number`、`docx.toc`、`docx.table_width`；计划含 `clean_format` 时加 **`docx.no_direct_run_format`**（不允许残留直接字符格式），含 `body` 时加 **`docx.body_normalized`**；并导出 PDF 转 PNG 逐页图供目视核对。

## 四、已测边界

- 目录页码在 Word 中更新域（F9）前显示 `0`，说明里注明；
- 客户端引擎无法删除空段落（保留原样）；不能改表格行列次序；不能凭空新增标题文字——这些问题写进待确认清单；
- 引擎导出的 PDF 与 Office/WPS 渲染可能有差异，最终以人工打开为准。

## 五、红线

只改排版不改内容；原件只读；输出 `-重排`（重名递增 `(2)(3)`），永不覆盖；遇到批注/修订不保留并写明。
