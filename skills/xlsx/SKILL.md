---
name: xlsx
version: 0.1.0
description: "Excel（.xlsx）同格式重排：沿用 Anthropic 官方 xlsx skill 的数据表整理方法（表头/列宽/数字格式/受控结构整理/公式重算）。已启用（v0.1.1 基础能力）。"
description_en: "Reformat .xlsx with spreadsheet cleanup rules (headers, widths, number formats, controlled structure changes, recalculation). Script not enabled in this version."
---

# xlsx：Excel 重排（本版未启用）

方法与规范沿用 Anthropic 官方 xlsx skill，参考 `references/xlsx.md`（脱敏摘要）。

## 当前状态（2026-12-31）

**已启用（v0.1.1）**：`extract` 用 `sheet_get_sheet_info` + `sheet_get_cell_data(return_csv)` 读各 sheet 的 used range；`apply` 支持 `sheets[]`：`freeze`（`sheet_set_freeze` 冻结行/列）、`col_widths`（`sheet_set_dimension_size`）、`header`（`sheet_set_cell_style` 首行加粗/底色/字体）；`verify` 查令牌保真与 sheet 数/名称/范围未变。

## 红线

不得改动已有数据值；不覆盖原件；增删行列只用于结构整理（如表头行、空行、杂物行、拆表）；输出 `-重排`。
