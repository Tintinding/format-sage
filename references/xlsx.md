# XLSX 排版技术参考

| 项 | 内容 |
|:---|:---|
| 来源 | Anthropic 官方 skill `xlsx`：<https://github.com/anthropics/skills/tree/main/skills/xlsx>（SKILL.md，2026-12-31 拉取） |
| 许可 | Apache-2.0，详见 `NOTICE.md` |
| 说明 | 中译并压缩整理；本项目重排只用“读、调格式、受控结构整理、验”几类内容，财务模型一节仅作用户明确要求时的参考 |

| 任务 | 路线 |
|:---|:---|
| 新建或编辑（带公式、带格式） | `openpyxl`，见下方规则与坑 |
| 批量数据进出 | `pandas`（`read_excel` / `to_excel`） |
| 快速看一眼表 | `markitdown file.xlsx`：每张表一个 `## SheetName`，无单元格坐标，不能据此规划改动 |
| 读现有模型（公式 + 值） | `load_workbook` 读两遍（`data_only=True` 拿值，默认拿公式） |

> `openpyxl`、`pandas`、`markitdown` 为预装依赖，先直接 import，失败再安装。

## 一、每份输出的硬要求

- 全表使用专业字体（Arial、Times New Roman），除非用户另有要求。
- **公式零错误**：`recalc.py` 报 `errors_found` 就不许交付；唯一例外是 `not_computed` 里列出的（LibreOffice 不支持的函数或外部链接）。怀疑是原有错误，请用 `data_only=True` 读原文件该格自证。
- **写公式不写死结果**：`sheet['B10'] = '=SUM(B2:B9)'`，不写 Python 算出来的数值。
- 严格遵守用户给定的表名、列名、公式，不擅自重构。
- 每个假设与硬编码数字都要在读者看得到的地方说明（单元格批注或表旁说明），有出处就给真实来源。
- 给他人填写的表要有图例（标明哪些格可改）和一行示例值；被要求编辑的既有表不加示例行。
- **编辑既有文件时，一切以原文件约定为准**：先找输入格（通常用特定字色或填充标记），只改那里，不动既有公式。

## 二、重算（含公式时必须做）

`openpyxl` 写进去的公式没有缓存值，读者用 pandas / `data_only=True` 读到的是 `None`。

```bash
python scripts/recalc.py output.xlsx [超时秒数]   # 默认 30
```

LibreOffice 在副本上计算，只把结果写回你的文件；返回 JSON：`status`（`success` / `errors_found`）、`total_formulas`、`total_errors`、`error_summary`（每种错误最多列 100 个格，另有 `locations_truncated`）。**带 `error` 键的 JSON 表示根本没重算**（只有这种情况退出码非 0）。

- **重算干净只证明公式能算出数，不证明算对了**：区间错一位、引用错一行都会得到干净的错误结果。先写 2–3 条公式核对取到的值对不对，再铺开。
- `not_computed` 列出 LibreOffice 算不了的公式（缺函数或跨工作簿链接），这些格子里是旧值或空——要更早看到数就读原文件的 `data_only=True` 值，并保留公式；依赖它的公式会报 `#NAME?`，此时保留并告知用户。

## 三、能通过校验的公式写法

- 优先 2007 年以前的函数：`SUMIFS`、`INDEX`、`MATCH`、`IFERROR`、`SUMPRODUCT` 等，无需前缀。
- 六个 2007 后函数**必须加 `_xlfn.` 前缀**：`_xlfn.TEXTJOIN`、`_xlfn.CONCAT`、`_xlfn.IFS`、`_xlfn.SWITCH`、`_xlfn.MAXIFS`、`_xlfn.MINIFS`；不加会 `#NAME?`。
- **禁用**：`XLOOKUP`、`XMATCH`、`SORT`、`FILTER`、`UNIQUE`、`SEQUENCE`（LibreOffice 算不了，且 openpyxl 写的文件没有溢出元数据）；查用 `INDEX/MATCH`，排序、筛选、去重在 Python 里做。
- 少写一个右括号会报 `unbalanced brackets`；参数给少了不报（可能算出错值，Excel 打开时可能提示修复）。

## 四、openpyxl 的坑

- 读模型两遍才能同时拿到公式与值；用 `data_only=True` 读完再保存会把所有公式永久变成字面值。
- 刚用 openpyxl 写出的文件，`data_only=True` 读出来全是 `None`（先跑 `recalc.py`）。
- 合并单元格只写左上角锚点，其余格只读。
- `.xlsm` 要 `keep_vba=True`，否则丢宏。
- 带空格的工作表名在跨表引用里要加引号：`='Assumptions Inputs'!$B$5`，不加会 `#VALUE!`。
- 保存会丢文本框、形状、切片器；先查 `xl/drawings/` 里有没有 `<xdr:sp ` 与 `xl/slicers/` 部件，有就告知用户或直接改 XML。
- 格式写坏（如数字格式引号没闭合）、定义名以 `=` 开头、表头重复或为空——原样存下，Excel 打开时会提示修复。
- 部分加粗/斜体（富文本）只有 `load_workbook(rich_text=True)` 才保留，此时值类型是 `CellRichText` 而非 `str`。
- 每条新公式都要单独设 `number_format`，否则日期显示为 `45337`、百分比显示为 `0.3`。
- 每个新图表：`roundedCorners = False`、`legend` 与各 `title` 的 `overlay = False`；有坐标轴的（非饼图/圆环）设 `x_axis.delete = False`、`y_axis.delete = False`，否则 Excel 可能把标题图例画到图上或丢坐标轴。
- 用 `DateAxis` 时设 `chart.y_axis.crossAx = 500`。

## 五、财务模型约定（用户明确要求时用）

- 配色：硬编码输入与情景参数用蓝字（0,0,255）、公式黑字、跨表链接绿字（0,128,0）、跨文件链接红字（255,0,0）、关键假设与待填格黄底。
- 数字格式：货币 `$#,##0`（单位写在表头，如 `Revenue ($mm)`）；零显示为 `-`（`$#,##0;($#,##0);-`）；负数用括号；百分比 `0.0%` 且按分数存储（0.15 显示 15.0%）；估值倍数 `0.0x`；年份存文本（`"2024"`，不写 2,024）。
- 结构：每个假设独占带标签的格，公式引用它（`=B5*(1+$B$6)`，不写 `=B5*1.05`）；预测期公式保持一致；分母做零保护。

## 六、依赖

`openpyxl`、`pandas`、`markitdown`（pip）· LibreOffice（`soffice`；Windows 用 `soffice.com`）

## 七、本项目里怎么用

1. 读：`openpyxl` 两遍读取；记下各表行列数、表头、已有数字格式与列宽做基线。
2. 判：调格式 + 受控结构整理——字体、表头样式与冻结、列宽、数字格式、对齐、边框；允许删全空行/列、删重复表头行、拆列、加公式列、按独立表格拆表、表头归位（见 PRD FR-4.1，Q4 已确认允许）。**不得改任何有数据的单元格值与公式逻辑**；每处结构改动写进排版说明。
3. 写：改完先跑 `recalc.py`，错误数必须为 0；再抽 2–3 条公式核对引用；有数据的单元格逐格与原文比对，零丢失零改动。
4. 交付前确认：没有单元格显示为 `####` 或格式错乱，表头与冻结行正确，拆表后的“原表 → 新表”对应关系已写进说明。
