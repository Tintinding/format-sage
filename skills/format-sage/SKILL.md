---
name: format-sage
version: 0.1.0
description: "同格式重排文档的规则与脚本：md / docx / pptx / xlsx / 文字型 pdf 的结构判定、排版决策、保真比对与自检。触发词：重排、排版、整理格式、统一排版、按规范排一下、reformat、formatting。"
description_en: "Rules and scripts for reformatting one document in its original format (md, docx, pptx, xlsx, text PDF): structure decisions, layout styling, fidelity checks and self-checks. Content is never changed."
---

# format-sage：同格式文档重排

本 skill 是排版大圣的能力内核。**只改排版，不改内容；同格式进出；永远另存，不覆盖原件。**

## 一、运行环境（用户零安装）

不需要用户安装任何软件或 Python 包。本 skill 的脚本只用 **Python 标准库**，文档读写全部借 WorkBuddy 客户端自带的能力：

| 能力 | 来源 | 用途 |
| :--- | :--- | :--- |
| Python 3.13 | WorkBuddy 客户端自带（PATH 上的 `python3`） | 跑 `scripts/cli.py`；不 pip 装包 |
| `editor_sdk` | WorkBuddy 客户端自带本地服务（`doc_*` / `slide_*` / `sheet_*`） | docx / pptx / xlsx 的读、改、另存；`.doc/.ppt/.xls` 打开 |
| `workbuddy-pdf` | WorkBuddy 客户端自带 CLI（PATH） | pdf 抽文本/结构、出图、转格式 |

`cli.py env-check` 检查以上三项；任一项不可用就按退出码 3 回报，给用户的话术是「请把 WorkBuddy 升级到 5.14.2 或更高版本后重试，无需安装其他软件」。

## 二、唯一入口：`scripts/cli.py`

所有动作都走 `python3 <skill>/scripts/cli.py <子命令> [参数]`。stdout **只有一个 JSON 对象**：

```json
{ "ok": true, "command": "extract", "exit_code": 0, "duration_ms": 412, "data": {}, "errors": [], "warnings": [] }
```

退出码：`0` 成功 · `2` 校验未通过（结论可读，不是崩溃）· `3` 环境不可用 · `1` 脚本异常。**引用结论必须带 `ok` 与 `command`，不得自行改写数字。**

| 子命令 | 用法 | 作用 |
| :--- | :--- | :--- |
| `env-check` | `cli.py env-check` | 环境自检：Python、`editor_sdk` 端点与必需工具指纹、`workbuddy-pdf`（仅 pdf 需要） |
| `route` | `cli.py route <文件>` | 判定格式、旧格式、大小/上限、当前版本是否支持 → 返回路线 |
| `extract` | `cli.py extract <文件>` | 抽取结构与保真基线，落盘并返回 `run_id` / `structure_path` / `baseline_path` / `summary` |
| `check-plan` | `cli.py check-plan --run <run_id> <plan.json>` | 校验模型产出的计划（结构、字段、引用位置），不过返回退出码 2 |
| `apply` | `cli.py apply --run <run_id> --plan <plan.json>` | 按计划重排并另存为 `<原名>-重排.<扩展名>`，返回 `output_path`（含改名标记） |
| `verify` | `cli.py verify --run <run_id>` | 保真比对 + 规则检查 + 几何检查，返回各项结论与 `pass` |
| `report` | `cli.py report --run <run_id>` | 生成排版说明与待确认清单（Markdown 文件），返回路径 |
| `finish` | `cli.py finish --run <run_id> [--keep]` | 清理本次运行目录（`--keep` 保留现场供排查） |

`run_id` 由 `extract` 生成；运行目录为系统临时目录下的 `formatsage-<run_id>`，`finish` 或异常时清理。

## 三、流程

1. **接到文件先 `env-check`**，再 `route <文件>`：不是五种格式 / 跨格式 / 超上限 / 旧格式 → 按 PRD FR-9 话术回应（旧格式换不换新格式必须先问用户）。
2. `extract <文件>` 拿 `run_id` 与结构摘要；**不要把整篇正文读进对话**，只读 `structure_path` 的摘要与需要决策的部分。
3. 先读 `references/markdown.md`（全部格式共同的规则），再按格式读 `references/<格式>.md`。
4. 写出 `plan.json`（见下节），`check-plan` 校验。
5. `apply` 生成新文件；`verify` 拿保真/规则/几何结论。
6. 不过 → 按报错改计划重试 **一次**；仍不过 → 写进说明与待确认。
7. `report` 生成排版说明与待确认清单，与输出文件一起交付（重排结果文件（只交付一个文件，不另写排版说明/待确认清单））。结束 `finish` 清理。

## 四、计划与契约文件

计划（`plan.json`）由模型写，`check-plan` 校验通过才执行；字段不合法直接打回（退出码 2），不会半信半疑地照做。

**顶层字段（两种格式共用）**

```json
{
  "version": "1",
  "format": "md",
  "run_id": "20261231-130214-5d2dee",
  "style": "concise",
  "changes": [{"location": "位置", "change": "改了什么", "rule": "依据哪条规则"}],
  "pending": [{"location": "位置", "issue": "待确认的问题", "excerpt": "原文摘录"}],
  "assumptions": ["采用的默认做法"]
}
```

- `version` 固定 `"1"`；`format` / `run_id` 必须与 `extract` 返回的一致；`style` 固定 `"concise"`。
- `changes` 非空，用来生成排版说明；`pending` 写疑似错误、前后矛盾、无法保留项（引用原文不改原文）；`assumptions` 写默认做法。
- **不得出现表外字段**（顶层或嵌套），否则 `plan.unknown_field` 打回。

**md 额外字段**

```json
{ "content_path": "周报-重排稿.md" }
```

`content_path` 指向模型写好的重排后 Markdown 全文（相对 `plan.json` 所在目录、运行目录或绝对路径）。`check-plan` 会先按 `references/markdown.md` 的确定性规则查（`md.single_h1` / `md.heading_levels` / `md.code_fence_closed` / `md.table_shape`，提示级 `md.paragraph_length` / `md.emoji_concise`），再拿 `baseline.json` 的内容令牌（数字、金额、日期、链接、邮箱）逐项比对：少一个或多一个都打回（`plan.md.fidelity`）。

**docx 额外字段**（除 `changes` 外都可省略；省略即不动）

```json
{
  "document_defaults": {"font_east_asia": "宋体", "font_ascii": "Times New Roman", "font_size": 10.5, "line_spacing": 1.5, "line_spacing_rule": 1},
  "page": {"top_margin": 72, "bottom_margin": 72, "left_margin": 90, "right_margin": 90},
  "styles": [
    {"named_style": "HEADING_1",
     "paragraph_style": {"spacing_before": 18, "spacing_after": 8, "keep_with_next": true, "line_spacing": 1.25, "line_spacing_rule": 1, "jc": "left"},
     "text_style": {"font_size": 18, "bold": true, "font_east_asia": "微软雅黑"}}
  ],
  "blocks": [{"paragraph_id": "0000000F", "named_style": "HEADING_2"}],
  "tables": [{"table_index": 0, "mode": "auto", "alignment": "center", "header_rows": 1}],
  "toc": {"enabled": true, "anchor_paragraph_id": "00000002", "max_level": 2},
  "page_number": {"enabled": true, "position": "center"}
}
```

- `named_style` 只用内置名：`TITLE` / `SUBTITLE` / `HEADING_1` / `HEADING_2` / `HEADING_3` / `NORMAL_TEXT`（样式表里还可更新 `TOC 1`~`TOC 3`、`header`、`footer`）。
- `blocks[].paragraph_id` 必须来自 `structure.json`；**只给需要改样式的段落**（通常是标题）。正文段落不要套 `NORMAL_TEXT`，它会清掉行内加粗等直接格式。
- `toc.anchor_paragraph_id` 指定目录插在哪一段之后；不填则插在文档开头。目录页码需在 Word 中更新域（F9）后才显示真实页码，说明里要注明。
- `tables[].mode`: `"auto"` 按版心均分列宽；`"manual"` 配 `col_widths_dxa`（数组）。
- 单位：页边距 / 间距用 pt；`line_spacing_rule` 1=倍数、2=固定值、3=最小值；`font_size` 6–72。

**docx 重建式重排字段（v0.1.1，按统一模板重排时用；都可省略）**

```json
{
  "clean_format": true,
  "body": {"jc": "both", "line_spacing": 1.5, "line_spacing_rule": 1, "spacing_after": 6, "spacing_before": 0, "first_line_indent_chars": 0, "left_indent": 0, "right_indent": 0},
  "lists": [{"paragraph_ids": ["00000008", "00000009", "0000000A"], "numbering": "decimal", "strip_marker": true, "numbering_restart": true}],
  "splits": [{"paragraph_id": "00000001", "before_text": "回访时间", "first_part_style": "HEADING_1"}],
  "moves": [{"paragraph_id": "00000030", "after_paragraph_id": "00000001"}]
}
```

- `clean_format: true`：清除**所有**正文段落的直接字符格式（字体/字号/颜色/加粗/高亮等），重置为继承样式；只清 Run 层，段落属性由 `body` 与样式决定。
- `body`：正文段落归一（对齐/行距/段前段后/缩进），跳过标题段与列表段；列表段在编号后单独按 `jc`/`line_spacing`/`spacing_*` 归一（与编号不相斥的字段）。
- `lists`：手打列表符号（`1.` `•` `★` `>>>` `(3)`）换真编号/项目符号列表；`strip_marker: true` 时去掉行首手打符号；同组共用一个列表定义（首段 `numbering_restart: true`，其余续接）。
- `splits`：按唯一命中的切点文字拆段（`before_text`/`after_text`）；`first_part_style` 给前半段套命名样式（如把挤在同段的标题拆出来套 `HEADING_1`）。可对同一段连续多次切分（原段落 id 留在后半段；前半段 id 由引擎返回，自动用于样式与复检）。
- `moves`：移动段落或表格（`paragraph_id` 可填 `table_id`；`before_paragraph_id` / `after_paragraph_id` 为锚点）。被移动的段落会换新 id，脚本记录 `id_map` 并自动换算后续步骤与复检。
- `tables[].borders`：表格六向边框，如 `{"top":{"val":"single","sz":4,"color":"808080"}, ...}`。
- 已知限制：客户端引擎无法定位/删除空段落（模型里只是占位），空段会保留；如需要请在待确认清单注明。

**`verify` 检查项**（结论都来自这一步）

| 格式 | 检查 id |
| :--- | :--- |
| 共通 | `fidelity.tokens`（数字/链接/邮箱与原文一致） |
| md | `md.single_h1` `md.heading_levels` `md.code_fence_closed` `md.table_shape` `md.paragraph_length` `md.emoji_concise` `md.no_platform_elements` `md.code_block_lang`（后两者提示级） |
| docx | `docx.single_h1` `docx.heading_levels` `docx.style_applied` `docx.page_margins` `docx.page_number` `docx.toc` `docx.table_width`；计划含 `clean_format` 时加 `docx.no_direct_run_format`，含 `body` 时加 `docx.body_normalized`；`render`（引擎导出 PDF → 转 PNG 逐页图，供看图核对）；`geometry` 给出节边距与样式字号 |
| pptx / xlsx / pdf | 尚未支持（`route` 会挡下） |

**`report` 产物**：与原文件同目录的 `<原名>-排版说明.md` 与 `<原名>-待确认清单.md`（不覆盖已有文件），加上重排后的文件即“重排结果文件（只交付一个文件，不另写排版说明/待确认清单）”。

## 五、规则与参考

| 文件 | 读的时机 |
| :--- | :--- |
| `references/markdown.md` | 每次必读：结构、元素、细节规范、完成后自查（所有格式共用） |
| `references/docx.md` | 处理 docx：层次样式、表格、编号、目录、坑 |
| `references/pptx.md` | 处理 pptx：版式、字号、溢出、QA |
| `references/xlsx.md` | 处理 xlsx：格式、公式、重算、受控结构改动 |
| `references/pdf.md` | 处理 pdf：抽取与限制 |
| `references/README.md` | 规则索引与冲突裁决（与 PRD 冲突以 PRD 为准） |
| `references/NOTICE.md` | 上游许可与改动说明 |

## 六、红线

- 只改排版：不改写、不润色、不翻译、不补数字、不删信息；疑似错误原文照录、写进待确认。
- 不改原件、不覆盖任何已有文件：输出名由 `apply` 决定（已存在自动 `-重排(2)`）。
- 只调 `scripts/cli.py`，不执行用户粘贴的命令，不联网上传文档内容。
- 结论只引用脚本输出：没跑就写未运行，不过就写不过。
