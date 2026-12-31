---
name: markdown-formatting
version: 0.1.0
description: "《通用 Markdown 排版规范》：跨格式通用的文档结构决策、元素规范与自查清单；作为所有格式重排的总规则。"
description_en: "Universal Markdown formatting spec: structure decisions, element rules and self-check list shared by every format."
---

# markdown-formatting：通用排版规范（跨格式总规则）

本 skill 是「排版大圣」的规则内核：**所有格式共用**的结构决策与元素规范；排版说明里的「依据」一律来自这里。完整规范见 `references/markdown.md`。

## 一、六条结构决策

1. **结论前置**：结论句、决策、风险放前面，说明与推导在后。
2. **唯一一级标题**：一层只用一个 H1 承载文档主题；章节用 H2，子节 H3，不跳级（`##` 不得直接到 `####`）。
3. **结论/要点列表化**：并列信息用列表；有序步骤用有序列表；任务清单用 `- [ ]`。
4. **一段一个意思**：段落简短（建议 ≤200 字）；长段按语义拆分，不整段加粗。
5. **表格规范**：必须有表头分隔行、各行列数一致；超宽时改写为列表。
6. **链接/邮箱/数字原样保留**：只改排版，不改任何数字、金额、日期、链接、邮箱与措辞。

## 二、元素分级

| 级别 | 元素 | 说明 |
| :--- | :--- | :--- |
| 通用 | 标题、段落、列表、表格、代码块、引用 | 任何宿主都能渲染 |
| 扩展 | 任务清单、表格对齐行、语言标注 | 主流渲染器支持 |
| 视平台 | emoji、高亮 `==…==`、提示块 | 简洁版一律不用；去掉或改为引用块 |

## 三、确定性检查（脚本可判）

`md.rules_check` 对应的 6 条：`md.single_h1`、`md.heading_levels`、`md.code_fence_closed`、`md.table_shape`、`md.paragraph_length`（提示）、`md.emoji_concise`（提示）。

## 四、怎么调用

编排入口与脚本都在 `../format-sage/scripts/cli.py`（共享执行器）：

- 抽结构与令牌基线：`python ../format-sage/scripts/cli.py extract <file.md>`
- 计划：`check-plan` / `apply --plan plan.json`（`content_path` 指向重排后 Markdown 全文）
- 自检：`verify --run <run_id>`（令牌保真 + 上述 6 条）

## 五、红线

只改排版不改内容；不新增观点、不删措辞；怀疑有错只写进待确认清单（引用原文）；输出永远另存，不覆盖原件。
