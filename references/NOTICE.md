# 来源、许可与改动说明

本目录五份参考文件来自两处来源：

| 文件 | 来源 | 许可 |
|:---|:---|:---|
| `markdown.md` | 用户自有《通用 Markdown 排版规则》（skill `markdown-formatting`，`github.com/Tintinding/markdown-formatting`） | 作者本人作品，随本项目使用 |
| `docx.md`、`pptx.md`、`xlsx.md`、`pdf.md` | Anthropic 官方仓库 `github.com/anthropics/skills` 下 `skills/docx`、`skills/pptx`、`skills/xlsx`、`skills/pdf` 的 `SKILL.md`（2026-12-31 拉取上游 `main` 分支） | Apache License 2.0（各 skill 目录内 `LICENSE.txt`） |

## 对上游内容的改动

按 Apache-2.0 第 4(b) 条声明：本项目的四份格式参考文件是对上游 `SKILL.md` 的**中译、删节与重排**，不是原文：

- 译为中文并压缩，删去与本项目无关的叙述与示例；
- 保留全部硬规则、数值阈值与 API 名称，按“读取 / 生成 / 校验 / 坑”重排章节；
- 每份末尾新增“本项目里怎么用”一节，属本项目原创内容；
- 上游原版以链接为准：<https://github.com/anthropics/skills>

上游许可副本已随仓库附带：`references/LICENSE-APACHE-2.0.txt`（取自 <https://github.com/anthropics/skills/blob/main/skills/docx/LICENSE.txt>，四个 skill 目录各有一份同文许可）。

## 同步记录

| 日期 | 说明 |
|:---|:---|
| 2026-12-31 | 首次建立；上游四个 `SKILL.md` 与本地 Markdown 规范收录 |
