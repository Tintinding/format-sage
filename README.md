<div align="center">
  <img src="expert/avatars/expert.png" width="120" alt="排版大圣 Format Sage" />

  <h1>排版大圣 · Format Sage</h1>

  <p><strong>只改排版，不改内容。</strong><br />WorkBuddy 上的文档排版重构专家：五类文档同格式重排，用户零额外安装。</p>

  <p>
    <img alt="WorkBuddy Expert" src="https://img.shields.io/badge/WorkBuddy-Expert-6E56CF?style=flat-square" />
    <img alt="Python 3.13" src="https://img.shields.io/badge/Python-3.13%20%C2%B7%20stdlib%20only-3776AB?style=flat-square&logo=python&logoColor=white" />
    <img alt="Zero install" src="https://img.shields.io/badge/runtime-zero%20extra%20installs-2E7D32?style=flat-square" />
    <img alt="Tests" src="https://img.shields.io/badge/tests-83%20passing-2E7D32?style=flat-square" />
    <img alt="Samples" src="https://img.shields.io/badge/samples-25%20%2F%2025-2E7D32?style=flat-square" />
    <img alt="Version" src="https://img.shields.io/badge/release-v0.1.4-0B7285?style=flat-square" />
  </p>
</div>

---

## 这是什么

给 AI 一份排版混乱的文档，它常常忍不住连内容一起改；给格式转换工具，它又只会“转”不会“判”。**排版大圣**补的是中间那一块——**判断哪里该重排，然后只动排版**。

你把一份 `.md` / `.docx` / `.pptx` / `.xlsx` / 文字型 `.pdf` 丢进 WorkBuddy，选中「排版大圣」，说一句“重排一下”，它会：

1. 读出结构与内容基线（数字、日期、金额、链接、邮箱）；
2. 按规范判断问题并生成 `plan.json`（改哪些标题级别、哪些样式、哪些列宽、哪些页序）；
3. 用 **WorkBuddy 客户端自带的本地文档引擎**执行计划，永远另存为 `<原名>-重排.<扩展名>`；
4. 自检（内容保真 / 结构 / 几何 / 转图）通过才交付，**只交回一份重排后的新文件**；
5. 改动处与待确认项在对话里用一两句话说明。

**它不做的事**：不做跨格式转换（如 docx→pdf）、不润色改写、不翻译、不写新文档、不做版式再设计、不对扫描件 PDF 做 OCR。

## 支持的五类文档

| 格式 | 重排做什么 | 自检门禁（`verify`，不过不交付） |
| :--- | :--- | :--- |
| **md** | 唯一 H1、层级不跳级、段落拆分、列表 / 表格 / 代码块规范 | 令牌保真、`md.single_h1`、`md.heading_levels`、`md.code_fence_closed`、`md.table_shape`、`md.paragraph_length`、`md.emoji_concise`、`md.no_platform_elements`、`md.code_block_lang` |
| **docx** | 重建式重排：清直接格式、统一标题 / 正文样式、正文归一、真编号列表、拆段、移动段落 / 表格、表格边框列宽、目录、页码 | 令牌保真、`docx.single_h1`、`docx.heading_levels`、`docx.style_applied`、`docx.heading_font_hierarchy`、`docx.page_margins`、`docx.page_number`、`docx.toc`、`docx.table_width`、`docx.no_direct_run_format`、`docx.body_normalized` + 转图 PNG |
| **pptx** | 统一字体字号、文本框适配版心（`fit_bounds`：0.5″ 边距、防重叠、收敛越界框）、页序调整、真实页码 | 令牌保真、`pptx.slide_count`、`pptx.no_placeholder`、`pptx.margins_and_bounds`、`pptx.no_overlap`、`pptx.min_font`、`pptx.visual_pages` |
| **xlsx** | 自动列宽、整表字体 / 垂直居中、表头样式、区域样式、受控增删行列、公式保留与重算 | 令牌保真、`xlsx.sheets`、`xlsx.formula_errors`、`xlsx.font_consistent` |
| **pdf** | 仅文字型：抽文本 → 按 Markdown 规范重排 → 引擎重建导出 PDF | 扫描件判定（无文本层直接拒绝）、令牌保真、`pdf.pages` + 转图 |

## 工作方式

```text
文件
 └─ route        识别格式 / 旧格式 / 上限
 └─ extract      读出结构 + 内容令牌基线（数字 / 链接 / 邮箱）
 └─ 模型          判断排版问题，写出 plan.json（改什么、依据哪条规则）
 └─ check-plan   契约校验 + 规则预检 + 令牌比对（不通过直接打回）
 └─ apply        客户端文档引擎执行计划 → <原名>-重排.<扩展名>
 └─ verify       保真 / 结构 / 几何 / 转图，全部通过才交付
 └─ report       只返回重排后的单个文件与改动 / 待确认摘要
```

几条硬约定：

- **模型只做判断，脚本负责执行与结论**：模型输出 `plan.json`，字段白名单校验、`paragraph_id` 存在性、切点唯一性、取值越界都会被 `check-plan` 拦下（退出码 2）；自检结论只引用脚本的真实输出。
- **内容保真**：`extract` 建立数字、金额、百分比、日期、链接、邮箱的令牌基线，重排前后逐项比对，少一个或多一个都打回；md 先剥离标题 / 列表序号等排版记号，避免把排版变化误判成内容变化。
- **永不覆盖**：原件只读；输出先写临时文件再落盘，目标已存在则依次命名为 `-重排(2)`、`-重排(3)`。
- **零额外安装**：运行期只用 WorkBuddy 客户端自带的 Python 3.13 标准库、`editor_sdk` 本地文档引擎与 `workbuddy-pdf` CLI；不依赖 pandoc、LibreOffice、Node 或任何 pip 包。
- **六段结构、结论前置、元素分级**：跨格式共用一套《通用 Markdown 排版规范》做结构决策。

## 安装与使用

**在 WorkBuddy 里使用（推荐）**

1. 到 [Releases](https://github.com/Tintinding/format-sage/releases) 下载最新的 `format-sage.zip`；
2. 在 WorkBuddy 专家中心 / 开发者后台导入或上传该 zip（标识 `format-sage`，分类 `06-ContentCreative`）；
3. 选中「排版大圣」，把文件拖进对话，说一句「重排一下」即可，或点一条推荐问法：
   - 重排这份文档，输出同格式的新文件，并附修改说明。
   - 按我的 Markdown 排版规范重排这份周报。
   - 把这份会议纪要排成可以直接打印的 docx。

**开发 / 调试（命令行）**

```bash
# 环境自检（Python、editor_sdk 工具指纹、workbuddy-pdf）
python skills/format-sage/scripts/cli.py env-check

# 抽取结构与基线
python skills/format-sage/scripts/cli.py extract /path/to/report.docx

# 模型写好 plan.json 后：校验 → 执行 → 自检 → 收口
python skills/format-sage/scripts/cli.py check-plan --run <run_id> plan.json
python skills/format-sage/scripts/cli.py apply --run <run_id> --plan plan.json
python skills/format-sage/scripts/cli.py verify --run <run_id>
python skills/format-sage/scripts/cli.py report --run <run_id>
python skills/format-sage/scripts/cli.py finish --run <run_id>
```

`cli.py` 是唯一入口，stdout 只输出一个 JSON 信封 `{ok, command, exit_code, duration_ms, data, errors, warnings}`；退出码 `0` 成功、`2` 校验未通过、`3` 环境能力不可用、`1` 脚本异常。每次运行在系统临时目录建 `formatsage-<run_id>`，`finish` 清理。

> 完整协议（`plan.json` 各格式字段、示例与说明）见 [`skills/format-sage/SKILL.md`](skills/format-sage/SKILL.md) 与五个格式 skill 的 `SKILL.md`、[`references/`](references/)。

## 仓库结构

```text
format-sage/
├─ expert/                        专家层源码
│  ├─ .codebuddy-plugin/plugin.json
│  ├─ agents/format-sage.md       人设 + 七步流程 + 输出规范
│  └─ avatars/expert.png          512×512 头像
├─ skills/                        6 个内嵌 skill
│  ├─ format-sage/                入口：SKILL.md + scripts/（cli.py + formatsage/ 14 个模块）
│  ├─ markdown-formatting/        通用 Markdown 排版规范
│  ├─ docx/  pptx/  xlsx/  pdf/   各含 SKILL.md 与对应规范分册
├─ references/                    五份规范唯一来源 + 来源与许可说明 + 上游 Apache-2.0 副本
├─ evals/samples/                 5 格式 × 5 类缺陷 = 25 份输入样本
├─ tests/                         unittest：专家包 / 样本 / CLI
├─ tools/                         publish_expert.py（校验 → 注册 → 打包）、样本生成与校验
└─ docs/                          PRD、技术栈、技术设计、开发进度、项目开发总结
```

## 25 份测试样本

`evals/samples/<format>/` 每格式 5 份，覆盖 5 类典型排版缺陷：

| 类别 | 文件名后缀 | 典型问题 |
| :--- | :--- | :--- |
| 基础 | `-plain` | 排版正确，验证“不该乱改” |
| 杂乱 | `-messy` | 标题用手动大字号 / 红字、超宽表格、手打列表符号、坏表格 |
| 倒序 | `-reversed` | 章节 / 待办倒序、结论埋在结尾、表格列倒置 |
| 不一致 | `-inconsistent` | 标题写法与层级混用、列表符号混用、中英文标点混用 |
| 密集 | `-dense` | 超长段落、无标题层级、数据挤成一段 |

```bash
# 全量自动化测试（83 条：专家包 15 + 样本 36 + CLI 32）
python -m unittest discover -s tests -v

# 25 份样本齐全校验
python tools/make_samples.py --check

# 专家包校验（不注册、不打包）
python tools/publish_expert.py --check-only

# 正式发布：同步到本机专家目录 → validate → register → package（dist/format-sage.zip）
python tools/publish_expert.py
```

实测记录（Windows，WorkBuddy 5.14.2，自带 Python 3.13）：25/25 样本通过现有验收门禁；`validate_expert.py` 零错误。

## 已知边界（如实说明）

- **docx**：客户端引擎无法删除空段落；不能调整表格行列次序；原文没有标题层级时不会凭空新增标题文字；目录页码在 Word 更新域（F9）前显示 `0`。
- **pptx**：`fit_bounds` 负责位置与重叠修复；页标题 36–44 / 章节 20–24 / 正文 14–16 的字号分层目前由计划指定，尚未自动识别层级；安全字体白名单未校验。
- **xlsx**：列宽 / 字体 / 数字格式 / 表头 / 行列操作已支持；补表头、杂物行、拆表等结构整理仍由模型判断后写进计划，不做自动改写。
- **md**：六段结构、结论前置等语义判断由模型负责，脚本只覆盖确定性规则与令牌保真。
- **pdf**：只支持有文本层的 PDF；引擎导出的 PDF 与 Office / WPS 渲染可能有差异，最终以人工打开确认。
- **平台**：仅在 Windows + WorkBuddy 5.14.2 上实测；macOS 未验证。把 `skills/` 复制给 Codex 等宿主时，只有 md 一路可独立使用，其余格式依赖客户端 `editor_sdk`。
- `evals/score.py` 基线评分与示例对话尚未提供。

## 文档

- [PRD（v0.7）](docs/PRD.md)：需求、验收、Q1–Q9 决策记录
- [技术栈（v0.2）](docs/技术栈.md)：零额外安装选型与 spike 实测
- [技术设计 · 专家包与 Skill](docs/技术设计-专家包与Skill.md)
- [开发进度](docs/开发进度.md) / [项目开发总结](docs/项目开发总结-2026-12-31.md)
- [AGENTS.md](AGENTS.md)：项目规则、命令与协作约定

## 来源与许可

- 四份格式规范（`references/docx.md`、`pptx.md`、`xlsx.md`、`pdf.md`）是对 [anthropics/skills](https://github.com/anthropics/skills) 对应 `SKILL.md` 的中译、删节与重排，按 **Apache License 2.0** 使用；许可副本见 [`references/LICENSE-APACHE-2.0.txt`](references/LICENSE-APACHE-2.0.txt)，改动说明见 [`references/NOTICE.md`](references/NOTICE.md)。
- `references/markdown.md` 来自作者自有的《通用 Markdown 排版规范》（`github.com/Tintinding/markdown-formatting`）。
- 工具层实现、脚本与专家配置为本项目原创。

## 参与

欢迎提 Issue 反馈重排效果或缺陷样本；提交 PR 前请先跑 `python -m unittest discover -s tests -v`。本项目遵循 [AGENTS.md](AGENTS.md) 中的开发约定（每次改动带测试与 Git 提交，交付前跑全量测试）。
