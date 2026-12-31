# AGENTS.md

本文件是当前项目的唯一规则来源，适用于 Codex、Claude Code、Cursor、GitHub Copilot、Gemini CLI、Aider、WorkBuddy 等编码 Agent。各工具差异只在入口文件里用一行引用指向本文件，不复制内容。

## 项目概况

- **项目编号**：`DEV-007`（用户于 2026-12-31 确认）
- **项目名称**：文档排版重构 Agent（工作目录 `C:/Users/tian_/Documents/文档排版重构agent`）
- **项目目标**：把自研「通用 Markdown 排版规范」skill（`github.com/Tintinding/markdown-formatting`，核心原则：只改排版不改内容、结论前置、元素按 通用/扩展/视平台 分级、完成后自查清单）与 Anthropic 官方文档类 skills（docx / pdf / pptx / xlsx）组合成一个 **WorkBuddy 专家（Agent 型智能体，内嵌一份通用 Skill）**：用户在 WorkBuddy 选中该专家，提供 docx / pptx / xlsx / pdf / md 文件，按同格式重排返回，只改排版不改内容；内嵌 Skill 目录可复制给 Codex 等宿主复用。需求见 `docs/PRD.md`（v0.5）。
- **当前状态**（2026-12-31）：`docs/PRD.md` **v0.7**（新增 §4.1.1 能力整合形态：5 个内嵌 skill，Anthropic 方法 + 客户端工具层）（Q1–Q9 拍板 + 对齐技术栈 v0.2：`.codebuddy-plugin`、FR-4 docx 套命名样式另存、FR-7 自检 = 结构 + 几何 + 转图、FR-9 客户端能力不可用）；展示信息定稿 `format-sage` / 排版大圣 / Format Sage / 文档排版重构专家（`06-ContentCreative`，`expert/avatars/expert.png`）；技术栈 `docs/技术栈.md` v0.2 零额外安装 + v0.2.1 spike 实测（客户端自带 Python 3.13、`editor_sdk` 直连 `POST 127.0.0.1:<port>/mcp` + Bearer token、`workbuddy-pdf`）；专家包骨架 + 25 份 evals 样本已就绪；**v0.1 脚本已实现并在真实样本上跑通**：`skills/format-sage/scripts/cli.py`（8 子命令）+ `formatsage/`（md + docx 端到端：抽取、计划校验、套命名样式、保真/规则/几何/转图自检、排版说明与待确认清单），`skills/` 已拆成 6 个 skill 目录（入口 `format-sage` + `markdown-formatting` + `docx`/`pptx`/`xlsx`/`pdf`），专家已发布注册并打包；`tests/test_cli.py` 32 条，全量 `python -m unittest discover -s tests -v` 共 83 条全过；docx 已按 v0.7 改为重建式重排（clean_format / body / lists / splits / moves，5 份样本 verify 全过）；正式发布已完成（`register_expert.py` 已注册、`dist/format-sage.zip` 319.5 KB）；pptx/xlsx/pdf 已启用基础重排（pptx：default_font/shapes/moves/page_numbers；xlsx：freeze/col_widths/header；pdf：Markdown 重排→引擎重建导出 PDF，中文路径已规避 workbuddy-pdf 的读取问题），三格式各 1 份样本实跑通过；尚缺 `evals/score.py`、示例对话、人工验收。
- **当前阶段**：① 项目规划（PRD v0.6 已确认）；③ 技术设计（已完成：技术栈 v0.2、专家包与 Skill 设计）；④ 开发准备（已完成：规则文件、专家包骨架、evals 样本）；⑤ 开发交付（进行中：v0.1 md + docx 脚本与测试已完成，下一步 evals 评分与示例对话 → 正式发布注册 → 人工验收）。

## 安装 / 构建 / 测试命令与验收方式

> 运行期零第三方依赖（只用 WorkBuddy 客户端自带 Python 3.13 标准库 + 客户端自带 `editor_sdk` / `workbuddy-pdf`）；开发期同样只用标准库，不装 pip 包。

| 项目 | 命令 / 标准 | 状态 |
| --- | --- | --- |
| 安装依赖 | 运行期：无（用户零安装，见 `docs/技术栈.md` v0.2）；开发期：无第三方包 | 已确定 |
| 构建 | 无构建步骤；发布 = `python tools/publish_expert.py`（同步 → `validate_expert.py` → `register_expert.py` → `package_expert.py`；`--check-only` 只校验） | 已确定 |
| 自动化测试 | `python -m unittest discover -s tests -v`（标准库 unittest，当前 83 条全过：专家包 15 + 36 样本 + cli 32；docx 用例在无 editor_sdk 时自动 skip）；样本齐全校验 `python tools/make_samples.py --check`；`evals/score.py` 与示例对话待补 | 部分就绪 |
| 验收方式 | 自动化测试全过 + `validate_expert.py` 零错误 + 涉及真实排版效果 / 文档打开效果的人工验收 | 进行中 |

**本机工具链（2026-12-31 实测）**

- WorkBuddy 5.14.2 自带：Python 3.13（PATH）、Node 22（PATH，本方案不用）、`editor_sdk` 本地文档引擎、`workbuddy-pdf` CLI
- pandoc / LibreOffice / Poppler 本机虽有，但**不属于**用户必装基线，本方案不依赖

## 开发阶段与进度提醒

### 项目从规划到迭代

| 大阶段 | 包含步骤 | 核心目标 |
| --- | --- | --- |
| ① 项目规划 | 立项、需求分析 | 明确做什么 |
| ② 产品设计 | 原型、UI/UX 设计 | 明确怎么使用 |
| ③ 技术设计 | 技术选型、架构设计 | 明确怎么实现 |
| ④ 开发准备 | 环境搭建、Agent 配置、任务拆解 | 让 AI 具备开发条件 |
| ⑤ 开发交付 | 编码、测试、审查、验收、发布 | 完成软件交付 |
| ⑥ 运营迭代 | 监控、维护、优化、版本升级 | 持续完善产品 |

小项目可以合并阶段，已有项目可以从实际进度开始。按项目需要记录每阶段的交付物、验收条件和完成证据；不适用的步骤写明理由，尚未验证的保持待确认。进入下一阶段前说明尚未解决的事项及影响。

### 每个开发任务的循环

1. 确定开发任务及完成标准。
2. Agent 分析任务，检查已有实现与约束。
3. 制定执行计划，说明改动范围与验证方式。
4. Agent 编写代码并补充相关测试。
5. 运行自动化测试，记录命令和实际结果；失败时修复并重测。
6. 安排独立 Agent 审查改动与测试；无法使用独立 Agent 时如实记录，由当前 Agent 自查并标记独立审查待完成。
7. 按风险进行人工验收。涉及真实设备体验、发布或无法自动验证的关键行为时，列出人工操作与通过标准；需要人工确认的事项保持待验收。
8. 更新文档并按第 5 节创建 Git 提交，记录提交哈希。未通过必要验证时如实保留状态。
9. 进入下一个开发任务，或在交付节点完成发布及阶段复盘。

### 如何提醒当前进度

- 在项目根目录的 `AGENTS.md` 中保留本节，并维护 `docs/开发进度.md`。已有等效进度文件时复用并在 `AGENTS.md` 中注明路径。
- 每次开始任务先读取进度文件，核对代码、测试或交付记录后，用中文简短告知用户当前阶段、任务步骤和下一步。每完成一个步骤、遇到阻塞或结束任务时更新进度文件，并在对话中同步提示。
- 阶段状态使用「未开始、进行中、已完成、待验收、受阻、不适用」。只凭实际证据标记完成；未运行的测试、未做的审查和未完成的人工验收分别记录。
- 记录当前任务、已完成步骤、下一步、阻塞或需要用户操作的事项，以及验证证据和更新时间。用户问进度时先读取并核对该文件；历史记录与实际情况冲突时说明差异。

进度文件格式：

```markdown
# 开发进度

更新时间：YYYY-MM-DD
当前阶段：⑤ 开发交付（进行中）
当前任务：填写任务名称
当前步骤：5. 自动化测试（进行中）
已完成：1–4，附计划或改动位置
验证证据：填写测试命令、结果或记录位置
下一步：测试通过后安排独立审查
待人工处理：无 / 写明操作和通过标准
阻塞事项：无 / 写明原因
```

对话提醒由 Agent 在执行任务时主动发送。关闭会话后不会自动提醒；下次打开项目时由 Agent 读取进度文件继续说明。需要定时通知时须另行配置通知工具。

## 通用规则

### 1. 先理解，再行动

- 开始前明确任务目标、约束、操作范围、必要假设和可检查的完成标准。
- 主动说明会影响结果的歧义、冲突、不确定性或更合适的方案。缺少影响执行的关键信息时，先请求澄清。可以依据现有证据作出合理判断时，说明假设并继续。
- 复杂任务按可独立验收的成果划分阶段，为每个阶段明确交付物和验收条件。

### 2. 简单优先

- 采用能可靠完成任务的最简单方案，优先复用项目已有的代码、工具和流程。
- 控制功能、文件、流程和架构的复杂度。以已确认的需求和必要的可靠性为依据作出设计决定。

### 3. 精准修改

- 只修改与任务直接相关的内容，遵循现有项目结构、代码风格和协作约定。
- 保留用户及其他协作者的改动。发现无关问题时，记录其位置和影响，留待单独处理。
- 清理本次改动产生的临时文件和冗余内容。提交前检查改动范围，确保每项改动都服务于当前任务。

### 4. 目标驱动与结果验证

- 每次改动都必须编写或更新相关测试，让测试覆盖本次改动影响的行为和需要防止的回归。
- 交付前运行项目要求的全部测试，并完成本次改动所需的检查和验收。以实际结果确认所有测试和验证均已通过。
- 未达到完成标准时，继续在任务范围内修正并重新验证。确实无法继续时，如实说明失败或未运行的项目、原因及影响，保留其真实状态。

### 5. 每次改动都创建 Git 提交

- 每次完成一项改动并通过验证后，在交付前创建对应的 Git commit。每个提交对应一个可说明、可追踪的改动单元。
- 提交只包含本次任务相关的代码、测试和文档。提交信息应说明具体改动及其目的，方便后续查找和回滚。
- 交付时报告提交哈希、主要改动和实际验证结果。若提交失败，说明原因和当前状态。

### 6. 达到验收节点时主动复盘

- 完成一个阶段并通过验收、交付一个可用版本，或解决并验证一个重大问题时，主动补写复盘，无需等待用户提醒。日常小改动只进工作区记忆，不写复盘。
- 优先使用项目已有的复盘文件。没有时，在首次达到复盘节点时创建 `docs/阶段复盘.md`，后续在同一文件中按日期、阶段或版本追加。已有同一阶段或同一问题的记录时，补充新增结果。
- 复盘只写结论层：交付成果、关键取舍及一句话理由、实际验证的版本与环境、结果与未测项、下次可复用的做法和适用条件，并附可追溯的文件、测试记录或提交哈希。
- 问题排查的完整过程写在 `.agent/memory/` 当天的文件里，复盘只引用日期文件，不重复叙述。写复盘前先补齐当天记录，保证每条结论都能追到过程。
- 将复盘纳入对应阶段的改动，在提交前完成记录和文档检查。阶段交付时附上复盘路径和本次提交哈希。
- 复盘保存在开发项目内。用户指定要摄入知识库的内容后，再按知识库规则整理。

### 7. 工作区记忆

- 在项目根目录维护 `.agent/memory/`：`MEMORY.md` 存长期有效的结论，`YYYY-MM-DD.md` 存当日过程，只追加不改写。首次使用先建 `MEMORY.md`，按「技术决定 / 约定与偏好 / 已知问题与坑」三节留空，日文件到第一次记录时再生成。
- 开始任务前先读 `MEMORY.md`；涉及历史决定、复发问题或上次未完成的事项时，再读最近 1–3 个日文件。与任务无关的小改动只读 `MEMORY.md`，不预读全部日志。
- 完成可验收改动并通过验证、做出技术选型或架构决定、解决非平凡问题、用户说明新的项目约定后，立即追加一条记录，不等用户提醒。
- 每条写清：做了什么、为什么这样选（含被排除的方案及理由）、执行的验证命令与实际结果、遗留项和未测项。缺项如实写明“未验证”。
- 到达阶段复盘节点时，先补齐当天记录，再写 `docs/阶段复盘.md`；复盘只引用日期文件，不复制过程内容。这里是过程细节的唯一存放处。
- 不记录密钥与个人信息、可直接从代码读出的内容、一次性搜索结果与报错原文、Git 提交清单。记忆不是第二个 CHANGELOG。
- 同一主题补充已有条目，不新建平行条目。多个会话、多个 Agent 同时工作时，写入前重读文件末尾，只追加，不覆盖他人记录；结论冲突时两条都留，标注时间、适用条件和待确认项。
- 单日文件超过约 200 行、`MEMORY.md` 超过约 8,000 字符时做蒸馏合并，不继续累加。超过 30 天的日文件把仍有效的结论并入 `MEMORY.md` 后再归档或删除。
- 记忆与代码或测试结果冲突时，以可实际验证的结果为准，并在当日记录中标注旧记忆已过时。
- 公开或分享用仓库把 `.agent/memory/` 加入 `.gitignore`；需要回溯判断依据的项目则随仓库提交。

## 各 Agent 的读取差异

规则只写一份 `AGENTS.md`，各工具按下面的方式指向它，不复制内容。路径以各工具官方文档为准，升级后自查一次。

| Agent | 读取方式 | 本项目的入口 |
| --- | --- | --- |
| Codex | 直接读根目录 `AGENTS.md`，并叠加子目录同名文件 | 无需额外配置 |
| Cursor | 项目 `AGENTS.md` + `.cursor/rules/*.mdc` | 无需额外配置 |
| GitHub Copilot | 读取仓库内 `AGENTS.md` 或 `.github/copilot-instructions.md` | 无需额外配置 |
| Gemini CLI | 需在 `.gemini/settings.json` 把 `context.fileName` 设为 `AGENTS.md` | `.gemini/settings.json` |
| Aider | 需在 `.aider.conf.yml` 写 `read: AGENTS.md` | `.aider.conf.yml` |
| Claude Code | 有 `CLAUDE.md` 时只读它，不读 `AGENTS.md` | `CLAUDE.md` 首行 `@AGENTS.md`，其下只放 Claude 专属差异 |
| WorkBuddy 等其他 Agent | 多数直接读根目录 `AGENTS.md` | 首次运行需确认实际加载了哪个文件 |

`.agent/memory/` 是普通目录，任何 Agent 都能读写，不绑定具体工具；同一项目换工具时记忆直接延续。

## 待确认项

- 项目正式名称。
- 交付形态（2026-12-31 用户确认，PRD v0.3）：**WorkBuddy 专家（Agent 型 / 智能体）+ 内嵌通用 Skill**；专家包按 WorkBuddy 专家开发规范（v2.0，expert-manager）创建到专家目录（`$WORKBUDDY_CONFIG_DIR/plugins/marketplaces/my-experts/plugins`，未设时 `~/.workbuddy/plugins/marketplaces/my-experts/plugins`），需 `validate_expert.py` → `register_expert.py` → `package_expert.py`；项目仓库是源码与开发资产所在地，发布时同步过去。内嵌 `skills/<name>/` 可复制给 Codex 作可选出口。PRD 第十节 Q1–Q9 已于 2026-12-31 拍板（旧格式支持重排但转新格式须先问用户；批注修订不保留；xlsx 允许受控增删行列/拆表；全部简洁版；上限 50 MB / 100 页）。2026-12-31 用户改为**公开仓库**：`github.com/Tintinding/format-sage`（public），`.agent/memory/` 已在公开前移除并加入 `.gitignore`。
- 专家展示信息（2026-12-31 定稿，PRD v0.5）：`name/agentName/plugin` = `format-sage`；中文名「排版大圣」/ 英文名 Format Sage；头衔「文档排版重构专家」/ Document Reformatting Specialist；中文描述 49 字；3 个标签（同格式重排 / 结构重整 / 排版规范）；3 条推荐问法（第一条为默认开场）；分类 `06-ContentCreative`；头像取用户提供的悟空图裁剪，存 `expert/avatars/expert.png`（512×512 PNG）。
- 技术栈、目录结构、安装 / 构建 / 测试的确定命令与验收标准。
- 公开或分享仓库：**公开**（2026-12-31 用户确认；`github.com/Tintinding/format-sage`，visibility=public）。`.agent/memory/` 已删除并加入 `.gitignore`，公开仓库不含内部记忆与临时产物。
- 本机文档工具（2026-12-31 核查）：`pandoc` 在 `C:\Users\tian_\AppData\Local\Pandoc\pandoc.exe`，LibreOffice 在 `C:\Program Files\LibreOffice\program\soffice.com`，poppler 在 WinGet 包目录 `oschwartz10612.Poppler...\poppler-26.09.0\Library\bin`；三者均未进入当前会话的 PATH，调用需绝对路径或新终端。
- `CLAUDE.md` 首行入口统一采用 `.agent` 模板规定的 `@AGENTS.md` 写法（原指令中的 `@//agents.md/` 写法无法被 Claude Code 解析为导入）。
