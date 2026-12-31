# 技术设计：专家包与内嵌 Skill（v0.1 落地部分）

| 项目 | 内容 |
| :--- | :--- |
| 项目编号 | DEV-007 |
| 文档版本 | v0.1（技术设计第二份：专家包/Agent MD/SKILL/契约/发布链路） |
| 日期 | 2026-12-31 |
| 状态 | 专家包骨架已落地并通过 `validate_expert.py`（零错误）；`scripts/cli.py` 的实现下一步做 |
| 依据 | `docs/PRD.md` v0.5、`docs/技术栈.md` v0.2、expert-manager v2.0 规范（5.14.2 缓存） |

## 结论

专家包与内嵌 skill 的**骨架已全部落地并能通过官方校验**：

- `expert/.codebuddy-plugin/plugin.json`（展示信息，按 PRD v0.5 定稿）
- `expert/agents/format-sage.md`（人设 + 七步流程 + 输出规范 + 注意事项）
- `expert/README.md`、`expert/avatars/expert.png`
- `skills/format-sage/SKILL.md`（能力入口、子命令表、红线）
- `tools/publish_expert.py`（同步 → validate → register → package）
- `tests/test_expert_package.py`（13 条合规测试，含真实 validator 跑通）

`skills/format-sage/scripts/` 尚未实现（下一步），SKILL.md 里已按约定写清入口与子命令。

## 一、目录清单与映射

```
仓库（source of truth）                       专家包（发布时生成）
expert/
  .codebuddy-plugin/plugin.json         →   .codebuddy-plugin/plugin.json
  agents/format-sage.md                 →   agents/format-sage.md
  avatars/expert.png                    →   avatars/expert.png
  README.md                             →   README.md
skills/format-sage/
  SKILL.md                              →   skills/format-sage/SKILL.md
  scripts/…                             →   skills/format-sage/scripts/…
  schemas/…（后续）                      →   skills/format-sage/schemas/…
references/（只维护仓库一份）             →   skills/format-sage/references/…
evals/                                   →   不上架（只在仓库）
tests/、tools/、docs/                     →   不上架
```

**命名修正（以校验脚本为准）**：PRD 4.1 写专家元数据目录为 `.workbuddy-plugin/plugin.json`，但 `validate_expert.py` 实际要求 `.codebuddy-plugin/plugin.json`（`init_expert.py` 也生成它；`register_expert.py` 两者都认、`package_expert.py` 只保留 `.codebuddy-plugin`）。本仓库与发布脚本统一用 `.codebuddy-plugin/plugin.json`；PRD 措辞建议后续同步（见「待对齐」）。

## 二、`plugin.json`

字段按 PRD 4.1 展示信息定稿逐项落值：`name/plugin/agentName = format-sage`、`expertType = agent`、`version = 0.1.0`、`displayName` 排版大圣 / Format Sage、`profession` 文档排版重构专家 / Document Reformatting Specialist、`displayDescription.zh` 49 字、3 个 tag、3 条 quickPrompts（第一条与 `defaultInitPrompt` 逐字相等）、`categoryId = 06-ContentCreative`、`avatar = avatars/expert.png`；`agents` 与 `skills` 声明 `./agents/format-sage.md`、`./skills/format-sage`；`author` 为 `{name: Tintin}`。

## 三、Agent MD（`agents/format-sage.md`）

- frontmatter：`name: format-sage`、英文 `description`（供宿主判断何时激活）、`displayName` / `profession`（中英）、`maxTurns: 50`、`skills: [format-sage]`；**不得出现 `tools` 字段**（校验器硬查）。
- 正文五段（按规范模板）：角色描述 → `## 核心能力`（4 条）→ `## 工作流程`（七步：识别 / 解析 / 决策 / 校验计划 / 渲染 / 自检 / 交付，含四个进度节点）→ `## 输出规范`（三件套、简洁版回复、如实报告、多轮只改对应项）→ `## 注意事项`（只改排版不改内容、必须先问的五类与提问纪律、不越界、不替用户拍板、只调 `scripts/cli.py`、不覆盖）。
- 流程里写死了每个子命令的调用形式（`python3 <skill>/scripts/cli.py …`），人设与脚本入口对齐，不留自由发挥空间。

## 四、`SKILL.md`

- frontmatter：`name: format-sage`、中英 description（含触发词）、version。
- 正文：环境前提（用户零安装：标准库 Python + 客户端 `editor_sdk` + `workbuddy-pdf`）→ 唯一入口 `scripts/cli.py` 与 JSON 信封、退出码 → 子命令表 → 流程 → 计划契约 → references 索引 → 红线。
- 子命令表（最终以实现为准）：`env-check`、`route`、`extract`、`check-plan`、`apply`、`verify`、`report`、`finish`。

## 五、`cli.py` 契约

- 唯一入口；stdout 只输出一个 JSON 信封：`{ok, command, exit_code, duration_ms, data, errors, warnings}`，诊断走 stderr。
- 退出码：`0` 成功；`2` 校验未通过；`3` 环境不可用（缺端点/缺必需工具/版本过旧）；`1` 异常。
- 运行上下文：`extract` 生成 `run_id`，运行目录是系统临时目录下的 `formatsage-<run_id>`（输入只读副本、结构、基线、计划、结果都在里面）；`finish` 或异常时清理。
- 各子命令 `data` 的主要字段：
  - `env-check` → `checks[]`（`name / required_for / ok / detail / hint`）
  - `route` → `format / legacy / supported / limits{max_bytes, max_pages…} / route`
  - `extract` → `run_id / structure_path / baseline_path / summary`
  - `check-plan` → `valid / errors[]`
  - `apply` → `output_path / renamed / changes_count`
  - `verify` → `pass / fidelity / rules / geometry`（每项带具体条目）
  - `report` → `report_path / pending_path`
  - `finish` → `cleaned`
- 输出命名不覆盖：`<原名>-重排.<扩展名>`，已存在依次尝试 `(2)`、`(3)`…；实际路径写进 `data.output_path` 与报告。

## 六、`plan.json` 契约（由模型写、脚本校验后执行）

- 公共顶层：`version: "1"`、`format`、`run_id`、`style`（固定 `"concise"`）、`changes: [{location, change, rule}]`（生成排版说明用）。
- md：`content_path`（模型写好的重排后 Markdown 全文文件）。
- docx：`blocks: [{index, role, named_style}]`、`sections: [{section_index, margins}]`、`toc: {enabled}`、`footer: {page_number}`、`tables: [{index, style}]`；`role` 取值 `title/heading1/heading2/heading3/body/list_item/quote/caption/table/other`。
- pptx / xlsx / pdf：随对应版本（v0.2 / v1.0）启用；v0.1 的 `route` 对未实现格式明确返回“尚未支持”，不静默通过。
- 校验方式：标准库手写轻量校验器（不引 jsonschema），只查字段存在、类型、枚举、范围与引用的块是否存在。

## 七、发布链路

`tools/publish_expert.py`（标准库，仓库 dev 脚本）：

1. 读 `expert/.codebuddy-plugin/plugin.json` 取 `name`；
2. 计算专家目录：`$WORKBUDDY_CONFIG_DIR/plugins/marketplaces/my-experts/plugins/<name>`（未设时 `~/.workbuddy/...`）；
3. `stage()`：清空目标目录后按第一节映射复制（跳过 `__pycache__`、`*.pyc`、`.gitkeep`）；
4. 自动发现最新 `skill-expert-manager/<版本>/scripts`（按版本号取最大，可 `--expert-manager` 指定）；
5. 依次 `validate_expert.py`（须零错误）→ `register_expert.py` → `package_expert.py <dest> dist/`；`--check-only` 只到 validate；任一失败立即中止。

实测（2026-12-31，临时 `WORKBUDDY_CONFIG_DIR`）：`--check-only` 同步 12 个文件，输出 `✅ Expert package is valid!`（零错误零警告）。

## 八、测试与 evals

- 已落：`tests/test_expert_package.py`（标准库 `unittest`）：plugin.json 字段与数量、展示信息与 49 字长度、Agent MD frontmatter（禁 `tools:`）与五段、SKILL.md 子命令表、头像 PNG 512×512 ≤500KB、以及**映射到临时专家目录后跑真实 `validate_expert.py`**。
- 待落（下一步随 `cli.py`）：单元测试（md 解析/校验、信封与退出码、计划校验器、端点解析假服务器）、端到端（真实 `editor_sdk`）、`evals/samples/{md,docx}/`（v0.1 共 6 份：3 md + 3 docx）、`evals/conversations/` 3 段 golden（标准重排 / 含糊先追问 / 自检未过或环境不可用如实报告）、`evals/score.py`、`evals/results/`。

## 九、待对齐（已完成）

已在 PRD v0.6（2026-12-31）对齐：

1. `.workbuddy-plugin/plugin.json` → 实际 `.codebuddy-plugin/plugin.json`；
2. FR-4 docx「读出内容后按统一模板重建」→「打开副本→套命名样式→另存」（语义等价、保真更好）；
3. FR-7 docx/pptx 自检 =「结构 + 几何 + 转图」（转图走引擎 `save_file(output_format="pdf")` 导出 PDF → `workbuddy-pdf -f png` 出图）；FR-9「依赖缺失」→「客户端能力不可用（升级提示）」。

## 十、v0.1 实现记录（2026-12-31 完成）

**spike 结论（WorkBuddy 5.14.2 Windows）**：自写标准库客户端直连 `POST http://127.0.0.1:<port>/mcp` + `Authorization: Bearer $EDITOR_SDK_TOKEN` 即可，无需官方 `document_access.py` 的 IPC 通道。实测通过：`create_doc`（异步，约 1 秒后就绪）→ `open_file(wait=true)`（`file_id` 即路径）→ `doc_set_document_style` / `doc_modify_section` / `doc_update_named_style`（含 `font_east_asia`）/ `doc_apply_named_style` / `doc_set_table_properties` / `doc_insert_toc` / `doc_set_page_number` → `save_file` 另存 → `save_file(output_format="pdf")` 导出 PDF → `workbuddy-pdf -f png` 出图；读用 `doc_python_get_model` + `doc_list_sections` + `doc_get_document_style` + `doc_list_tables`。

**落地文件**

| 文件 | 说明 |
| :--- | :--- |
| `skills/format-sage/scripts/cli.py` | 8 个子命令入口、JSON 信封、退出码 0/2/3/1、异常兜底 |
| `scripts/formatsage/common.py` | 错误与信封、唯一输出路径（不覆盖，递增序号）、内容令牌与保真比对 |
| `scripts/formatsage/runctx.py` | 运行目录 `formatsage-<run_id>`、meta、清理与过期清理 |
| `scripts/formatsage/edsdk.py` | 标准库 editor_sdk 客户端（端点发现、token、tools/call、错误分类） |
| `scripts/formatsage/envcheck.py` | Python / editor_sdk（350 工具、缺哪个）/ workbuddy-pdf；必需工具清单 |
| `scripts/formatsage/route.py` | 扩展名、旧格式、上限、v0.1 支持范围（md、docx） |
| `scripts/formatsage/md.py` | 轻量解析、6 条规则检查、抽取 |
| `scripts/formatsage/docx.py` | 读模型 / 结构 / 写计划（默认样式、页面、命名样式、段落样式、表格、目录、页码、另存）/ 导出 PDF / 几何数据 |
| `scripts/formatsage/planspec.py` | plan.json 契约校验（顶层白名单、字段类型、枚举、paragraph_id 存在性、表格序号、数值范围） |
| `scripts/formatsage/verify.py` | 保真 + 规则 + 几何 + 转图；md/docx 各自检查项 |
| `scripts/formatsage/report.py` | 排版说明 + 待确认清单（两个 md，不覆盖） |
| `tests/test_cli.py` | md 单元/端到端 + docx 端到端（editor_sdk 不可用自动 skip） |
| `tests/make_fixture.py` + `tests/fixtures/sample.docx` | 夹具生成脚本与样本（两个 H1、一张 3×3 表） |

**关键实现约定**

- 内容基线 = 数字（含金额/百分比/日期里的数字）、链接、邮箱的计数；md 额外剥离行首列表/标题序号（排版记号不算内容）。比 baseline 少一个或多一个都打回。
- docx 只给需要改样式的段落套命名样式（通常是标题）；正文不套 `NORMAL_TEXT`（套了会清掉行内加粗）。
- 输出一律 `unique_output_path`（`-重排`、`-重排(2)`…），原件只读；默认样式与页面走 `doc_set_document_style`，节边距走 `doc_modify_section`。
- 已知现象：`doc_insert_toc` 的目录页码在 Word 更新域前显示 `0`，说明里要注明；「未转图」不再出现——docx 已可转出 PNG。
- 转图检查只产出页面 PNG 与页数，溢出/截断/空页/重叠需模型看图或人工目视确认（如实写在说明里）。

**测试**：`python -m unittest discover -s tests` → 72 tests OK（含 13 条专家包合规测试与真实 validator）。docx 端到端会真实调 `editor_sdk`（约 10 秒/次）。

## 十一、下一步

1. `evals/`：v0.1 的 6 份样本（3 md + 3 docx）、3 段 golden conversations、`evals/score.py` 与基线结果；
2. 正式发布：`publish_expert.py`（validate → register → package）注册到专家中心，3 条推荐问法实测；
3. 人工验收：Word / WPS 打开重排后的 docx 无修复提示、目录更新域、样式面板核对；macOS 未验证；
4. v0.2：pptx + xlsx（`slide_*` / `sheet_*`，xlsx 受控结构整理 + `sheet_calculate_formulas` 重算）。
