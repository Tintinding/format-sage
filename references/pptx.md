# PPTX 排版技术参考

| 项 | 内容 |
|:---|:---|
| 来源 | Anthropic 官方 skill `pptx`：<https://github.com/anthropics/skills/tree/main/skills/pptx>（SKILL.md，2026-12-31 拉取） |
| 许可 | Apache-2.0，详见 `NOTICE.md` |
| 说明 | 中译并压缩整理；本项目重排只用其中“读、判、排、验”四类内容，设计色板一节仅作了解 |

`.pptx` 本质是装 XML 的 ZIP 包。按任务选路线：

| 任务 | 路线 |
|:---|:---|
| 读内容 | `python scripts/slide_text.py deck.pptx`（每页标题、正文、表格、图表数据、图片 alt、备注）；看版式用 `python scripts/thumbnail.py deck.pptx <别名>` 出缩略图网格 |
| 新建 | 写 `pptxgenjs` 脚本（见下方坑），默认按“结构化 deck”方式建 |
| 编辑现有 / 套模板 | 解包 → 改 `ppt/slides/slideN.xml` → 重打包 |
| 旧 `.ppt` | 先 `soffice.py --headless --convert-to pptx`；`.potx` 解包打包方式相同，输出保留 `.potx` |

## 一、脚本清单（路径相对 skill 目录）

| 脚本 | 作用 |
|:---|:---|
| `scripts/slide_text.py deck.pptx` | 逐页抽文字、表格、图表数据（散点/气泡只出系列名）、图片 alt、备注，带 `<!-- Slide number: N -->` 标记 |
| `scripts/thumbnail.py deck.pptx [前缀]` | 带编号的每页缩略图网格，用来挑模板版式；**一定传第二个参数**，默认 `thumbnails` 会互相覆盖 |
| `scripts/add_slide.py unpacked/ slide2.xml [--after slideN.xml]` | 复制一页或一个版式（含打包所需的登记）；也支持 `deck.pptx` 加 `-o out.pptx`，**必须带 `-o`**，否则原文件被覆盖 |
| `scripts/clean.py unpacked/` | 删页、删素材、删关系后清理孤立部件；必须在 `<p:sldIdLst>` 定稿后跑 |
| `scripts/apply_theme.js` | Node 模块，把 `THEME` 的颜色写入主题；也支持命令行 `node scripts/apply_theme.js deck.pptx theme.json` |
| `scripts/office/validate.py deck.pptx [--original src.pptx]` | 结构校验（schema、关系、内容类型、图表、页面），每条失败都写明怎么改；套模板时传 `--original` |
| `scripts/office/soffice.py --headless --convert-to pdf deck.pptx` | LibreOffice 转换封装（本机 Windows 用 `soffice.com` 等效） |

## 二、pptxgenjs 的坑（逐条）

- 先设 `pres.layout` 再加页：默认 `LAYOUT_16x9` 是 10″ × 5.625″，不是 13.3″；坐标超界的元素会静默消失。`LAYOUT_WIDE` 是 13.3″ × 7.5″。
- 十六进制颜色**不写 `#`、不写 8 位**（`"FF0000"`）；写 `#FF0000` 或带透明度（`"00000020"`）会**损坏文件**。透明度用 `transparency: 0-100`（填充/图片）、`opacity: 0.0-1.0`（阴影），两者不可混用。
- pptxgenjs 会**原地改写选项对象**（首次使用转 EMU）；不要跨两次 `add*` 复用同一对象，每次新建。
- 阴影 `offset` 必须 ≥ 0，负值损坏文件；向上投影用 `angle: 270` 加正 offset。
- 字间距选项实际叫 `charSpacing`，`letterSpacing` 被忽略。
- 列表：每项 `bullet: true`，不要手打 `•`（会出现双符号）；数组里除最后一项外都设 `breakLine: true`；段间用 `paraSpaceAfter`，不用 `lineSpacing`。
- 一个 `new pptxgen()` 只对应一个输出文件。
- `rectRadius` 只对 `ROUNDED_RECTANGLE` 生效。
- 不支持渐变填充；要渐变就贴渐变图当背景。
- 没有 `placeholder` 的 `addText` 必须加 `isTextBox: true`（无障碍要求，否则读屏器读成“图形”）。
- 文本框有内边距：要对齐形状/线条/图标边缘就设 `margin: 0`。
- 备注用 `slide.addNotes("...")`，不要放进文本框。
- **图表尽量用原生** `addChart()`（组合图传 `{type, data, options}` 数组）；PowerPoint 没有的类型（桑基、网络、弦图）才用图片。
- 默认图表很素：要设 `showTitle` + `title`、`showValue: true` + `dataLabelPosition`、`chartColors`，并弱化坐标轴标签与网格线（`valGridLine: { color, size }`、`catGridLine: { style: "none" }`、单系列 `showLegend: false`）。
- 堆积柱/条形图 `dataLabelPosition` 只能是 `ctr` / `inEnd` / `inBase`，用 `outEnd` **损坏文件**。
- 组合图用次坐标轴时，`valAxes` 和 `catAxes` 两项都要给、各两条；少给会导致 PowerPoint 丢弃图表并报文件损坏。
- `writeFile()` 后跑 `validate.py deck.pptx`，在生成脚本里改，不要手改已打包的 XML。
- 不可重排 `<p:presentation>` 的子元素顺序（挪动会打不开）。
- 图标：`react-icons` → `renderToStaticMarkup` 得 SVG → `sharp` 光栅化到 ≥256px → `addImage({ data: "image/png;base64," + buf.toString("base64") })`，前缀必须有。
- `defineSlideMaster()` 实际创建的是 **slide layout（版式）**，不是 master；对用户说“版式”。
- `pres.company` 与 `defineSlideMaster()` 的 `title` **不做 XML 转义**（`&` 会坏），要写成 `&amp;`；其余标题、正文、对象名会自动转义。

### 结构化 deck（新建默认）

1. 先定主题：`THEME = { name, headFontFace, bodyFontFace, colors: { dk1, lt1, dk2, lt2, accent1…accent6, hlink, folHlink } }`；`pres.theme` 只收两种字体，之后不再处处指定字体（图表文字硬编码 Arial，用 `"+mn-lt"` 指正文、`"+mj-lt"` 指标题）。
2. 颜色一律用 `pres.SchemeColor`（`C.text1`/`C.text2` 即 `dk1`/`dk2`，`C.background1`/`C.background2` 即 `lt1`/`lt2`）；仅网格线、阴影、单系列条形图颜色等只能写十六进制，必须从 `THEME` 取。
3. 分节：`pres.addSection({ title })` 加在每节首页之前，每页 `addSlide` 带 `sectionTitle`，否则会落进“Default-N”杂节。
4. 每种页面框架一个版式（封面、章节页、标题页、图表+点评、表格页）；页脚、logo、页码放版式，不放单页。
5. 按名填充：`addSlide({ masterName, sectionTitle })` 后 `addText("…", { placeholder: "title" })` 不带坐标尺寸；拼错名字会静默失败。图片占位符只给 x/y，要另传 `w`/`h`；表格占位符要给 `w`（自翻页时还要 `x`、`y`、`autoPageSlideStartY`，见 `slide.newAutoPagedSlides`）。
6. 版式只是框架；卡片、图标、数字卡等仍在每页里用主题色拼装。
7. 写完 `await pres.writeFile(...)` 再 `await applyTheme(...)`，否则颜色是 Office 默认色。

## 三、编辑既有 deck / 模板（参考）

- 先 `thumbnail.py` 出网格认版式，再 `slide_text.py` 对内容。
- **结构性操作（增、删、调序）先做完，再改页内容**：`add_slide.py` 是整页复制；`clean.py` 会删掉不在 `<p:sldIdLst>` 里的页。
- 复制页不要手动拷贝文件，用 `add_slide.py`；复制的页与来源页**共用**图表 / SmartArt / 嵌入对象部件，改一处另一处会跟着变。
- `python-pptx` 三个做不到：复制页、保留格式地改 `text_frame.text`（要改 `run.text`）、读模板常用的 SVG/EMF 图。
- 模板里复用图标或图片：复制包含它的页或版式。
- 填充模板时：XML 变换用 `defusedxml.minidom`（`xml.etree` 会改写命名空间前缀毁文件）；模板槽位多于素材时，整组删除多余元素（图 + 文本框），再查有无孤立图形；一个 `<a:p>` 一个列表项，复制相邻 `<a:pPr>` 保留间距；项目符号继承版式，只改 `<a:buChar>`/`<a:buAutoNum>`/`<a:buNone>`；首尾带空格的 `<a:t>` 要 `xml:space="preserve"`。

## 四、内容与叙事规则（重排判断依据）

- 每页只讲**一个**观点；整份按主题逐条推进。
- 常见结构是金字塔：主结论置前 → 摘要预告各节 → 分节 → 结论与下一步。
- 结构服从规模：短 deck 不要引言和结论，长 deck 加过渡页。
- 明确用途：现场讲（可少字、多图）还是预读（自己讲清故事）；面向高管可少字，面向专家可密字，分析型多用图表。
- 现场演讲按每页 1.5–2 分钟估算页数。

## 五、版式与字号（硬规则）

**安全字体**（LibreOffice 预览与 Office 实际宽度一致）：Arial、Calibri、Cambria、Times New Roman、Courier New、Bookman Old Style、Century Schoolbook。
**预览不可靠的字体**：Georgia、Trebuchet MS、Impact、Arial Black、Garamond、Consolas、Palatino Linotype、Calibri Light；**绝不用 Aptos 作默认**。用户点名非安全字体时，容器多留约 10% 余量，不以其预览判断是否溢出。

| 元素 | 字号 |
|:---|:---|
| 页标题 | 36–44pt 加粗 |
| 章节标题 | 20–24pt 加粗 |
| 正文 | 14–16pt |
| 图注 | 10–12pt 弱化色 |

- 边距 ≥ 0.5″；内容块间距 0.3–0.5″ 并全篇统一；留白优先。
- 标题不漂浮：同类内容页标题位置、字号、对齐保持一致；图表标签各页一致；正文左对齐不居中。
- 每页要有视觉元素（图、图标、图表或形状），不要纯文字页；同一布局不要重复太多次；不要逐页忽好忽坏。
- **禁止**：标题下划线、装饰色条/侧边条/单侧边框（AI 味）、米色系默认背景（用白或品牌色）、低对比文字与图标、文字溢出版心、正文缩到 14pt 以下或图注 10pt 以下（到下限就删字、扩容器、分页）。
- 颜色：按主题选色，一个主色占 60–70% 视觉比重，加 1–2 个辅色与一个强调色；可选参考色板——Midnight Executive（1E2761 / CADCFC / FFFFFF）、Forest & Moss（2C5F2D / 97BC62 / F5F5F5）、Charcoal Minimal（36454F / F2F2F2 / 212121）、Teal Trust（028090 / 00A896 / 02C39A）、Coral Energy（F96167 / F9E795 / 2F3C7E）等。

## 六、QA（三道，必做）

1. **内容 QA**：`python scripts/slide_text.py output.pptx`，查丢字、错字、顺序；套过模板再查残留占位符 `grep -iE "\bx{3,}\b|lorem|ipsum|\bTODO|\[insert"`。
2. **文件 QA**：`python scripts/office/validate.py output.pptx [--original src.pptx]`；从模板来的一定带 `--original`。校验通过不等于文件完全没问题（如从模板删动画形状后要一并删 `<p:timing>`）。
3. **视觉 QA**：转图逐页看，重点查——文字溢出/被裁（最常见）、元素重叠、页脚与正文相撞、间距 < 0.3″、空白不均、边距 < 0.5″、列没对齐、低对比、模板装饰错位、文本框过窄、同类页标题高度不一致、单词或“数字+单位”被拆行、残留占位内容。

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide    # slide-1.jpg（<10 页）/ slide-01.jpg（10–99 页）/ slide-001.jpg（100+ 页）
```

改完要**重跑全部四条命令**再复看；只改了哪几页就只复看那几页。

## 七、依赖

`pptxgenjs`（npm）· `python-pptx`、`Pillow`、`defusedxml`、`lxml`（pip）· LibreOffice · `pdftoppm`

## 八、本项目里怎么用

1. 读：`slide_text.py` 拿每页文字与表格；`thumbnail.py` 看原版式与溢出情况。
2. 判：按第四、五节判断页内层级与字号；页数不变、不新增内容、不重画图表、不改主题色。
3. 写：优先走“解包改 XML / 按模板重建”两条路之一；新建用 pptxgenjs 按结构化 deck 写。
4. 验：内容 QA → 文件 QA → 视觉 QA，三道全过才算完。
