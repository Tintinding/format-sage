# DOCX 排版技术参考

| 项 | 内容 |
|:---|:---|
| 来源 | Anthropic 官方 skill `docx`：<https://github.com/anthropics/skills/tree/main/skills/docx>（SKILL.md，2026-12-31 拉取） |
| 许可 | Apache-2.0，详见 `NOTICE.md` |
| 说明 | 中译并压缩整理，保留全部硬规则、数值与 API 名称；本项目只取“读取 / 新建 / 校验”三部分，编辑与批注部分留作参考 |

`.docx` 本质是一个装 XML 的 ZIP 包。按任务选路线：

| 任务 | 路线 |
|:---|:---|
| 读内容 | `pandoc -t markdown file.docx` → 拿到带层级的 Markdown |
| 新建（本项目重排主路线） | 写 `docx`（npm）脚本按模板重建，见下方“坑” |
| 编辑既有文件 | 解包 → 改 `word/document.xml` → 重打包（docx-js 打不开已有文件） |
| 读批注 / 修订 | 解包后看 `word/comments*.xml`、`w:ins` / `w:del` |

## 一、用 docx-js 新建的坑（逐条）

- 页面默认 A4；要 US Letter 设 `page: { size: { width: 12240, height: 15840 } }`（单位 DXA，1440 = 1 英寸）。
- 横向页：传纵向尺寸并设 `orientation: PageOrientation.LANDSCAPE`（库内部会交换宽高）。
- **表格要双宽度**：表格设 `columnWidths`，每个单元格再设 `width`，两者都用 `WidthType.DXA`（`PERCENTAGE` 在 Google Docs 会坏）；列宽之和等于表格宽度。
- 表格底纹用 `ShadingType.CLEAR`，绝不用 `SOLID`（会渲染成黑色块）。
- 列表：绝不手打 `•`，用 `numbering` 配置加 `LevelFormat.BULLET`。
- `ImageRun` 必须带 `type:`（`"png"`、`"jpg"` 等）。
- `PageBreak` 必须放在 `Paragraph` 里。
- 绝不用 `\n` 换行；拆成多个 `Paragraph`。
- **标题**：每个用到的级别都要在 `styles.default` 单独定义（`title`、`heading1`、`heading2`…），写法：
  `heading1: { run: { font: "Arial", size: 32, bold: true }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } }`
  （`size` 为半磅，32 = 16pt。）每级都必须自己给字体，`before`、`after` 即使为 0 也要写，还要 `keepNext`——内置样式这三样都是空的。
- 目录 TOC：标题必须用内置 `HeadingLevel.*`；自定义标题样式要设 `outlineLevel`，否则不进目录。
- 不要用表格当横线分隔，用段落底边框。
- 点线引导、同行右对齐：用 `PositionalTab`（`alignment: PositionalTabAlignment.RIGHT`、`leader: PositionalTabLeader.DOT`），不要手打点或空格。

## 二、生成后自检（必做）

```bash
zip -d output.docx '*/' >/dev/null || true   # 删 ZIP 的目录条目；云文档协作打开时会拒收
python scripts/office/soffice.py --headless --convert-to pdf output.docx
pdftoppm -jpeg -r 100 output.pdf page     # 生成 page-01.jpg ……，页码按总页数补零
```

然后逐张看图。Windows 本机调用改用 `soffice.com`（`soffice.exe` 会挂起）。

## 三、编辑既有文档（参考）

- 旧 `.doc` 先转：`python scripts/office/soffice.py --headless --convert-to docx file.doc`。
- 解包用 `zipfile.ZipFile(...).extractall(...)`，不用 `unzip`（会还原符号链接，外来 docx 不可信）。
- `python scripts/merge_runs.py unpacked/`：合并被拆碎的 run，让文本能被整段搜到。
- 改 `word/document.xml` 时**不要重排格式、不要 pretty-print**；改完 `(cd unpacked && rm -f ../out.docx && zip -XrDy ../out.docx .)`。
- `python scripts/office/validate.py out.docx --original doc.docx` 做 XSD 校验；`--auto-repair` 可修常见问题。
- Word 会把一句话拆成很多 `<w:r>`，所以肉眼可见的句子在 XML 里常常不是连续字符串。
- **修订（tracked changes）**：改写要包 `<w:ins>` / `<w:del>`（带 `w:id`、`w:author`、`w:date`），`<w:del>` 里的文字元素是 `<w:delText>`；删段落标记是在 `w:pPr/w:rPr` 放 `<w:del/>`（要排在 rPr 其它子元素前），再给每个 run 包 `<w:del>`。校验加 `--author`。`pandoc --track-changes=accept` 与 `accept_changes.py` 删除整段后可能留空段（表现为多一个空项目符号），要查 XML 确认。
- 批注要六类文件互相关联，用 `python scripts/comment.py`（目录模式或 `.docx` 直接模式）；脚本会打印 `<w:commentRangeStart>` / `<w:commentRangeEnd>` / `<w:commentReference>` 片段，需手动插进 `document.xml` 才可见。

## 四、依赖

`docx`（npm）· `pandoc` · LibreOffice（`soffice.com`）· `pdftoppm`（Poppler）

## 五、本项目里怎么用

1. 读：`pandoc -t markdown`；同时记录标题数、段落数、表格数做保真基线。
2. 判：结构决策按 `markdown.md` 的六段结构与元素分级。
3. 写：用 docx-js 按固定模板重建（样式常量写进脚本，不交给模型）；标题级别、表格双宽度、目录用内置级别，全部按上文避坑。
4. 验：转 PDF 出图看；需要时跑 `validate.py`。
5. 不就地改 `document.xml`；批注、修订、域默认不保留，重排前写进“无法保留项”。
