# PDF 排版技术参考

| 项 | 内容 |
|:---|:---|
| 来源 | Anthropic 官方 skill `pdf`：<https://github.com/anthropics/skills/tree/main/skills/pdf>（SKILL.md，2026-12-31 拉取） |
| 许可 | Apache-2.0，详见 `NOTICE.md` |
| 说明 | 中译并压缩整理；上游文档偏“工具箱”，本项目重排只用“抽文本与表格、重建 PDF、回抽比对”三部分 |

## 一、读取与抽取

```python
from pypdf import PdfReader
reader = PdfReader("document.pdf")
print(len(reader.pages))                 # 页数
print(reader.metadata)                   # 标题/作者/主题等
```

- **按版面抽文本**（保留相对位置）：`pdfplumber` 的 `page.extract_text()`，按行读。
- **抽表格**：`pdfplumber` 的 `page.extract_tables()`，每张表是二维列表；要进 Excel 可拼 `pandas.DataFrame(table[1:], columns=table[0])`。
- **命令行**：`pdftotext -layout input.pdf output.txt`（按版面）、`pdftotext -f 1 -l 5`（限页）；`pdfimages -j input.pdf prefix` 抽图。
- **判断是否文字型**：任意一页 `extract_text()` 有实质文字即算文字型；整本抽不出文字即扫描件 → 本项目停止并提示，不做 OCR 重排。

## 二、生成 PDF

- **reportlab 画布**：`canvas.Canvas(path, pagesize=...)`，`drawString(x, y, text)` 从页面左下角算坐标；适合绝对定位简单页面。
- **reportlab 流式**：`SimpleDocTemplate` + `Paragraph` / `Spacer` / `PageBreak` 拼 `story`，`doc.build(story)`；标题用 `Paragraph(text, styles['Heading1'])` 之类，排版更接近文档流。
- **上下标**：绝不能用 Unicode 上下标字符（₀₁₂₃、⁰¹²³），内置字体无字形会变黑方块；在 `Paragraph` 里用 `<sub>` / `<super>` 标签，例如 `H<sub>2</sub>O`、`x<super>2</super>`。canvas 里只能手动调字号与坐标。
- 替代路线：先生成 HTML/CSS 再用无头浏览器打印成 PDF；上游 skill 未覆盖，本项目可选。

## 三、其他常用操作（参考）

| 需求 | 做法 |
|:---|:---|
| 合并 | `PdfWriter()` 逐个 `add_page`；或 `qpdf --empty --pages a.pdf b.pdf -- out.pdf` |
| 拆分 | 每页一个 `PdfWriter`；`qpdf in.pdf --pages . 1-5 -- out.pdf` |
| 旋转 | `page.rotate(90)` |
| 水印 | `PdfReader("wm.pdf").pages[0]` 后 `page.merge_page(watermark)` |
| 加解密 | `writer.encrypt("user", "owner")` / `qpdf --decrypt` |
| 填表单 | 见上游 `FORMS.md`（pypdf 表单模块或 pdf-lib） |
| 扫描件 OCR | `pdf2image.convert_from_path` 出图 + `pytesseract.image_to_string`（本项目不启用） |

## 四、本项目里怎么用

1. 判类型：`pypdf` 看页数；`pdfplumber` 试抽第一页文本；无文本层 → 判为扫描件，停止并说明不支持。
2. 抽结构：逐页 `extract_text()` 与 `extract_tables()`；按字号与位置推断标题层级只能作粗略推断，**不承诺还原原版式**。
3. 判决策：按 `markdown.md` 六段结构重新组织内容（结论前置、层级、列表化）。
4. 重建：reportlab（或 HTML→PDF）输出新 PDF；禁止 Unicode 上下标；页面尺寸与原文件一致。
5. 自检：`pdftotext` 把新 PDF 回抽成文本，与基线清单比对数字、日期、链接、专名，零丢失才算过；页数异常（多出空白页）要查。
