# -*- coding: utf-8 -*-
"""evals/samples/ 下 25 份测试样本的完整性、合法性与缺陷特征测试。

纯标准库，不需要安装任何依赖，也不需要 Office / LibreOffice：
- 文件清单与命名：5 格式 × 5 缺陷 = 25 份；
- OOXML 合法性：ZIP 完整、XML 可解析、关键部件齐全；
- PDF 结构：文件头、xref、页数、文本层可解码；
- 每格式的 plain 样本确实「完全没有排版」；
- messy / reversed / inconsistent / dense 样本确实带有对应缺陷特征。

运行：python -m unittest discover -s tests -v
"""

from __future__ import annotations

import re
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
SAMPLES = REPO / "evals" / "samples"

FORMATS = ("md", "docx", "pptx", "xlsx", "pdf")
DEFECTS = ("plain", "messy", "reversed", "inconsistent", "dense")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

PPTX_W = 12192000
PPTX_H = 6858000


def sample(fmt: str, defect: str) -> Path:
    index = DEFECTS.index(defect) + 1
    return SAMPLES / fmt / f"{fmt}-{index:02d}-{defect}.{fmt}"


# ---------------------------------------------------------------------------
# 读取辅助
# ---------------------------------------------------------------------------


def read_zip_text(path: Path, name: str) -> str:
    with zipfile.ZipFile(path) as zf:
        return zf.read(name).decode("utf-8")


def docx_document_xml(path: Path) -> str:
    return read_zip_text(path, "word/document.xml")


def docx_texts(path: Path) -> list[str]:
    root = ET.fromstring(docx_document_xml(path).encode("utf-8"))
    return [t.text or "" for t in root.iter(f"{W}t")]


def pptx_slide_names(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as zf:
        names = [
            n for n in zf.namelist()
            if re.match(r"ppt/slides/slide\d+\.xml$", n)
        ]
    return sorted(names, key=lambda n: int(re.search(r"slide(\d+)", n).group(1)))


def pptx_slide_xmls(path: Path) -> list[str]:
    return [read_zip_text(path, n) for n in pptx_slide_names(path)]


def pptx_slide_texts(path: Path) -> list[list[str]]:
    pages = []
    for xml in pptx_slide_xmls(path):
        root = ET.fromstring(xml.encode("utf-8"))
        pages.append([t.text or "" for t in root.iter(f"{A}t")])
    return pages


def pptx_shape_boxes(slide_xmls: list[str]) -> list[tuple[int, int, int, int]]:
    """返回所有带 xfrm 的形状 (x, y, cx, cy)，单位 EMU。"""
    boxes = []
    for xml in slide_xmls:
        root = ET.fromstring(xml.encode("utf-8"))
        for sp in root.iter(f"{P}sp"):
            off = sp.find(f".//{A}off")
            ext = sp.find(f".//{A}ext")
            if off is not None and ext is not None:
                boxes.append(
                    (int(off.get("x")), int(off.get("y")),
                     int(ext.get("cx")), int(ext.get("cy")))
                )
    return boxes


def _overlap(a, b) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return ax < bx + bw and bx < ax + aw and ay < by + bh and by < ay + ah


def xlsx_sheet_xml(path: Path, index: int = 1) -> str:
    return read_zip_text(path, f"xl/worksheets/sheet{index}.xml")


def xlsx_sheet_cells(path: Path, index: int = 1) -> dict[str, ET.Element]:
    root = ET.fromstring(xlsx_sheet_xml(path, index).encode("utf-8"))
    return {c.get("r"): c for c in root.iter(f"{S}c")}


def xlsx_cell_text(cell: ET.Element | None) -> str | None:
    if cell is None:
        return None
    node = cell.find(f"{S}is/{S}t")
    return node.text if node is not None else None


def xlsx_workbook_sheets(path: Path) -> list[str]:
    root = ET.fromstring(read_zip_text(path, "xl/workbook.xml").encode("utf-8"))
    return [s.get("name") for s in root.iter(f"{S}sheet")]


def xlsx_texts(path: Path) -> list[str]:
    out: list[str] = []
    with zipfile.ZipFile(path) as zf:
        names = sorted(
            n for n in zf.namelist()
            if re.match(r"xl/worksheets/sheet\d+\.xml$", n)
        )
        for name in names:
            root = ET.fromstring(zf.read(name))
            out.extend(t.text or "" for t in root.iter(f"{S}t"))
    return out


def pdf_raw(path: Path) -> str:
    return path.read_bytes().decode("latin-1")


def pdf_text(path: Path) -> str:
    """解码内容流里的 Tj 文本（STSong 为 UTF-16BE 十六进制，Helvetica 为字面量）。"""
    raw = path.read_bytes()
    chunks: list[str] = []
    for m in re.finditer(rb"stream\n(.*?)\nendstream", raw, re.DOTALL):
        stream = m.group(1).decode("latin-1")
        for tok in re.finditer(r"<([0-9A-Fa-f]+)>\s*Tj|\(((?:\\.|[^\\()])*)\)\s*Tj", stream):
            if tok.group(1):
                chunks.append(bytes.fromhex(tok.group(1)).decode("utf-16-be"))
            else:
                chunks.append(tok.group(2))
    return "\n".join(chunks)


def sample_text(fmt: str, defect: str) -> str:
    path = sample(fmt, defect)
    if fmt == "md":
        return path.read_text(encoding="utf-8")
    if fmt == "docx":
        return "\n".join(docx_texts(path))
    if fmt == "pptx":
        return "\n".join("".join(t) for t in pptx_slide_texts(path))
    if fmt == "xlsx":
        return "\n".join(xlsx_texts(path))
    return pdf_text(path)


# ---------------------------------------------------------------------------
# 清单与命名
# ---------------------------------------------------------------------------


class TestSampleInventory(unittest.TestCase):
    def test_all_25_samples_exist_and_are_non_empty(self):
        for fmt in FORMATS:
            for defect in DEFECTS:
                path = sample(fmt, defect)
                self.assertTrue(path.is_file(), f"缺少样本 {path}")
                self.assertGreater(path.stat().st_size, 200, f"样本过小 {path}")

    def test_each_format_folder_has_exactly_five_files(self):
        for fmt in FORMATS:
            folder = SAMPLES / fmt
            self.assertTrue(folder.is_dir(), f"缺少目录 {folder}")
            files = sorted(p.name for p in folder.iterdir() if p.is_file())
            expected = [
                f"{fmt}-{i:02d}-{d}.{fmt}" for i, d in enumerate(DEFECTS, 1)
            ]
            self.assertEqual(files, expected, f"{fmt} 目录文件不符合预期")

    def test_samples_root_has_no_unexpected_files(self):
        allowed = set(FORMATS) | {"README.md"}
        names = {p.name for p in SAMPLES.iterdir()}
        self.assertEqual(names, allowed)

    def test_markdown_samples_are_utf8_without_bom(self):
        for defect in DEFECTS:
            raw = sample("md", defect).read_bytes()
            self.assertFalse(raw.startswith(b"\xef\xbb\xbf"))
            raw.decode("utf-8")

    def test_sample_contents_are_distinct(self):
        texts = [sample_text(fmt, defect) for fmt in FORMATS for defect in DEFECTS]
        self.assertEqual(len(set(texts)), 25, "存在内容完全相同的样本")


# ---------------------------------------------------------------------------
# 文件合法性
# ---------------------------------------------------------------------------


class TestOfficeValidity(unittest.TestCase):
    def test_docx_archives_open_and_xml_parses(self):
        for defect in DEFECTS:
            path = sample("docx", defect)
            with zipfile.ZipFile(path) as zf:
                self.assertIsNone(zf.testzip(), f"{path} ZIP 损坏")
                names = set(zf.namelist())
                for part in (
                    "[Content_Types].xml", "_rels/.rels", "word/document.xml",
                    "word/styles.xml", "word/_rels/document.xml.rels",
                ):
                    self.assertIn(part, names, f"{path.name} 缺少 {part}")
                for name in names:
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(zf.read(name))

    def test_pptx_archives_open_and_xml_parses(self):
        for defect in DEFECTS:
            path = sample("pptx", defect)
            with zipfile.ZipFile(path) as zf:
                self.assertIsNone(zf.testzip(), f"{path} ZIP 损坏")
                names = set(zf.namelist())
                for part in (
                    "[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml",
                    "ppt/slideMasters/slideMaster1.xml",
                    "ppt/slideLayouts/slideLayout1.xml",
                    "ppt/slideLayouts/slideLayout2.xml",
                    "ppt/theme/theme1.xml",
                ):
                    self.assertIn(part, names, f"{path.name} 缺少 {part}")
                for name in names:
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(zf.read(name))
                self.assertGreaterEqual(len(pptx_slide_names(path)), 3)

    def test_xlsx_archives_open_and_xml_parses(self):
        for defect in DEFECTS:
            path = sample("xlsx", defect)
            with zipfile.ZipFile(path) as zf:
                self.assertIsNone(zf.testzip(), f"{path} ZIP 损坏")
                names = set(zf.namelist())
                for part in (
                    "[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
                    "xl/styles.xml", "xl/worksheets/sheet1.xml",
                ):
                    self.assertIn(part, names, f"{path.name} 缺少 {part}")
                for name in names:
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(zf.read(name))

    def test_pdf_structure(self):
        for defect in DEFECTS:
            path = sample("pdf", defect)
            raw = path.read_bytes()
            self.assertTrue(raw.startswith(b"%PDF-1.4"), f"{path.name} 文件头不对")
            self.assertIn(b"%%EOF", raw[-64:], f"{path.name} 缺少 %%EOF")
            self.assertIn(b"xref", raw)
            self.assertIn(b"/Type /Catalog", raw)
            text = raw.decode("latin-1")
            pages = re.search(r"/Type /Pages /Kids \[([^\]]+)\] /Count (\d+)", text)
            self.assertIsNotNone(pages, f"{path.name} 缺少页面树")
            kids = pages.group(1).split()
            self.assertGreaterEqual(int(pages.group(2)), 1)
            self.assertEqual(len(kids), int(pages.group(2)) * 3)
            self.assertIn("STSong-Light", text)


# ---------------------------------------------------------------------------
# plain：完全无排版
# ---------------------------------------------------------------------------


class TestPlainSamples(unittest.TestCase):
    def test_md_plain_has_no_markdown_syntax(self):
        text = sample_text("md", "plain")
        for marker in ("#", "*", "`", ">", "|", "[", "]", "~", "="):
            self.assertNotIn(marker, text, f"md-01 不应出现 {marker!r}")
        self.assertNotRegex(text, r"(?m)^\s*[-+]\s")
        self.assertNotRegex(text, r"(?m)^\s*\d+\.\s")
        self.assertNotIn("\n\n", text)
        self.assertGreaterEqual(len(text), 350)

    def test_docx_plain_has_no_formatting(self):
        path = sample("docx", "plain")
        xml = docx_document_xml(path)
        for tag in ("<w:pPr", "<w:rPr", "<w:tbl", "<w:numPr", "w:pStyle",
                    "w:rStyle", "<w:jc", "<w:sz", "<w:color", "<w:b/>", "<w:i/>"):
            self.assertNotIn(tag, xml, f"docx-01 不应出现 {tag}")
        self.assertEqual(xml.count("<w:p>"), 2)
        texts = [t for t in docx_texts(path) if t.strip()]
        self.assertEqual(len(texts), 2)
        self.assertTrue(all(len(t) > 80 for t in texts))

    def test_pptx_plain_has_no_formatting_or_placeholders(self):
        path = sample("pptx", "plain")
        xmls = pptx_slide_xmls(path)
        self.assertEqual(len(xmls), 4)
        for xml in xmls:
            self.assertNotIn("<p:ph", xml)
            self.assertNotIn("buChar", xml)
            self.assertNotIn("buAutoNum", xml)
            self.assertNotIn("srgbClr", xml)
            self.assertNotIn("typeface", xml)
            self.assertNotIn('b="1"', xml)
            self.assertNotIn('i="1"', xml)
            self.assertEqual(xml.count("<p:sp>"), 1)
            self.assertEqual(set(re.findall(r'sz="(\d+)"', xml)), {"1200"})

    def test_xlsx_plain_has_no_styles_or_structure(self):
        path = sample("xlsx", "plain")
        sheet = xlsx_sheet_xml(path)
        self.assertNotIn(' s="', sheet)
        self.assertNotIn("<cols", sheet)
        self.assertNotIn("<mergeCells", sheet)
        self.assertNotIn("<pane", sheet)
        self.assertNotIn("<conditionalFormatting", sheet)
        styles = read_zip_text(path, "xl/styles.xml")
        self.assertRegex(styles, r'<cellXfs count="1">')
        # 纯数据仍有 2 个合计公式，用于重算测试
        self.assertEqual(sheet.count("<f>"), 2)
        self.assertIn("<f>SUM(D2:D11)</f>", sheet)

    def test_pdf_plain_has_single_font_size_and_no_drawing(self):
        raw = pdf_raw(sample("pdf", "plain"))
        self.assertEqual(set(re.findall(r"/F\d+ \d+ Tf", raw)), {"/F1 12 Tf"})
        self.assertEqual(
            set(re.findall(r"[\d.]+ [\d.]+ [\d.]+ rg", raw)),
            {"0.000 0.000 0.000 rg"},
        )
        self.assertNotIn(" l S", raw)
        self.assertNotIn(" re ", raw)
        self.assertNotIn("2 Tr", raw)


# ---------------------------------------------------------------------------
# messy：排版混乱
# ---------------------------------------------------------------------------


class TestMessySamples(unittest.TestCase):
    def test_md_messy_defects(self):
        text = sample_text("md", "messy")
        h1 = re.findall(r"(?m)^# (.+)$", text)
        self.assertGreaterEqual(len(h1), 3, "应有多个一级标题")
        self.assertRegex(text, r"(?m)^#### ", "应有标题层级跳跃")
        table_rows = [l for l in text.splitlines() if l.strip().startswith("|")]
        self.assertGreater(len({l.count("|") for l in table_rows}), 1, "表格列数应不齐")
        for mark in ("✅", "==", "• ", "1) ", "* ", "+ "):
            self.assertIn(mark, text)
        self.assertGreaterEqual(text.count("\n\n\n"), 1, "应有连续空行")
        self.assertGreater(max(len(l) for l in text.splitlines()), 100, "应有整段加粗长段")

    def test_docx_messy_defects(self):
        path = sample("docx", "messy")
        xml = docx_document_xml(path)
        sizes = set(re.findall(r'<w:sz w:val="(\d+)"', xml))
        self.assertGreaterEqual(len(sizes), 6, "字号种类应很多")
        colors = set(re.findall(r'<w:color w:val="([0-9A-F]{6})"', xml))
        self.assertGreaterEqual(len(colors), 4, "颜色应很多")
        self.assertIn("<w:tbl>", xml)
        self.assertNotIn("w:pStyle", xml, "标题应靠手动格式而非内置样式")
        self.assertIn("Comic Sans MS", xml)
        text = "\n".join(docx_texts(path))
        for mark in ("1. ", "• ", "★ ", ">>> "):
            self.assertIn(mark, text)
        self.assertIn("12000", xml, "表格总宽应超版心")

    def test_pptx_messy_defects(self):
        path = sample("pptx", "messy")
        xmls = pptx_slide_xmls(path)
        all_xml = "".join(xmls)
        sizes = set(re.findall(r'sz="(\d+)"', all_xml))
        self.assertGreaterEqual(len(sizes), 8, "字号种类应很多")
        colors = set(re.findall(r'<a:srgbClr val="([0-9A-F]{6})"', all_xml))
        self.assertGreaterEqual(len(colors), 6, "颜色应很多")
        boxes = pptx_shape_boxes(xmls)
        self.assertTrue(
            any(x + w > PPTX_W or y + h > PPTX_H for x, y, w, h in boxes),
            "应有文本框越出页面",
        )
        self.assertTrue(
            any(_overlap(a, b) for i, a in enumerate(boxes) for b in boxes[i + 1:]),
            "应有文本框重叠",
        )
        text = "\n".join("".join(t) for t in pptx_slide_texts(path))
        for mark in ("• ", "★ ", "1. ", "第 3 页"):
            self.assertIn(mark, text)

    def test_xlsx_messy_defects(self):
        path = sample("xlsx", "messy")
        self.assertEqual(xlsx_workbook_sheets(path), ["报销", "说明"])
        sheet = xlsx_sheet_xml(path)
        self.assertIn("<mergeCell ref=\"A1:G1\"/>", sheet)
        self.assertEqual(sheet.count("报销日期"), 2, "应有重复表头行")
        self.assertNotIn('<row r="8"', sheet, "应有整行空行")
        self.assertGreaterEqual(sheet.count(' s="'), 20)
        self.assertIn("<f>SUM(E5:E14)</f>", sheet)
        styles = read_zip_text(path, "xl/styles.xml")
        fonts = set(re.findall(r'<name val="([^"]+)"', styles))
        self.assertGreaterEqual(len(fonts), 4, "字体应混用")
        self.assertIn('formatCode="&quot;¥&quot;#,##0.00"', styles.replace("¥", "¥"))
        cells = xlsx_sheet_cells(path)
        self.assertEqual(xlsx_cell_text(cells["A1"]), "云杉科技 2026 年 12 月费用报销台账")
        self.assertEqual(xlsx_cell_text(cells["E6"]), "¥2,340.00", "金额列应混有文本")
        self.assertEqual(cells["E5"].get("t"), None, "金额列应混有数字")

    def test_pdf_messy_defects(self):
        path = sample("pdf", "messy")
        raw = pdf_raw(path)
        sizes = {int(x) for x in re.findall(r"/F\d+ (\d+) Tf", raw)}
        self.assertGreaterEqual(len(sizes), 6, "字号应混乱")
        colors = set(re.findall(r"[\d.]+ [\d.]+ [\d.]+ rg", raw))
        self.assertGreaterEqual(len(colors), 5, "颜色应混乱")
        self.assertIn("/F2", raw, "应混用 Helvetica")
        self.assertIn("/F3", raw, "应混用 Helvetica-Bold")
        self.assertIn(" re ", raw, "应有色块矩形")
        text = pdf_text(path)
        self.assertIn("第 3 页", text, "两页文档却写第 3 页")
        self.assertIn("860,000", text)


# ---------------------------------------------------------------------------
# reversed：段落 / 页序前后颠倒
# ---------------------------------------------------------------------------


class TestReversedSamples(unittest.TestCase):
    def test_md_reversed_section_order(self):
        text = sample_text("md", "reversed")
        order = ["六、后续行动", "五、遗留问题", "四、会议决议", "三、讨论要点", "二、会议信息", "一、会议背景"]
        positions = [text.index(s) for s in order]
        self.assertEqual(positions, sorted(positions), "章节应完全倒序")
        self.assertGreater(text.index("结论："), len(text) * 0.85, "结论应在最后")
        self.assertLess(text.index("5. 林晓"), text.index("1. 产品组"), "待办应倒序")

    def test_docx_reversed_section_and_table_order(self):
        path = sample("docx", "reversed")
        text = "\n".join(docx_texts(path))
        for first, second in (
            ("后续改进计划", "遗留问题"),
            ("遗留问题", "目标达成情况"),
            ("目标达成情况", "项目背景与目标"),
        ):
            self.assertLess(text.index(first), text.index(second), "章节应倒序")
        self.assertGreater(text.index("结论："), text.rindex("项目背景与目标"), "结论应在最后")
        root = ET.fromstring(docx_document_xml(path).encode("utf-8"))
        table = next(root.iter(f"{W}tbl"))
        rows = list(table.iter(f"{W}tr"))
        header = "".join(t.text or "" for t in rows[0].iter(f"{W}t"))
        self.assertIn("结余(元)", header)
        self.assertLess(header.index("结余(元)"), header.index("月份"), "列顺序应倒置")
        total_row = "".join(t.text or "" for t in rows[1].iter(f"{W}t"))
        self.assertIn("合计", total_row, "合计行应在最上")

    def test_pptx_reversed_slide_order(self):
        path = sample("pptx", "reversed")
        pages = pptx_slide_texts(path)
        titles = [page[0] for page in pages]
        self.assertEqual(
            titles,
            ["下一步与分工", "风险与依赖", "目标与范围", "项目背景", "云杉协作 2.5 项目启动会"],
            "页序应倒置：行动计划在最前、封面在最后",
        )
        self.assertIn("5 / 5", "".join(pages[0]))
        self.assertIn("1 / 5", "".join(pages[4]))

    def test_xlsx_reversed_sheet_and_row_order(self):
        path = sample("xlsx", "reversed")
        self.assertEqual(xlsx_workbook_sheets(path), ["明细", "汇总"], "汇总表应在最后")
        sheet = xlsx_sheet_xml(path, 1)
        self.assertIn("<f>SUM(A3:A14)</f>", sheet, "合计行应在最顶部")
        cells = xlsx_sheet_cells(path, 1)
        self.assertEqual(xlsx_cell_text(cells["D1"]), "全年合计")
        self.assertEqual(xlsx_cell_text(cells["D2"]), "月份", "月份列应在最后")
        self.assertEqual(xlsx_cell_text(cells["D3"]), "2026-12", "月份应倒序")
        self.assertEqual(xlsx_cell_text(cells["D14"]), "2026-01")
        self.assertEqual(xlsx_cell_text(cells["A2"]), "实际支出(元)")
        summary = xlsx_sheet_cells(path, 2)
        q_positions = [int(re.sub(r"\D", "", summary[f"A{r}"].find(f"{S}is/{S}t").text)) for r in range(4, 8)]
        self.assertEqual(q_positions, [4, 3, 2, 1], "季度应倒序")

    def test_pdf_reversed_page_order(self):
        text = pdf_text(sample("pdf", "reversed"))
        order = ["后续维护安排", "测试结果", "项目背景与目标"]
        positions = [text.index(s) for s in order]
        self.assertEqual(positions, sorted(positions), "页序应倒置")
        self.assertGreater(text.index("结论：项目通过验收"), text.index("项目背景与目标"))
        self.assertLess(text.index("3. 2027 年 3 月 31 日"), text.index("1. 2027 年 1 月 15 日"))


# ---------------------------------------------------------------------------
# inconsistent：风格不一致 / 层级跳跃
# ---------------------------------------------------------------------------


class TestInconsistentSamples(unittest.TestCase):
    def test_md_inconsistent_heading_styles_and_levels(self):
        text = sample_text("md", "inconsistent")
        for heading in ("## 1. 背景", "#### 2、目标", "#### 三 方案", "##### 4 风险",
                        "## 5. 回滚", "## 6、参考", "## 七 附录"):
            self.assertIn(heading, text, f"缺少混合写法的标题 {heading}")
        levels = [len(m.group(1)) for m in re.finditer(r"(?m)^(#{1,6}) ", text)]
        self.assertTrue(any(b - a >= 2 for a, b in zip(levels, levels[1:])), "应有标题跳级")
        self.assertIn("```\norder.cache.ttl", text, "代码块应无语言标注")
        self.assertIn("\n2.  读路径", text, "列表缩进应不一致")
        self.assertIn("\n3.   回填", text)
        self.assertIn("300ms 以内,并把", text, "应中英标点混用")

    def test_docx_inconsistent_heading_levels_and_direct_formatting(self):
        path = sample("docx", "inconsistent")
        xml = docx_document_xml(path)
        styles = re.findall(r'<w:pStyle w:val="(Heading\d)"/>', xml)
        self.assertIn("Heading1", styles)
        self.assertIn("Heading2", styles)
        self.assertIn("Heading3", styles)
        self.assertLess(styles.index("Heading2"), styles.index("Heading1", 1), "一级章节误用 Heading2")
        levels = [int(s[-1]) for s in styles]
        self.assertTrue(any(b - a >= 2 for a, b in zip(levels, levels[1:])), "应有标题跳级")
        self.assertIn('w:eastAsia="微软雅黑"', xml)
        self.assertIn('w:eastAsia="宋体"', xml)
        self.assertGreaterEqual(len(set(re.findall(r'<w:sz w:val="(\d+)"', xml))), 4)
        for line in ('w:line="276"', 'w:line="360"', 'w:line="480"'):
            self.assertIn(line, xml, "行距应不统一")
        text = "\n".join(docx_texts(path))
        for mark in ("1. 年假", "• 事假", "(3) 婚假"):
            self.assertIn(mark, text)

    def test_pptx_inconsistent_title_styles(self):
        path = sample("pptx", "inconsistent")
        xmls = pptx_slide_xmls(path)
        all_xml = "".join(xmls)
        title_sizes = {re.search(r'sz="(\d+)"', xml).group(1) for xml in xmls}
        self.assertGreaterEqual(len(title_sizes), 4, "同类页标题字号应不一致")
        for align in ('algn="l"', 'algn="ctr"', 'algn="r"'):
            self.assertIn(align, all_xml, "对齐方式应混用")
        fonts = set(re.findall(r'typeface="([^"]+)"', all_xml))
        self.assertGreaterEqual(len(fonts), 4, "字体应混用")
        text = "\n".join("".join(t) for t in pptx_slide_texts(path))
        for mark in ("- 密码长度", "• 不点击", "1. 发现安全事件"):
            self.assertIn(mark, text, "项目符号写法应不统一")

    def test_xlsx_inconsistent_formats(self):
        path = sample("xlsx", "inconsistent")
        texts = xlsx_texts(path)
        for date_text in ("2026/1/5", "2026-01-05", "1月5日", "Jan-05", "2026年1月12日"):
            self.assertIn(date_text, texts, f"缺少混合日期写法 {date_text}")
        for ratio_text in ("32%", "12.7 %"):
            self.assertIn(ratio_text, texts)
        styles = read_zip_text(path, "xl/styles.xml")
        fonts = set(re.findall(r'<name val="([^"]+)"', styles))
        self.assertTrue({"Arial", "宋体"} <= fonts, "字体应混用")
        codes = set(re.findall(r'formatCode="([^"]+)"', styles))
        self.assertTrue({"0.0%", "0.00%"} <= codes, "百分比格式应不统一")
        cells = xlsx_sheet_cells(path)
        self.assertEqual(xlsx_cell_text(cells["A1"]), "姓名")
        self.assertEqual(xlsx_cell_text(cells["D1"]), "hour_rate", "表头命名风格应不统一")
        self.assertNotEqual(cells["C1"].get("s"), cells["E1"].get("s"), "表头样式应不一致")

    def test_pdf_inconsistent_fonts_and_sizes(self):
        path = sample("pdf", "inconsistent")
        raw = pdf_raw(path)
        sizes = {int(x) for x in re.findall(r"/F\d+ (\d+) Tf", raw)}
        self.assertGreaterEqual(len(sizes), 6, "字号应不统一")
        fonts = set(re.findall(r"/(F\d) \d+ Tf", raw))
        self.assertGreaterEqual(len(fonts), 3, "字体应混用")
        text = pdf_text(path)
        for mark in ("一、工作时间", "1. 打卡规则", "1）请假类型", "A. 审批流程", "2) 出差考勤"):
            self.assertIn(mark, text, "编号格式应混用")
        self.assertIn("Employee Handbook 2027", text)
        self.assertIn("Attendance Policy", text)
        xs = {round(float(x)) for x in re.findall(r"1 0 0 1 ([\d.]+) [\d.]+ Tm", raw)}
        self.assertGreaterEqual(len(xs), 4, "页边距 / 缩进应不统一")


# ---------------------------------------------------------------------------
# dense：信息堆砌、无结构
# ---------------------------------------------------------------------------


class TestDenseSamples(unittest.TestCase):
    def test_md_dense_single_block(self):
        text = sample_text("md", "dense")
        self.assertEqual(len(re.findall(r"(?m)^# ", text)), 1)
        self.assertNotRegex(text, r"(?m)^## ")
        self.assertNotRegex(text, r"(?m)^\s*[-*+] ")
        self.assertNotIn("\n\n", text)
        self.assertIn("[ ] 把访谈原始记录", text, "任务清单应为裸文本而非 - [ ]")
        self.assertGreater(max(len(l) for l in text.splitlines()), 600, "应是一段到底")
        self.assertGreaterEqual(text.count("1,280"), 2, "信息应重复")

    def test_docx_dense_few_long_paragraphs(self):
        path = sample("docx", "dense")
        xml = docx_document_xml(path)
        self.assertNotIn("w:pStyle", xml, "不应使用标题样式")
        self.assertNotIn("<w:numPr", xml, "不应有列表")
        texts = [t for t in docx_texts(path) if t.strip()]
        self.assertTrue(any(len(t) > 200 for t in texts), "应有超长段落")
        self.assertIn("<w:tbl>", xml)
        root = ET.fromstring(xml.encode("utf-8"))
        table = next(root.iter(f"{W}tbl"))
        self.assertEqual(len(list(table.iter(f"{W}b"))), 0, "表格应无表头样式")
        self.assertIn('<w:tblW w:w="11000" w:type="dxa"/>', xml, "表格应超版心")

    def test_pptx_dense_full_text_no_placeholders(self):
        path = sample("pptx", "dense")
        xmls = pptx_slide_xmls(path)
        self.assertEqual(len(xmls), 3)
        for xml in xmls:
            self.assertNotIn("<p:ph", xml)
            self.assertEqual(xml.count("<p:sp>"), 1, "每页应只有一个巨型文本框")
            self.assertEqual(set(re.findall(r'sz="(\d+)"', xml)), {"1100"})
        boxes = pptx_shape_boxes(xmls)
        self.assertTrue(any(w < 400 * 12700 for _, _, w, _ in boxes), "应有窄文本框导致溢出")
        texts = ["".join(t) for t in pptx_slide_texts(path)]
        self.assertTrue(any(len(t) > 250 for t in texts), "每页应塞入大段散文")

    def test_xlsx_dense_multiple_tables_and_noise(self):
        path = sample("xlsx", "dense")
        self.assertEqual(xlsx_workbook_sheets(path), ["报价对比"])
        sheet = xlsx_sheet_xml(path, 1)
        texts = xlsx_texts(path)
        self.assertGreaterEqual(texts.count("供应商"), 2, "应有两个独立表格")
        self.assertTrue(any("制表：周远" in t for t in texts), "应有杂物行")
        self.assertTrue(any("注：以上含税" in t for t in texts))
        self.assertTrue(any(len(t) > 100 for t in texts), "应有大段说明文字")
        self.assertIn("<f>SUM(B5:B7)</f>", sheet)
        self.assertNotIn("<cols", sheet)
        self.assertNotIn("<pane", sheet)
        styles = read_zip_text(path, "xl/styles.xml")
        self.assertEqual(styles.count("<b/>"), 0, "应无表头样式")
        cells = xlsx_sheet_cells(path)
        self.assertNotIn("E4", cells, "联系人列应缺表头")
        self.assertIn("021-5550-6677", xlsx_cell_text(cells["E5"]), "混合列应含电话")

    def test_pdf_dense_small_font_many_lines(self):
        path = sample("pdf", "dense")
        raw = pdf_raw(path)
        sizes = {int(x) for x in re.findall(r"/F\d+ (\d+) Tf", raw)}
        self.assertEqual(sizes, {9}, "全文应统一 9pt 小字")
        text = pdf_text(path)
        lines = [l for l in text.splitlines() if l.strip()]
        self.assertGreater(len(lines), 20)
        self.assertEqual(raw.count(" Tf "), len(lines), "应无标题层级 / 无空行")
        self.assertTrue(any("市场规模(亿元)" in l for l in lines), "应有空格对齐的伪表格")
        self.assertTrue(any("指标" in l and "2024年" in l for l in lines))
        self.assertNotIn(" l S", raw, "不应有表格线")
        self.assertNotIn(" re ", raw)


# ---------------------------------------------------------------------------
# 保真要素
# ---------------------------------------------------------------------------


class TestFidelityElements(unittest.TestCase):
    def test_every_sample_has_year_and_numbers(self):
        for fmt in FORMATS:
            for defect in DEFECTS:
                text = sample_text(fmt, defect)
                name = f"{fmt}-{defect}"
                self.assertGreater(len(text), 100, f"{name} 文本过短")
                self.assertRegex(text, r"20\d{2}", f"{name} 缺少年份")
                self.assertRegex(text, r"\d", f"{name} 缺少数字")
                self.assertRegex(text, r"[\u4e00-\u9fff]{2,}", f"{name} 缺少中文内容")

    def test_every_format_has_contact_or_link(self):
        for fmt in FORMATS:
            combined = "\n".join(sample_text(fmt, d) for d in DEFECTS)
            self.assertIn("@example.com", combined, f"{fmt} 样本缺邮箱")
            self.assertIn("https://example.com", combined, f"{fmt} 样本缺链接")


if __name__ == "__main__":
    unittest.main()
