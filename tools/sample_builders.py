"""样本构建器：纯标准库写出合法的 docx / pptx / xlsx / pdf。

只服务开发期（`tools/make_samples.py` 生成 `evals/samples/` 下的测试样本），
不进入运行期脚本，也不被 `skills/format-sage/scripts/` 引用。

设计目标：
- 零第三方依赖（只用 zipfile 与字符串拼 XML），与项目「开发期同样只用标准库」一致；
- 能表达「乱排」所需的字体、字号、颜色、对齐、表格、合并、公式等属性；
- 产出能被 Office / LibreOffice / workbuddy-pdf 正常打开。

PDF 中文使用 Adobe-GB1 标准字体 STSong-Light + UniGB-UCS2-H（不嵌入字体，
文本按 UTF-16BE 写入内容流，主流阅读器与 workbuddy-pdf 均可抽取文本）。
"""

from __future__ import annotations

import zipfile
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

_XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _x(text: str) -> str:
    """XML 文本转义（含引号）。"""
    return escape(str(text), {'"': "&quot;"})


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_DOCX_CONTENT_TYPES = (
    _XML_DECL
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/docProps/core.xml" '
    'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    "</Types>"
)

_DOCX_ROOT_RELS = (
    _XML_DECL
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
    'Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
    'Target="docProps/app.xml"/>'
    "</Relationships>"
)

_DOCX_DOC_RELS = (
    _XML_DECL
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
    'Target="styles.xml"/>'
    "</Relationships>"
)

_DOCX_STYLES = (
    _XML_DECL
    + f'<w:styles xmlns:w="{_W}">'
    "<w:docDefaults>"
    "<w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/>'
    "</w:rPr></w:rPrDefault>"
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1">'
    '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:uiPriority w:val="9"/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="120"/>'
    '<w:outlineLvl w:val="0"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/>'
    '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2">'
    '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="80"/>'
    '<w:outlineLvl w:val="1"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/>'
    '<w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading3">'
    '<w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="160" w:after="60"/>'
    '<w:outlineLvl w:val="2"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="黑体"/>'
    '<w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
    "</w:styles>"
)


class DocxBuilder:
    """按段落 / 表格顺序拼 `word/document.xml`。"""

    def __init__(self, title: str = "Sample", author: str = "Tintin"):
        self.title = title
        self.author = author
        self.blocks: list[str] = []

    # -- 内部 -------------------------------------------------------------
    @staticmethod
    def _run_xml(text, *, bold=False, italic=False, underline=False, size=None,
                 color=None, font=None, font_ascii=None):
        props = []
        if font or font_ascii:
            ascii_font = font_ascii or font or "Times New Roman"
            east_font = font or "宋体"
            props.append(
                f'<w:rFonts w:ascii="{_x(ascii_font)}" w:hAnsi="{_x(ascii_font)}" '
                f'w:eastAsia="{_x(east_font)}" w:cs="{_x(ascii_font)}"/>'
            )
        if bold:
            props.append("<w:b/>")
        if italic:
            props.append("<w:i/>")
        if color:
            props.append(f'<w:color w:val="{_x(color)}"/>')
        if size:
            half = int(round(size * 2))
            props.append(f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>')
        if underline:
            props.append('<w:u w:val="single"/>')
        rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else ""
        parts = []
        for i, seg in enumerate(str(text).split("\n")):
            if i:
                parts.append("<w:br/>")
            if seg:
                parts.append(f'<w:t xml:space="preserve">{_x(seg)}</w:t>')
        return f"<w:r>{rpr}{''.join(parts)}</w:r>"

    # -- 段落 -------------------------------------------------------------
    def paragraph(self, text=None, *, runs=None, style=None, align=None, size=None,
                  bold=False, italic=False, underline=False, color=None, font=None,
                  font_ascii=None, before=None, after=None, line=None,
                  first_line=None, left=None, page_break_before=False):
        """追加一个段落。

        runs 为 [{text, bold, italic, underline, size, color, font, font_ascii}]；
        段落级参数作为 run 的默认值。尺寸单位为磅，缩进单位为磅。
        """
        ppr = []
        if style:
            ppr.append(f'<w:pStyle w:val="{_x(style)}"/>')
        if page_break_before:
            ppr.append("<w:pageBreakBefore/>")
        if before is not None or after is not None or line is not None:
            attrs = []
            if before is not None:
                attrs.append(f'w:before="{int(round(before * 20))}"')
            if after is not None:
                attrs.append(f'w:after="{int(round(after * 20))}"')
            if line is not None:
                attrs.append(f'w:line="{int(round(line * 240))}" w:lineRule="auto"')
            ppr.append(f"<w:spacing {' '.join(attrs)}/>")
        if first_line is not None or left is not None:
            attrs = []
            if first_line is not None:
                attrs.append(f'w:firstLine="{int(round(first_line * 20))}"')
            if left is not None:
                attrs.append(f'w:left="{int(round(left * 20))}"')
            ppr.append(f"<w:ind {' '.join(attrs)}/>")
        if align:
            ppr.append(f'<w:jc w:val="{_x(align)}"/>')
        ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>" if ppr else ""
        if runs is None:
            runs = [{"text": text if text is not None else ""}]
        runs_xml = []
        for run in runs:
            runs_xml.append(
                self._run_xml(
                    run.get("text", ""),
                    bold=run.get("bold", bold),
                    italic=run.get("italic", italic),
                    underline=run.get("underline", underline),
                    size=run.get("size", size),
                    color=run.get("color", color),
                    font=run.get("font", font),
                    font_ascii=run.get("font_ascii", font_ascii),
                )
            )
        self.blocks.append(f"<w:p>{ppr_xml}{''.join(runs_xml)}</w:p>")
        return self

    def empty(self, count: int = 1):
        for _ in range(count):
            self.blocks.append("<w:p/>")
        return self

    # -- 表格 -------------------------------------------------------------
    def table(self, rows, *, widths=None, header_bold=False, header_fill=None,
              header_color=None, tbl_width=None, borders=False, font=None,
              cell_size=None, cell_align=None, jc=None):
        """追加表格。rows 为二维列表，单元格可为字符串或 dict。

        单元格 dict 键：text / bold / color / size / font / fill / align。
        widths 为每列宽度（twips）；tbl_width 为表格总宽（twips，None 表示 auto）。
        """
        ncols = max(len(r) for r in rows)
        if widths is None:
            total = tbl_width or 9026
            widths = [total // ncols] * ncols
        if tbl_width is None:
            tbl_w_xml = '<w:tblW w:w="0" w:type="auto"/>'
        else:
            tbl_w_xml = f'<w:tblW w:w="{int(tbl_width)}" w:type="dxa"/>'
        borders_xml = ""
        if borders:
            edge = 'w:val="single" w:sz="4" w:space="0" w:color="000000"'
            borders_xml = (
                "<w:tblBorders>"
                f"<w:top {edge}/><w:left {edge}/><w:bottom {edge}/><w:right {edge}/>"
                f"<w:insideH {edge}/><w:insideV {edge}/>"
                "</w:tblBorders>"
            )
        jc_xml = f'<w:jc w:val="{_x(jc)}"/>' if jc else ""
        grid = "".join(f'<w:gridCol w:w="{int(w)}"/>' for w in widths)
        out = [
            "<w:tbl><w:tblPr>",
            tbl_w_xml,
            jc_xml,
            borders_xml,
            "</w:tblPr>",
            f"<w:tblGrid>{grid}</w:tblGrid>",
        ]
        for r_idx, row in enumerate(rows):
            out.append("<w:tr>")
            for c_idx in range(ncols):
                cell = row[c_idx] if c_idx < len(row) else ""
                if isinstance(cell, dict):
                    text = cell.get("text", "")
                    c_bold = cell.get("bold", header_bold and r_idx == 0)
                    c_color = cell.get("color", header_color if r_idx == 0 else None)
                    c_size = cell.get("size", cell_size)
                    c_font = cell.get("font", font)
                    c_fill = cell.get("fill", header_fill if r_idx == 0 else None)
                    c_align = cell.get("align", cell_align)
                else:
                    text = cell
                    c_bold = header_bold and r_idx == 0
                    c_color = header_color if r_idx == 0 else None
                    c_size = cell_size
                    c_font = font
                    c_fill = header_fill if r_idx == 0 else None
                    c_align = cell_align
                tcpr = [f'<w:tcW w:w="{int(widths[c_idx])}" w:type="dxa"/>']
                if c_fill:
                    tcpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{_x(c_fill)}"/>')
                ppr = f'<w:pPr><w:jc w:val="{_x(c_align)}"/></w:pPr>' if c_align else ""
                run = self._run_xml(
                    text, bold=c_bold, size=c_size, color=c_color, font=c_font
                )
                out.append(
                    f"<w:tc><w:tcPr>{''.join(tcpr)}</w:tcPr>"
                    f"<w:p>{ppr}{run}</w:p></w:tc>"
                )
            out.append("</w:tr>")
        out.append("</w:tbl>")
        self.blocks.append("".join(out))
        # Word 习惯在表格后留一个段落
        self.blocks.append("<w:p/>")
        return self

    # -- 保存 -------------------------------------------------------------
    def save(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        sect = (
            "<w:sectPr>"
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
            'w:header="720" w:footer="720" w:gutter="0"/>'
            "</w:sectPr>"
        )
        document = (
            _XML_DECL
            + f'<w:document xmlns:w="{_W}" xmlns:r="{_R}"><w:body>'
            + "".join(self.blocks)
            + sect
            + "</w:body></w:document>"
        )
        core = (
            _XML_DECL
            + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            f"<dc:title>{_x(self.title)}</dc:title><dc:creator>{_x(self.author)}</dc:creator>"
            '<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-31T00:00:00Z</dcterms:created>'
            "</cp:coreProperties>"
        )
        app = (
            _XML_DECL
            + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Application>format-sage sample builder</Application></Properties>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", _DOCX_CONTENT_TYPES)
            zf.writestr("_rels/.rels", _DOCX_ROOT_RELS)
            zf.writestr("docProps/core.xml", core)
            zf.writestr("docProps/app.xml", app)
            zf.writestr("word/document.xml", document)
            zf.writestr("word/styles.xml", _DOCX_STYLES)
            zf.writestr("word/_rels/document.xml.rels", _DOCX_DOC_RELS)
        return path


# ---------------------------------------------------------------------------
# PPTX
# ---------------------------------------------------------------------------

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

_PPTX_THEME = (
    _XML_DECL
    + f'<a:theme xmlns:a="{_A}" name="Office Theme"><a:themeElements>'
    '<a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    "</a:clrScheme>"
    '<a:fontScheme name="Office">'
    '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    "</a:fontScheme>"
    '<a:fmtScheme name="Office">'
    "<a:fillStyleLst>"
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    "</a:fillStyleLst>"
    "<a:lnStyleLst>"
    '<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:prstDash val="solid"/></a:ln>'
    '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:prstDash val="solid"/></a:ln>'
    '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:prstDash val="solid"/></a:ln>'
    "</a:lnStyleLst>"
    "<a:effectStyleLst>"
    "<a:effectStyle><a:effectLst/></a:effectStyle>"
    "<a:effectStyle><a:effectLst/></a:effectStyle>"
    "<a:effectStyle><a:effectLst/></a:effectStyle>"
    "</a:effectStyleLst>"
    "<a:bgFillStyleLst>"
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    "</a:bgFillStyleLst>"
    "</a:fmtScheme></a:themeElements></a:theme>"
)

_PPTX_PRES_PROPS = (
    _XML_DECL
    + f'<p:presentationPr xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}"/>'
)

_PPTX_VIEW_PROPS = (
    _XML_DECL
    + f'<p:viewPr xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}">'
    '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>'
    '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>'
)

_PPTX_TABLE_STYLES = (
    _XML_DECL
    + f'<a:tblStyleLst xmlns:a="{_A}" def="{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}"/>'
)

_PPTX_MASTER = (
    _XML_DECL
    + f'<p:sldMaster xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}">'
    "<p:cSld>"
    '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
    "<p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    # 标题占位符
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="838200" y="365125"/><a:ext cx="10515600" cy="1325563"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
    'rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    # 正文占位符
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4351338"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
    'rtlCol="0"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
    'hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/>'
    '<p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>'
    "<p:txStyles>"
    '<p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4000"/></a:lvl1pPr></p:titleStyle>'
    '<p:bodyStyle><a:lvl1pPr marL="0" indent="0"><a:defRPr sz="2000"/></a:lvl1pPr></p:bodyStyle>'
    '<p:otherStyle><a:defRPr sz="1800"/></p:otherStyle>'
    "</p:txStyles></p:sldMaster>"
)

_PPTX_MASTER_RELS = (
    _XML_DECL
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
    'Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
    'Target="../slideLayouts/slideLayout2.xml"/>'
    '<Relationship Id="rId3" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
    'Target="../theme/theme1.xml"/>'
    "</Relationships>"
)

_PPTX_LAYOUT_RELS = (
    _XML_DECL
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
    'Target="../slideMasters/slideMaster1.xml"/>'
    "</Relationships>"
)

_PPTX_LAYOUT_TITLE_CONTENT = (
    _XML_DECL
    + f'<p:sldLayout xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}" type="obj" preserve="1">'
    '<p:cSld name="Title and Content"><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    "</p:spTree></p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"
)

_PPTX_LAYOUT_BLANK = (
    _XML_DECL
    + f'<p:sldLayout xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}" type="blank" preserve="1">'
    '<p:cSld name="Blank"><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree></p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"
)


class PptxBuilder:
    """最小可用 pptx：1 个母版 + 2 个版式（标题和内容 / 空白）。"""

    SLIDE_W = 12192000  # 13.333 in
    SLIDE_H = 6858000   # 7.5 in

    def __init__(self, title: str = "Sample", author: str = "Tintin"):
        self.title = title
        self.author = author
        self.slides: list[Slide] = []

    def add_slide(self, layout: str = "title_content") -> "Slide":
        slide = Slide(self, layout)
        self.slides.append(slide)
        return slide

    # -- 保存 -------------------------------------------------------------
    def save(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        n = len(self.slides)
        content_overrides = [
            '<Override PartName="/ppt/presentation.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/theme/theme1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
            '<Override PartName="/ppt/presProps.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
            '<Override PartName="/ppt/viewProps.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
            '<Override PartName="/ppt/tableStyles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
        ]
        for i in range(1, n + 1):
            content_overrides.append(
                f'<Override PartName="/ppt/slides/slide{i}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            )
        content_types = (
            _XML_DECL
            + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(content_overrides)
            + '<Override PartName="/docProps/core.xml" '
            'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            "</Types>"
        )
        root_rels = (
            _XML_DECL
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" '
            'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
            'Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
            'Target="docProps/app.xml"/>'
            "</Relationships>"
        )
        pres_rels = [
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
            'Target="slideMasters/slideMaster1.xml"/>',
            '<Relationship Id="rId2" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
            'Target="theme/theme1.xml"/>',
            '<Relationship Id="rId3" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" '
            'Target="presProps.xml"/>',
            '<Relationship Id="rId4" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" '
            'Target="viewProps.xml"/>',
            '<Relationship Id="rId5" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" '
            'Target="tableStyles.xml"/>',
        ]
        sld_ids = []
        for i in range(1, n + 1):
            rid = f"rId{5 + i}"
            pres_rels.append(
                f'<Relationship Id="{rid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                f'Target="slides/slide{i}.xml"/>'
            )
            sld_ids.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')
        presentation = (
            _XML_DECL
            + f'<p:presentation xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}" saveSubsetFonts="1">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            f"<p:sldIdLst>{''.join(sld_ids)}</p:sldIdLst>"
            f'<p:sldSz cx="{self.SLIDE_W}" cy="{self.SLIDE_H}"/>'
            '<p:notesSz cx="6858000" cy="9144000"/>'
            "</p:presentation>"
        )
        presentation_rels = (
            _XML_DECL
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(pres_rels)
            + "</Relationships>"
        )
        core = (
            _XML_DECL
            + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            f"<dc:title>{_x(self.title)}</dc:title><dc:creator>{_x(self.author)}</dc:creator>"
            '<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-31T00:00:00Z</dcterms:created>'
            "</cp:coreProperties>"
        )
        app = (
            _XML_DECL
            + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Application>format-sage sample builder</Application></Properties>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("docProps/core.xml", core)
            zf.writestr("docProps/app.xml", app)
            zf.writestr("ppt/presentation.xml", presentation)
            zf.writestr("ppt/_rels/presentation.xml.rels", presentation_rels)
            zf.writestr("ppt/slideMasters/slideMaster1.xml", _PPTX_MASTER)
            zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", _PPTX_MASTER_RELS)
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", _PPTX_LAYOUT_TITLE_CONTENT)
            zf.writestr("ppt/slideLayouts/slideLayout2.xml", _PPTX_LAYOUT_BLANK)
            zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", _PPTX_LAYOUT_RELS)
            zf.writestr("ppt/slideLayouts/_rels/slideLayout2.xml.rels", _PPTX_LAYOUT_RELS)
            zf.writestr("ppt/theme/theme1.xml", _PPTX_THEME)
            zf.writestr("ppt/presProps.xml", _PPTX_PRES_PROPS)
            zf.writestr("ppt/viewProps.xml", _PPTX_VIEW_PROPS)
            zf.writestr("ppt/tableStyles.xml", _PPTX_TABLE_STYLES)
            for i, slide in enumerate(self.slides, 1):
                zf.writestr(f"ppt/slides/slide{i}.xml", slide.to_xml())
                layout_file = "slideLayout1.xml" if slide.layout == "title_content" else "slideLayout2.xml"
                rels = (
                    _XML_DECL
                    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
                    f'Target="../slideLayouts/{layout_file}"/>'
                    "</Relationships>"
                )
                zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", rels)
        return path


class Slide:
    """单页幻灯片：占位符（标题/正文）或自由文本框。"""

    def __init__(self, deck: PptxBuilder, layout: str):
        self.deck = deck
        self.layout = layout
        self.shapes: list[str] = []
        self._next_id = 2

    # -- 段落 XML ---------------------------------------------------------
    @staticmethod
    def _run_xml(text, *, size=14, bold=False, italic=False, color=None,
                 font=None, ea_font=None):
        attrs = [f'sz="{int(round(size * 100))}"']
        if bold:
            attrs.append('b="1"')
        if italic:
            attrs.append('i="1"')
        children = []
        if color:
            children.append(f'<a:solidFill><a:srgbClr val="{_x(color)}"/></a:solidFill>')
        if font:
            children.append(f'<a:latin typeface="{_x(font)}"/>')
        ea = ea_font or font
        if ea:
            children.append(f'<a:ea typeface="{_x(ea)}"/>')
        rpr = f'<a:rPr {" ".join(attrs)}>{"".join(children)}</a:rPr>'
        return f'<a:r>{rpr}<a:t>{_x(text)}</a:t></a:r>'

    def _para_xml(self, para, defaults):
        if isinstance(para, str):
            para = {"text": para}
        size = para.get("size", defaults.get("size", 14))
        bold = para.get("bold", defaults.get("bold", False))
        italic = para.get("italic", defaults.get("italic", False))
        color = para.get("color", defaults.get("color"))
        font = para.get("font", defaults.get("font"))
        ea_font = para.get("ea_font", defaults.get("ea_font"))

        ppr_attrs = []
        align = para.get("align", defaults.get("align"))
        if align:
            ppr_attrs.append(f'algn="{_x(align)}"')
        mar_l = para.get("marL", defaults.get("marL"))
        indent = para.get("indent", defaults.get("indent"))
        if mar_l is not None:
            ppr_attrs.append(f'marL="{int(mar_l)}"')
        if indent is not None:
            ppr_attrs.append(f'indent="{int(indent)}"')

        ppr_children = []
        line_spacing = para.get("line_spacing", defaults.get("line_spacing"))
        if line_spacing is not None:
            ppr_children.append(f'<a:lnSpc><a:spcPct val="{int(round(line_spacing * 100000))}"/></a:lnSpc>')
        space_after = para.get("space_after", defaults.get("space_after"))
        if space_after is not None:
            ppr_children.append(f'<a:spcAft><a:spcPts val="{int(round(space_after * 100))}"/></a:spcAft>')
        bullet = para.get("bullet", defaults.get("bullet"))
        if bullet == "char":
            ppr_children.append('<a:buFont typeface="Arial"/><a:buChar char="•"/>')
        elif bullet == "num":
            ppr_children.append('<a:buAutoNum type="arabicPeriod"/>')
        elif bullet == "dash":
            ppr_children.append('<a:buFont typeface="Arial"/><a:buChar char="-"/>')
        else:
            ppr_children.append("<a:buNone/>")
        ppr_xml = (
            f'<a:pPr {" ".join(ppr_attrs)}>{"".join(ppr_children)}</a:pPr>'
            if ppr_attrs or ppr_children
            else ""
        )

        runs = para.get("runs")
        if runs is None:
            runs = [{"text": para.get("text", "")}]
        runs_xml = "".join(
            self._run_xml(
                r.get("text", ""),
                size=r.get("size", size),
                bold=r.get("bold", bold),
                italic=r.get("italic", italic),
                color=r.get("color", color),
                font=r.get("font", font),
                ea_font=r.get("ea_font", ea_font),
            )
            for r in runs
        )
        end = f'<a:endParaRPr lang="zh-CN" sz="{int(round(size * 100))}"/>'
        return f"<a:p>{ppr_xml}{runs_xml}{end}</a:p>"

    # -- 占位符 -----------------------------------------------------------
    def title(self, text, *, size=36, bold=True, color=None, font=None, align="l"):
        self.shapes.append(self._placeholder_xml("title", None, text, {
            "size": size, "bold": bold, "color": color, "font": font, "align": align,
        }))
        return self

    def body(self, paragraphs, *, size=18, bold=False, color=None, font=None,
             align="l", bullet=None, space_after=6):
        self.shapes.append(self._placeholder_xml("body", "1", paragraphs, {
            "size": size, "bold": bold, "color": color, "font": font,
            "align": align, "bullet": bullet, "space_after": space_after,
        }))
        return self

    def _placeholder_xml(self, kind, idx, content, defaults):
        shape_id = self._next_id
        self._next_id += 1
        if kind == "title":
            name = "Title 1"
            ph = '<p:ph type="title"/>'
        else:
            name = "Content Placeholder 2"
            ph = f'<p:ph idx="{idx}"/>'
        if isinstance(content, (str, dict)):
            paras = [content]
        else:
            paras = list(content)
        paras_xml = "".join(self._para_xml(p, defaults) for p in paras)
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            "<p:spPr/>"
            f'<p:txBody><a:bodyPr/><a:lstStyle/>{paras_xml}</p:txBody></p:sp>'
        )

    # -- 自由文本框 -------------------------------------------------------
    def textbox(self, x, y, w, h, paragraphs, *, size=14, bold=False, color=None,
                font=None, align="l", bullet=None, anchor="t", inset=0.05,
                fill=None, line=None, wrap=True, autofit="none", space_after=4,
                line_spacing=None):
        """x/y/w/h 单位为磅（1pt = 12700 EMU），原点在左上角。"""
        shape_id = self._next_id
        self._next_id += 1
        emu = lambda v: int(round(v * 12700))
        ins = emu(inset)
        defaults = {
            "size": size, "bold": bold, "color": color, "font": font,
            "align": align, "bullet": bullet, "space_after": space_after,
            "line_spacing": line_spacing,
        }
        if isinstance(paragraphs, (str, dict)):
            paragraphs = [paragraphs]
        paras_xml = "".join(self._para_xml(p, defaults) for p in paragraphs)
        if fill:
            fill_xml = f'<a:solidFill><a:srgbClr val="{_x(fill)}"/></a:solidFill>'
        else:
            fill_xml = "<a:noFill/>"
        if line:
            line_xml = f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{_x(line)}"/></a:solidFill></a:ln>'
        else:
            line_xml = "<a:ln><a:noFill/></a:ln>"
        autofit_xml = {
            "none": "<a:noAutofit/>",
            "shape": "<a:spAutoFit/>",
            "norm": "<a:normAutofit/>",
        }[autofit]
        return self._append_textbox(
            shape_id, x, y, w, h, paras_xml, fill_xml, line_xml, autofit_xml,
            ins, anchor, wrap, emu,
        )

    def _append_textbox(self, shape_id, x, y, w, h, paras_xml, fill_xml, line_xml,
                        autofit_xml, ins, anchor, wrap, emu):
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="TextBox {shape_id}"/>'
            '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/>'
            f'<a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f"{fill_xml}{line_xml}</p:spPr>"
            f'<p:txBody><a:bodyPr wrap="{"square" if wrap else "none"}" '
            f'lIns="{ins}" tIns="{ins}" rIns="{ins}" bIns="{ins}" anchor="{anchor}">'
            f"{autofit_xml}</a:bodyPr><a:lstStyle/>{paras_xml}</p:txBody></p:sp>"
        )
        return self

    # -- 形状（矩形色块等） ----------------------------------------------
    def rect(self, x, y, w, h, *, fill=None, line=None, line_width=1.0):
        shape_id = self._next_id
        self._next_id += 1
        emu = lambda v: int(round(v * 12700))
        fill_xml = (
            f'<a:solidFill><a:srgbClr val="{_x(fill)}"/></a:solidFill>'
            if fill else "<a:noFill/>"
        )
        if line:
            line_xml = (
                f'<a:ln w="{int(round(line_width * 12700))}">'
                f'<a:solidFill><a:srgbClr val="{_x(line)}"/></a:solidFill></a:ln>'
            )
        else:
            line_xml = "<a:ln><a:noFill/></a:ln>"
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="Rectangle {shape_id}"/>'
            '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/>'
            f'<a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f"{fill_xml}{line_xml}</p:spPr></p:sp>"
        )
        return self

    def to_xml(self):
        return (
            _XML_DECL
            + f'<p:sld xmlns:a="{_A}" xmlns:r="{_R}" xmlns:p="{_P}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + "".join(self.shapes)
            + "</p:spTree></p:cSld>"
            "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"
        )


# ---------------------------------------------------------------------------
# XLSX
# ---------------------------------------------------------------------------


def col_letter(idx: int) -> str:
    """1 → A，27 → AA。"""
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


def _split_ref(ref: str) -> tuple[int, int]:
    """'D12' → (row=12, col=4)。"""
    col = 0
    i = 0
    while i < len(ref) and ref[i].isalpha():
        col = col * 26 + (ord(ref[i].upper()) - 64)
        i += 1
    return int(ref[i:]), col


def excel_date(value: str) -> int:
    """'2026-01-08' → Excel 1900 日期序列号。"""
    y, m, d = (int(p) for p in value.split("-"))
    return (date(y, m, d) - date(1899, 12, 30)).days


class Sheet:
    def __init__(self, name: str):
        self.name = name
        self.cells: dict[tuple[int, int], dict] = {}
        self.col_widths: dict[int, float] = {}
        self.row_heights: dict[int, float] = {}
        self.merges: list[str] = []
        self.freeze_rows = 0
        self.freeze_cols = 0
        self.show_grid = True

    # -- 写单元格 ---------------------------------------------------------
    def _put(self, ref, *, value=None, kind="n", style=0, formula=None):
        row, col = _split_ref(ref)
        self.cells[(row, col)] = {
            "value": value, "kind": kind, "style": style, "formula": formula,
        }

    def text(self, ref, value, style=0):
        self._put(ref, value=str(value), kind="inlineStr", style=style)

    def number(self, ref, value, style=0):
        self._put(ref, value=value, kind="n", style=style)

    def boolean(self, ref, value, style=0):
        self._put(ref, value=1 if value else 0, kind="b", style=style)

    def formula(self, ref, formula, style=0, cached=None):
        self._put(ref, value=cached, kind="n", style=style, formula=formula)

    # -- 结构 -------------------------------------------------------------
    def width(self, col, width: float):
        """col 可为列号（1 起）或列字母 'A'。"""
        if isinstance(col, str):
            _, idx = _split_ref(col + "1")
        else:
            idx = int(col)
        self.col_widths[idx] = width
        return self

    def row_height(self, row: int, height: float):
        self.row_heights[row] = height
        return self

    def merge(self, ref_range: str):
        self.merges.append(ref_range)
        return self

    def freeze(self, rows: int = 0, cols: int = 0):
        self.freeze_rows = rows
        self.freeze_cols = cols
        return self

    def hide_gridlines(self):
        self.show_grid = False
        return self


class XlsxBuilder:
    """最小可用 xlsx：inlineStr 写文本，支持字体/填充/边框/数字格式/对齐与公式。"""

    def __init__(self, title: str = "Sample", author: str = "Tintin"):
        self.title = title
        self.author = author
        self.sheets: list[Sheet] = []
        self.fonts: list[dict] = [{"name": "Calibri", "size": 11}]
        self.fills: list[dict] = [{"type": "none"}, {"type": "gray125"}]
        self.borders: list[dict] = [{"style": None}]
        self.numfmts: list[tuple[int, str]] = []
        self.xfs: list[dict] = [
            {"font": 0, "fill": 0, "border": 0, "numfmt": 0, "align": None}
        ]
        self._xf_index: dict[str, int] = {}

    def add_sheet(self, name: str) -> Sheet:
        sheet = Sheet(name)
        self.sheets.append(sheet)
        return sheet

    # -- 样式注册 ---------------------------------------------------------
    def style(self, *, font=None, fill=None, border=None, numfmt=None, align=None) -> int:
        """注册并返回 cellXfs 索引。

        font: {name, size, bold, italic, color, underline}（None 表示默认字体）
        fill: 'FFFF00'（None 表示无填充）
        border: 'thin'（None 表示无边框）
        numfmt: 内置编号（int）或格式串（str）
        align: {h: 'left'/'center'/'right', v: 'top'/'center'/'bottom', wrap: bool}
        """
        font_id = 0
        if font:
            font_obj = {
                "name": font.get("name", "Calibri"),
                "size": font.get("size", 11),
                "bold": bool(font.get("bold", False)),
                "italic": bool(font.get("italic", False)),
                "color": font.get("color"),
                "underline": bool(font.get("underline", False)),
            }
            if font_obj not in self.fonts:
                self.fonts.append(font_obj)
            font_id = self.fonts.index(font_obj)

        fill_id = 0
        if fill:
            fill_obj = {"type": "solid", "color": fill.upper()}
            if fill_obj not in self.fills:
                self.fills.append(fill_obj)
            fill_id = self.fills.index(fill_obj)

        border_id = 0
        if border:
            border_obj = {"style": border}
            if border_obj not in self.borders:
                self.borders.append(border_obj)
            border_id = self.borders.index(border_obj)

        if numfmt is None or numfmt == 0:
            numfmt_id = 0
        elif isinstance(numfmt, int):
            numfmt_id = numfmt
        else:
            existing = [fid for fid, code in self.numfmts if code == numfmt]
            if existing:
                numfmt_id = existing[0]
            else:
                numfmt_id = 164 + len(self.numfmts)
                self.numfmts.append((numfmt_id, numfmt))

        align_obj = None
        if align:
            align_obj = {
                "h": align.get("h"),
                "v": align.get("v"),
                "wrap": bool(align.get("wrap", False)),
            }

        key = repr((font_id, fill_id, border_id, numfmt_id, align_obj))
        if key in self._xf_index:
            return self._xf_index[key]
        idx = len(self.xfs)
        self.xfs.append({
            "font": font_id, "fill": fill_id, "border": border_id,
            "numfmt": numfmt_id, "align": align_obj,
        })
        self._xf_index[key] = idx
        return idx

    # -- 保存 -------------------------------------------------------------
    def _styles_xml(self) -> str:
        numfmts_xml = ""
        if self.numfmts:
            items = "".join(
                f'<numFmt numFmtId="{fid}" formatCode="{_x(code)}"/>'
                for fid, code in self.numfmts
            )
            numfmts_xml = f'<numFmts count="{len(self.numfmts)}">{items}</numFmts>'

        fonts_xml = []
        for f in self.fonts:
            parts = []
            if f.get("bold"):
                parts.append("<b/>")
            if f.get("italic"):
                parts.append("<i/>")
            if f.get("underline"):
                parts.append('<u/>')
            parts.append(f'<sz val="{f.get("size", 11)}"/>')
            if f.get("color"):
                parts.append(f'<color rgb="FF{f["color"].upper()}"/>')
            parts.append(f'<name val="{_x(f.get("name", "Calibri"))}"/>')
            fonts_xml.append(f'<font>{"".join(parts)}</font>')

        fills_xml = []
        for f in self.fills:
            if f["type"] == "none":
                fills_xml.append('<fill><patternFill patternType="none"/></fill>')
            elif f["type"] == "gray125":
                fills_xml.append('<fill><patternFill patternType="gray125"/></fill>')
            else:
                fills_xml.append(
                    '<fill><patternFill patternType="solid">'
                    f'<fgColor rgb="FF{f["color"]}"/><bgColor indexed="64"/>'
                    "</patternFill></fill>"
                )

        borders_xml = []
        for b in self.borders:
            if not b.get("style"):
                borders_xml.append("<border><left/><right/><top/><bottom/><diagonal/></border>")
            else:
                s = b["style"]
                edge = f'style="{s}"><color rgb="FF000000"/>'
                borders_xml.append(
                    "<border>"
                    f"<left {edge}</left><right {edge}</right>"
                    f"<top {edge}</top><bottom {edge}</bottom>"
                    "<diagonal/></border>"
                )

        xfs_xml = []
        for xf in self.xfs:
            attrs = [
                f'numFmtId="{xf["numfmt"]}"',
                f'fontId="{xf["font"]}"',
                f'fillId="{xf["fill"]}"',
                f'borderId="{xf["border"]}"',
                'xfId="0"',
            ]
            if xf["numfmt"]:
                attrs.append('applyNumberFormat="1"')
            if xf["font"]:
                attrs.append('applyFont="1"')
            if xf["fill"]:
                attrs.append('applyFill="1"')
            if xf["border"]:
                attrs.append('applyBorder="1"')
            align = xf["align"]
            if align:
                attrs.append('applyAlignment="1"')
                a_attrs = []
                if align.get("h"):
                    a_attrs.append(f'horizontal="{align["h"]}"')
                if align.get("v"):
                    a_attrs.append(f'vertical="{align["v"]}"')
                if align.get("wrap"):
                    a_attrs.append('wrapText="1"')
                align_xml = f"<alignment {' '.join(a_attrs)}/>"
            else:
                align_xml = ""
            xfs_xml.append(f'<xf {" ".join(attrs)}>{align_xml}</xf>')

        return (
            _XML_DECL
            + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + numfmts_xml
            + f'<fonts count="{len(fonts_xml)}">{"".join(fonts_xml)}</fonts>'
            + f'<fills count="{len(fills_xml)}">{"".join(fills_xml)}</fills>'
            + f'<borders count="{len(borders_xml)}">{"".join(borders_xml)}</borders>'
            + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            + f'<cellXfs count="{len(xfs_xml)}">{"".join(xfs_xml)}</cellXfs>'
            + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            + "</styleSheet>"
        )

    @staticmethod
    def _cell_xml(ref: str, cell: dict) -> str:
        s_attr = f' s="{cell["style"]}"' if cell["style"] else ""
        kind = cell["kind"]
        formula = cell.get("formula")
        if formula is not None:
            f_xml = f"<f>{_x(formula)}</f>"
            v = cell.get("value")
            v_xml = f"<v>{v}</v>" if v is not None else ""
            return f'<c r="{ref}"{s_attr}>{f_xml}{v_xml}</c>'
        if kind == "inlineStr":
            return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{_x(cell["value"])}</t></is></c>'
        if kind == "b":
            return f'<c r="{ref}"{s_attr} t="b"><v>{cell["value"]}</v></c>'
        value = cell["value"]
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        if isinstance(value, float):
            num = format(value, ".15g")
        else:
            num = str(value)
        return f'<c r="{ref}"{s_attr}><v>{num}</v></c>'

    def _sheet_xml(self, sheet: Sheet, first: bool) -> str:
        rows: dict[int, list[tuple[int, dict]]] = {}
        for (r, c), cell in sheet.cells.items():
            rows.setdefault(r, []).append((c, cell))

        sheet_view_attrs = ['workbookViewId="0"']
        if first:
            sheet_view_attrs.insert(0, 'tabSelected="1"')
        pane_xml = ""
        if sheet.freeze_rows or sheet.freeze_cols:
            fr, fc = sheet.freeze_rows, sheet.freeze_cols
            top_left = f"{col_letter(fc + 1)}{fr + 1}"
            if fr and fc:
                active = "bottomRight"
            elif fr:
                active = "bottomLeft"
            else:
                active = "topRight"
            splits = ""
            if fc:
                splits += f'xSplit="{fc}" '
            if fr:
                splits += f'ySplit="{fr}" '
            pane_xml = f'<pane {splits}topLeftCell="{top_left}" activePane="{active}" state="frozen"/>'
        show_grid = "" if sheet.show_grid else ' showGridLines="0"'
        sheet_view = (
            f'<sheetView {" ".join(sheet_view_attrs)}{show_grid}>{pane_xml}</sheetView>'
        )

        cols_xml = ""
        if sheet.col_widths:
            items = "".join(
                f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>'
                for idx, w in sorted(sheet.col_widths.items())
            )
            cols_xml = f"<cols>{items}</cols>"

        rows_xml = []
        for r in sorted(rows):
            cells = sorted(rows[r])
            r_attrs = [f'r="{r}"']
            if r in sheet.row_heights:
                r_attrs.append(f'ht="{sheet.row_heights[r]}"')
                r_attrs.append('customHeight="1"')
            cells_xml = "".join(
                self._cell_xml(f"{col_letter(c)}{r}", cell) for c, cell in cells
            )
            rows_xml.append(f'<row {" ".join(r_attrs)}>{cells_xml}</row>')

        max_row = max((r for r, _ in sheet.cells), default=1)
        max_col = max((c for _, c in sheet.cells), default=1)
        dimension = f'<dimension ref="A1:{col_letter(max_col)}{max_row}"/>'

        merges_xml = ""
        if sheet.merges:
            items = "".join(f'<mergeCell ref="{m}"/>' for m in sheet.merges)
            merges_xml = f'<mergeCells count="{len(sheet.merges)}">{items}</mergeCells>'

        return (
            _XML_DECL
            + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + dimension
            + f"<sheetViews>{sheet_view}</sheetViews>"
            + '<sheetFormatPr defaultRowHeight="15"/>'
            + cols_xml
            + f"<sheetData>{''.join(rows_xml)}</sheetData>"
            + merges_xml
            + "</worksheet>"
        )

    def save(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        n = len(self.sheets)
        sheet_overrides = "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, n + 1)
        )
        content_types = (
            _XML_DECL
            + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + sheet_overrides
            + '<Override PartName="/xl/styles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/docProps/core.xml" '
            'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            "</Types>"
        )
        root_rels = (
            _XML_DECL
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" '
            'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
            'Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
            'Target="docProps/app.xml"/>'
            "</Relationships>"
        )
        sheets_xml = "".join(
            f'<sheet name="{_x(s.name)}" sheetId="{i}" r:id="rId{i}"/>'
            for i, s in enumerate(self.sheets, 1)
        )
        workbook = (
            _XML_DECL
            + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{sheets_xml}</sheets>"
            '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
            "</workbook>"
        )
        rels_items = [
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, n + 1)
        ]
        rels_items.append(
            f'<Relationship Id="rId{n + 1}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        workbook_rels = (
            _XML_DECL
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels_items)
            + "</Relationships>"
        )
        core = (
            _XML_DECL
            + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            f"<dc:title>{_x(self.title)}</dc:title><dc:creator>{_x(self.author)}</dc:creator>"
            '<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-31T00:00:00Z</dcterms:created>'
            "</cp:coreProperties>"
        )
        app = (
            _XML_DECL
            + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Application>format-sage sample builder</Application></Properties>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("docProps/core.xml", core)
            zf.writestr("docProps/app.xml", app)
            zf.writestr("xl/workbook.xml", workbook)
            zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
            zf.writestr("xl/styles.xml", self._styles_xml())
            for i, sheet in enumerate(self.sheets, 1):
                zf.writestr(f"xl/worksheets/sheet{i}.xml", self._sheet_xml(sheet, first=(i == 1)))
        return path


# ---------------------------------------------------------------------------
# PDF（手写，STSong-Light + UniGB-UCS2-H）
# ---------------------------------------------------------------------------

# Helvetica 标准字宽（/1000 em），仅用于对齐与折行估算
_HELV_WIDTH = {
    " ": 278, "!": 278, '"': 355, "#": 556, "$": 556, "%": 889, "&": 667, "'": 191,
    "(": 333, ")": 333, "*": 389, "+": 584, ",": 278, "-": 333, ".": 278, "/": 278,
    "0": 556, "1": 556, "2": 556, "3": 556, "4": 556, "5": 556, "6": 556, "7": 556,
    "8": 556, "9": 556, ":": 278, ";": 278, "<": 584, "=": 584, ">": 584, "?": 556,
    "@": 1015, "A": 667, "B": 667, "C": 722, "D": 722, "E": 667, "F": 611, "G": 778,
    "H": 722, "I": 278, "J": 500, "K": 667, "L": 556, "M": 833, "N": 722, "O": 778,
    "P": 667, "Q": 778, "R": 722, "S": 667, "T": 611, "U": 722, "V": 667, "W": 944,
    "X": 667, "Y": 667, "Z": 611, "[": 278, "\\": 278, "]": 278, "^": 469, "_": 556,
    "`": 333, "a": 556, "b": 556, "c": 500, "d": 556, "e": 556, "f": 278, "g": 556,
    "h": 556, "i": 222, "j": 222, "k": 500, "l": 222, "m": 833, "n": 556, "o": 556,
    "p": 556, "q": 556, "r": 333, "s": 500, "t": 278, "u": 556, "v": 500, "w": 722,
    "x": 500, "y": 500, "z": 500, "{": 334, "|": 260, "}": 334, "~": 584,
}

_PDF_FONTS = {
    "song": ("F1", True),
    "helv": ("F2", False),
    "helv-bold": ("F3", False),
    "times": ("F4", False),
}


def char_width(ch: str, font: str = "song") -> float:
    """单个字符的宽度（em）。"""
    if font == "song":
        return 0.5 if ord(ch) < 128 else 1.0
    return _HELV_WIDTH.get(ch, 556) / 1000.0


def text_width(text: str, size: float, font: str = "song") -> float:
    return sum(char_width(ch, font) for ch in text) * size


def _wrap_tokens(text: str) -> list[str]:
    """把文本切成不可断行的单元：连续 ASCII 非空白为一个 token，其他字符逐字。"""
    tokens: list[str] = []
    buf = ""
    for ch in text:
        if ord(ch) < 128 and not ch.isspace():
            buf += ch
        else:
            if buf:
                tokens.append(buf)
                buf = ""
            tokens.append(ch)
    if buf:
        tokens.append(buf)
    return tokens


def wrap_text(text: str, size: float, font: str, max_width: float) -> list[str]:
    """折行：英文单词 / URL / 数字串整体不拆开（超长时再按字符拆）。"""
    lines: list[str] = []
    current = ""
    current_w = 0.0
    for token in _wrap_tokens(text):
        if token == "\n":
            lines.append(current.rstrip())
            current, current_w = "", 0.0
            continue
        if token.isspace():
            if not current:
                continue
            w = text_width(token, size, font)
            if current_w + w <= max_width:
                current += token
                current_w += w
            else:
                lines.append(current.rstrip())
                current, current_w = "", 0.0
            continue
        w = text_width(token, size, font)
        if current and current_w + w > max_width:
            lines.append(current.rstrip())
            current, current_w = "", 0.0
        if w > max_width:
            for ch in token:
                cw = char_width(ch, font) * size
                if current and current_w + cw > max_width:
                    lines.append(current)
                    current, current_w = "", 0.0
                current += ch
                current_w += cw
        else:
            current += token
            current_w += w
    if current or not lines:
        lines.append(current.rstrip())
    return lines


def _pdf_escape_literal(text: str) -> str:
    return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


class PdfBuilder:
    """手写 PDF：每页一个内容流，中文用 STSong-Light（UniGB-UCS2-H）。"""

    WIDTH = 595
    HEIGHT = 842

    def __init__(self, title: str = "Sample", width: int = 595, height: int = 842):
        self.title = title
        self.width = width
        self.height = height
        self.pages: list[list[str]] = []
        self.add_page()

    def add_page(self):
        self.pages.append([])
        return self

    def _ops(self) -> list[str]:
        return self.pages[-1]

    # -- 绘图原语 ---------------------------------------------------------
    def text(self, x, y, text, *, size=12, font="song", color=(0, 0, 0),
             align="left", width=None, bold=False):
        """在 (x, y) 写一行文本；y 为基线（PDF 坐标，原点左下角）。

        width 给定时，align=center/right 按估算宽度偏移 x。
        """
        if not text:
            return self
        if font != "song" and any(ord(ch) > 127 for ch in text):
            raise ValueError(f"非 song 字体只能写 ASCII 文本：{text!r}")
        if font == "song" and bold:
            # 用描边模拟粗体（STSong 无粗体变体）
            font = "song"
        if align in ("center", "right") and width is not None:
            w = text_width(text, size, font)
            if align == "center":
                x = x + (width - w) / 2
            else:
                x = x + width - w
        r, g, b = (c / 255.0 for c in color)
        font_key = _PDF_FONTS[font][0]
        ops = self._ops()
        if bold:
            # 文本渲染模式 2（填充 + 描边）模拟粗体，文本层只保留一份
            stroke_w = max(0.25, size * 0.03)
            ops.append(
                f"BT {r:.3f} {g:.3f} {b:.3f} rg {r:.3f} {g:.3f} {b:.3f} RG "
                f"{stroke_w:.2f} w /{font_key} {size} Tf 1 0 0 1 {x:.2f} {y:.2f} Tm 2 Tr"
            )
        else:
            ops.append(
                f"BT {r:.3f} {g:.3f} {b:.3f} rg /{font_key} {size} Tf 1 0 0 1 {x:.2f} {y:.2f} Tm"
            )
        if font == "song":
            hexstr = text.encode("utf-16-be").hex().upper()
            ops.append(f"<{hexstr}> Tj")
        else:
            ops.append(f"({_pdf_escape_literal(text)}) Tj")
        if bold:
            ops.append("0 Tr")
        ops.append("ET")
        return self

    def wrapped(self, x, y, text, *, size=12, font="song", color=(0, 0, 0),
                max_width=451, line_height=None, align="left", max_lines=None):
        """自动折行写多行，返回下一行基线 y。"""
        line_height = line_height or size * 1.5
        lines = wrap_text(text, size, font, max_width)
        if max_lines is not None:
            lines = lines[:max_lines]
        for i, line in enumerate(lines):
            self.text(x, y - i * line_height, line, size=size, font=font,
                      color=color, align=align, width=max_width)
        return y - len(lines) * line_height

    def line(self, x1, y1, x2, y2, *, width=0.5, color=(0, 0, 0)):
        r, g, b = (c / 255.0 for c in color)
        self._ops().append(
            f"{r:.3f} {g:.3f} {b:.3f} RG {width} w {x1:.2f} {y1:.2f} m {x2:.2f} {y2:.2f} l S"
        )
        return self

    def rect(self, x, y, w, h, *, fill=None, stroke=None, width=0.5):
        ops = self._ops()
        if fill is not None:
            r, g, b = (c / 255.0 for c in fill)
            ops.append(f"{r:.3f} {g:.3f} {b:.3f} rg {x:.2f} {y:.2f} {w:.2f} {h:.2f} re f")
        if stroke is not None:
            r, g, b = (c / 255.0 for c in stroke)
            ops.append(
                f"{r:.3f} {g:.3f} {b:.3f} RG {width} w {x:.2f} {y:.2f} {w:.2f} {h:.2f} re S"
            )
        return self

    # -- 保存 -------------------------------------------------------------
    def save(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        # 对象编号：1 Catalog, 2 Pages, 3 F1(song), 4 CIDFont, 5 Descriptor,
        # 6 F2(helv), 7 F3(helv-bold), 8 F4(times), 9 Info, 10.. 页面与内容流
        objects: list[bytes] = []

        page_obj_nums = []
        content_obj_nums = []
        next_num = 10
        for _ in self.pages:
            page_obj_nums.append(next_num)
            content_obj_nums.append(next_num + 1)
            next_num += 2

        kids = " ".join(f"{num} 0 R" for num in page_obj_nums)
        objects.append(b"<< /Type /Catalog /Pages 2 0 R >>")  # 1
        objects.append(f"<< /Type /Pages /Kids [{kids}] /Count {len(self.pages)} >>".encode())  # 2
        objects.append(  # 3
            b"<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light "
            b"/Encoding /UniGB-UCS2-H /DescendantFonts [4 0 R] >>"
        )
        objects.append(  # 4
            b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light "
            b"/CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 2 >> "
            b"/FontDescriptor 5 0 R /DW 1000 /W [1 95 500] >>"
        )
        objects.append(  # 5
            b"<< /Type /FontDescriptor /FontName /STSong-Light /Flags 6 "
            b"/FontBBox [-25 -254 1000 880] /ItalicAngle 0 /Ascent 880 "
            b"/Descent -120 /CapHeight 880 /StemV 93 >>"
        )
        objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")  # 6
        objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")  # 7
        objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>")  # 8
        title_hex = "FEFF" + self.title.encode("utf-16-be").hex().upper()
        objects.append(  # 9
            f"<< /Title <{title_hex}> /Producer (format-sage sample builder) >>".encode()
        )

        resources = (
            b"<< /Font << /F1 3 0 R /F2 6 0 R /F3 7 0 R /F4 8 0 R >> >>"
        )
        for page_num, content_num, ops in zip(page_obj_nums, content_obj_nums, self.pages):
            stream = "\n".join(ops).encode("ascii")
            objects.append(
                f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {self.width} {self.height}] "
                f"/Resources {resources.decode()} /Contents {content_num} 0 R >>".encode()
            )
            objects.append(
                f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream"
            )

        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for i, obj in enumerate(objects, 1):
            offsets.append(len(out))
            out += f"{i} 0 obj\n".encode() + obj + b"\nendobj\n"
        xref_pos = len(out)
        out += f"xref\n0 {len(objects) + 1}\n".encode()
        out += b"0000000000 65535 f \n"
        for off in offsets[1:]:
            out += f"{off:010d} 00000 n \n".encode()
        out += (
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R /Info 9 0 R >>\n"
            f"startxref\n{xref_pos}\n%%EOF\n"
        ).encode()
        with open(path, "wb") as fh:
            fh.write(out)
        return path
