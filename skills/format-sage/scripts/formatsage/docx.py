"""DOCX：通过 WorkBuddy 客户端自带的 editor_sdk 读、改、另存。

做法（与 PRD FR-4 / 技术栈 v0.2 一致）：
  打开副本 → 设文档默认与页面 → 更新内置命名样式 → 段落套用命名样式 → 表格列宽 → 目录 → 页码 → 另存新文件。
原文件只读；正文文字一个字都不改。
"""

from __future__ import annotations

import json
import re
from pathlib import Path

from . import common, edsdk

HEADING_NAME_RE = re.compile(r"^heading\s*(\d)$", re.I)
STYLE_ENUM = ("TITLE", "SUBTITLE", "HEADING_1", "HEADING_2", "HEADING_3", "NORMAL_TEXT")
PAGE_FIELDS = ("top_margin", "bottom_margin", "left_margin", "right_margin")


LIST_MARKER_RE = re.compile(
    r"^[ \t\u3000]*(?:[•●▪★◆◇►▶➢✓✔√※]\s*|\d{1,2}[.、)）]\s*|[（(]\d{1,2}[)）]\s*|[a-zA-Z][.、)]\s*|\[\s*[xX✓]?\s*\]\s*|>>>>?\s*|[-–—*]\s+)"
)


def strip_list_marker(line: str) -> str:
    """去掉行首手打列表符号（1. / • / ★ / >>> / (3) / [ ] 等），用于把假列表换成真编号列表后的内容基线。"""
    return LIST_MARKER_RE.sub("", line, count=1)


def _lines_without_fields(raw: str) -> list[str]:
    """去掉 OOXML 域控制段（\x13 指令 \x14 结果 \x15），保留段落分隔符，返回行列表。"""
    out: list[str] = []
    depth = 0
    for ch in raw:
        o = ord(ch)
        if o == 0x13:
            depth += 1
            continue
        if o == 0x14:
            continue
        if o == 0x15:
            depth = max(0, depth - 1)
            continue
        if depth > 0:
            continue
        if o in (0x0D, 0x0A):
            out.append("\n")
        elif o in (0x07, 0x0B):
            out.append(" ")
        elif o >= 0x20:
            out.append(ch)
    return "".join(out).split("\n")


def tokens_of(model: dict) -> "Counter":
    """docx 内容令牌：按段落剥掉手打列表符号再抽数字/链接/邮箱（标题序号与列表符号属排版记号）。"""
    lines = [strip_list_marker(line) for line in _lines_without_fields(model.get("text") or "")]
    return common.extract_tokens("\n".join(lines))


def _style_map(model: dict) -> dict:
    styles = (model.get("styles") or {}).get("style") or {}
    out: dict = {}
    for sid, style in styles.items():
        name = style.get("name")
        if isinstance(name, dict):
            name = name.get("val")
        p_pr = style.get("p_pr") or {}
        outline = p_pr.get("outline_lvl")
        if isinstance(outline, dict):
            outline = outline.get("val")
        out[sid] = {"name": name or "", "outline_level": outline}
    return out


def _classify(pstyle_id: str | None, smap: dict) -> tuple[str, int | None, str]:
    """返回 (type, heading_level, 样式显示名)。"""
    info = smap.get(pstyle_id or "", {})
    name = info.get("name") or (pstyle_id or "")
    level = info.get("outline_level")
    if isinstance(level, int) and 0 <= level <= 8:
        return "Heading", level + 1, name
    m = HEADING_NAME_RE.match(name or "")
    if m:
        return "Heading", int(m.group(1)), name
    low = (name or "").lower()
    if low == "title":
        return "Title", None, name
    if low == "subtitle":
        return "Subtitle", None, name
    return "Paragraph", None, name


def read_model(path: Path) -> dict:
    """打开文档读取整篇模型（只读），读不出返回错误异常。"""
    fid = str(path)
    try:
        edsdk.call("open_file", {"file_path": fid, "file_type": "doc", "wait": True}, timeout=300)
        model = edsdk.call("doc_python_get_model", {"file_id": fid}, timeout=300)
        return model
    finally:
        edsdk.close_quietly(fid)


def read_document(path: Path) -> dict:
    """一次性读取：整篇模型 + 节 + 文档级样式。"""
    fid = str(path)
    try:
        edsdk.call("open_file", {"file_path": fid, "file_type": "doc", "wait": True}, timeout=300)
        model = edsdk.call("doc_python_get_model", {"file_id": fid}, timeout=300)
        sections = edsdk.call("doc_list_sections", {"file_id": fid})
        doc_style = edsdk.call("doc_get_document_style", {"file_id": fid})
        try:
            tables = edsdk.call("doc_list_tables", {"file_id": fid})
        except edsdk.EditorSdkError:
            tables = {"tables": []}
        return {"model": model, "sections": sections, "doc_style": doc_style, "tables": tables}
    finally:
        edsdk.close_quietly(fid)


def paragraphs_from_model(model: dict) -> list[dict]:
    text = model.get("text") or ""
    smap = _style_map(model)
    items = []
    for index, p in enumerate(model.get("paragraphs") or []):
        prop = p.get("property") or {}
        para_id = prop.get("para_id")
        pstyle = prop.get("p_style")
        if isinstance(pstyle, dict):
            pstyle = pstyle.get("val")
        begin, end = p.get("begin"), p.get("end")
        raw = ""
        if isinstance(begin, int) and isinstance(end, int) and 0 <= begin <= end <= len(text):
            raw = text[begin:end]
        plain = common.strip_ooxml_fields(raw).strip()
        ptype, level, style_name = _classify(pstyle, smap)
        items.append(
            {
                "index": index,
                "paragraph_id": para_id,
                "type": ptype,
                "heading_level": level,
                "style": style_name,
                "text": plain,
                "chars": common.count_chars(plain),
            }
        )
    return items


def structure_of(source_name: str, doc: dict) -> dict:
    model = doc["model"]
    paragraphs = paragraphs_from_model(model)
    tables_raw = (doc.get("tables") or {}).get("tables") or []
    tables = []
    for i, t in enumerate(tables_raw):
        if not isinstance(t, dict):
            continue
        tables.append(
            {
                "index": i,
                "table_id": t.get("table_id") or t.get("id"),
                "rows": t.get("row_count") or t.get("rows"),
                "cols": t.get("col_count") or t.get("cols"),
            }
        )
    sections = []
    for s in (doc["sections"] or {}).get("sections") or []:
        margins = s.get("margins") or {}
        page = s.get("page") or {}
        sections.append(
            {
                "section_index": s.get("section_index"),
                "section_id": s.get("section_id"),
                "margins_pt": {k: margins.get(k) for k in ("top", "bottom", "left", "right")},
                "page_pt": {"width": page.get("width"), "height": page.get("height")},
            }
        )
    page_style = (doc["doc_style"] or {}).get("page_style") or {}
    headings = [p for p in paragraphs if p["type"] == "Heading"]
    stats = {
        "paragraphs": len(paragraphs),
        "headings": len(headings),
        "h1": sum(1 for h in headings if h["heading_level"] == 1),
        "tables": len(tables),
        "sections": len(sections),
        "chars": common.count_chars(common.strip_ooxml_fields(model.get("text") or "")),
    }
    return {
        "format": "docx",
        "source_name": source_name,
        "stats": stats,
        "paragraphs": paragraphs,
        "tables": tables,
        "sections": sections,
        "page_style": page_style,
        "has_comments": bool(model.get("comments")),
        "has_footnotes": bool(model.get("footnotes")),
        "has_fields": bool(model.get("fields")),
    }


def plain_text(model: dict) -> str:
    return common.strip_ooxml_fields(model.get("text") or "")


# ---------- 执行计划 ----------

def apply_plan(work_path: Path, plan: dict, output_path: Path, warnings: list[str], structure: dict | None = None) -> dict:
    """在副本上执行 plan，另存到 output_path。返回执行记录。

    执行顺序（v0.1.1 重建式重排）：
      默认样式/页面 → 命名样式定义 → 移动段落/表格（记录旧→新 id）→ 清直接字符格式 →
      拆段 → 段落套命名样式 → 正文段落归一 → 手打列表换真编号列表 → 页边距 → 表格 → 目录 → 页码 → 另存。
    """
    fid = str(work_path)
    applied = {
        "styles_updated": [], "style_groups": [], "tables": [], "sections": 0, "toc": False, "page_number": False,
        "cleaned_paragraphs": 0, "split": [], "moved": 0, "id_map": {}, "lists": [], "body_normalized": 0,
    }
    structure = structure or {}
    paras = structure.get("paragraphs") or []
    id_map: dict[str, str] = {}

    def remap(pid: str) -> str:
        return id_map.get(pid, pid)

    edsdk.call("open_file", {"file_path": fid, "file_type": "doc", "wait": True}, timeout=300)
    try:
        # 1. 文档默认（字体/行距）与页面（页边距）
        defaults = plan.get("document_defaults")
        page = plan.get("page")
        if defaults or page:
            payload = {}
            if defaults:
                payload["default_text_style"] = defaults.get("text_style") or {
                    k: defaults[k] for k in ("font_east_asia", "font_ascii", "font_family", "font_size", "color") if k in defaults
                }
                payload["default_paragraph_style"] = defaults.get("paragraph_style") or {
                    k: defaults[k] for k in ("line_spacing", "line_spacing_rule", "spacing_before", "spacing_after", "jc") if k in defaults
                }
                payload = {k: v for k, v in payload.items() if v}
            if page:
                payload["page_style"] = page
            edsdk.call("doc_set_document_style", {"file_id": fid, **payload}, timeout=120)

        # 2. 更新内置命名样式（标题 1–3 / 正文 / 目录项）
        for item in plan.get("styles") or []:
            args = {"file_id": fid, "named_style_type": item["named_style"]}
            if item.get("paragraph_style"):
                args["paragraph_style"] = item["paragraph_style"]
            if item.get("text_style"):
                args["text_style"] = item["text_style"]
            edsdk.call("doc_update_named_style", args, timeout=120)
            applied["styles_updated"].append(item["named_style"])

        # 3. 移动段落 / 表格（顺序重整）；移动后引擎会给被移段落发新 id，记入 id_map 供后续步骤与复检使用
        for mv in plan.get("moves") or []:
            target = remap(mv["paragraph_id"])
            before = mv.get("before_paragraph_id")
            anchor = remap(before or mv["after_paragraph_id"])
            op = {"op": "move_paragraph", "target_para_id": target, "dest_para_id": anchor, "dest_before": bool(before)}
            res = edsdk.call("doc_apply_edit_plan", {"file_id": fid, "ops": [op]}, timeout=180)
            created = (res or {}).get("result_para_ids") or []
            if created and created[0]:
                id_map[mv["paragraph_id"]] = created[0]
            applied["moved"] += 1
        applied["id_map"] = dict(id_map)

        # 4. 清直接字符格式（字体/字号/颜色/加粗/高亮等），全部重置为继承样式
        cf = plan.get("clean_format")
        if cf:
            if isinstance(cf, dict):
                ids = [remap(x) for x in (cf.get("paragraph_ids") or [])]
            else:
                # 移动/拆段后段落 id 会变，按当前模型取正文段落 id 最稳妥
                model_now = edsdk.call("doc_python_get_model", {"file_id": fid}, timeout=300)
                ids = [(pgh.get("property") or {}).get("para_id") for pgh in (model_now.get("paragraphs") or [])]
                ids = [x for x in ids if x]
            for i in range(0, len(ids), 40):
                edsdk.call("doc_clear_format", {"file_id": fid, "paragraph_ids": ids[i : i + 40]}, timeout=180)
            applied["cleaned_paragraphs"] = len(ids)

        # 5. 拆段（新段 id 由 result_para_ids 返回，可按 first_part_style 套样式）
        new_ids: list[str] = []
        for item in plan.get("splits") or []:
            op = {"op": "split_paragraph", "target_para_id": remap(item["paragraph_id"])}
            if item.get("before_text"):
                op["split_before"] = item["before_text"]
            else:
                op["split_after"] = item["after_text"]
            res = edsdk.call("doc_apply_edit_plan", {"file_id": fid, "ops": [op]}, timeout=180)
            created = (res or {}).get("result_para_ids") or []
            rec = {
                "paragraph_id": item["paragraph_id"],
                "new_paragraph_id": created[0] if created else None,
                "first_part_style": item.get("first_part_style"),
            }
            applied["split"].append(rec)
            if created:
                new_ids.append(created[0])
                if item.get("first_part_style"):
                    edsdk.call(
                        "doc_apply_named_style",
                        {"file_id": fid, "named_style_type": item["first_part_style"], "paragraph_ids": [created[0]]},
                        timeout=120,
                    )

        # 6. 段落套用命名样式（按样式分组批量应用）
        groups: dict[str, list[str]] = {}
        for block in plan.get("blocks") or []:
            groups.setdefault(block["named_style"], []).append(remap(block["paragraph_id"]))
        for named_style, para_ids in groups.items():
            edsdk.call(
                "doc_apply_named_style",
                {"file_id": fid, "named_style_type": named_style, "paragraph_ids": para_ids},
                timeout=180,
            )
            applied["style_groups"].append({"named_style": named_style, "count": len(para_ids)})

        # 7. 正文段落归一：对齐 / 行距 / 段间距 / 缩进（跳过标题与列表段）
        body = plan.get("body")
        if body:
            heading_ids = {
                remap(b["paragraph_id"]) for b in plan.get("blocks") or []
                if b.get("named_style", "").startswith(("HEADING_", "TITLE", "SUBTITLE"))
            }
            list_ids = {remap(pid) for g in plan.get("lists") or [] for pid in (g.get("paragraph_ids") or [])}
            heading_new = {
                s.get("new_paragraph_id") for s in applied["split"] if s.get("new_paragraph_id") and s.get("first_part_style")
            }
            # 拆段产生的新段只有带 first_part_style 的才是标题，其余参与正文归一
            skip_ids_all = heading_ids | list_ids | heading_new
            model = edsdk.call("doc_python_get_model", {"file_id": fid}, timeout=300)
            raw_all = model.get("text") or ""
            for pgh in model.get("paragraphs") or []:
                prop = pgh.get("property") or {}
                pid = prop.get("para_id")
                if not pid or pid in skip_ids_all:
                    continue
                seg = common.strip_ooxml_fields(raw_all[pgh.get("range_begin", 0):pgh.get("range_end", 0)])
                if not seg.strip():
                    continue
                edsdk.call("doc_modify_paragraph", {"file_id": fid, "paragraph_id": pid, **body}, timeout=120)
                applied["body_normalized"] += 1

        # 8. 手打列表符号 → 真编号 / 项目符号列表
        for group in plan.get("lists") or []:
            ids = [remap(pid) for pid in (group.get("paragraph_ids") or [])]
            if group.get("strip_marker"):
                texts = {p["paragraph_id"]: (p.get("text") or "") for p in paras}
                ops = []
                for orig_pid, pid in zip(group.get("paragraph_ids") or [], ids):
                    text = texts.get(orig_pid, "")
                    new = strip_list_marker(text)
                    if new != text:
                        ops.append({"op": "replace_paragraph", "target_para_id": pid, "text": new})
                if ops:
                    edsdk.call("doc_apply_edit_plan", {"file_id": fid, "ops": ops}, timeout=180)
            restart = bool(group.get("numbering_restart", True))
            list_body = {
                k: v for k, v in (plan.get("body") or {}).items()
                if k in ("jc", "line_spacing", "line_spacing_rule", "spacing_before", "spacing_after")
            }
            for n, pid in enumerate(ids):
                args = {
                    "file_id": fid, "paragraph_id": pid,
                    "numbering": group["numbering"], "numbering_level": group.get("numbering_level", 1),
                    # 同组共用一个列表定义：第一段新建列表，其余续接（否则每段各起一个列表、缩进不一致）
                    "numbering_restart": bool(restart and n == 0),
                }
                edsdk.call("doc_modify_paragraph", args, timeout=120)
                if list_body:
                    edsdk.call("doc_modify_paragraph", {"file_id": fid, "paragraph_id": pid, **list_body}, timeout=120)
            applied["lists"].append({"numbering": group["numbering"], "count": len(ids)})

        # 9. 页面（页边距）：默认应用到全部节
        if page:
            sections = (edsdk.call("doc_list_sections", {"file_id": fid}) or {}).get("sections") or []
            targets = sections[:1] if plan.get("page_sections") == "first" else sections
            margin_args = {k: page[k] for k in PAGE_FIELDS if k in page}
            if margin_args:
                for s in targets:
                    args = {"file_id": fid, **margin_args}
                    if s.get("section_id"):
                        args["section_id"] = s["section_id"]
                    else:
                        args["section_index"] = s.get("section_index", 0)
                    edsdk.call("doc_modify_section", args, timeout=120)
                    applied["sections"] += 1

        # 10. 表格列宽 / 对齐 / 边框
        table_ops = plan.get("tables") or []
        if table_ops:
            tables = (edsdk.call("doc_list_tables", {"file_id": fid}) or {}).get("tables") or []
            for op in table_ops:
                idx = op.get("table_index", 0)
                if idx >= len(tables):
                    warnings.append(f"表格 {idx} 不存在，已跳过")
                    continue
                table_id = tables[idx].get("table_id") or tables[idx].get("id")
                args = {"file_id": fid, "table_id": table_id}
                for key in ("mode", "alignment", "autofit", "header_rows", "style", "width", "col_widths_dxa", "borders"):
                    if key in op:
                        args[key] = op[key]
                edsdk.call("doc_set_table_properties", args, timeout=180)
                applied["tables"].append({"table_index": idx, "ops": {k: op[k] for k in op if k != "table_index"}})

        # 11. 目录
        toc = plan.get("toc") or {}
        if toc.get("enabled"):
            args = {"file_id": fid, "max_level": int(toc.get("max_level", 3))}
            if toc.get("anchor_paragraph_id"):
                args["after_paragraph_id"] = remap(toc["anchor_paragraph_id"])
            else:
                args["idx"] = -1
            edsdk.call("doc_insert_toc", args, timeout=120)
            applied["toc"] = True

        # 12. 页码
        page_number = plan.get("page_number") or {}
        if page_number.get("enabled"):
            args = {"file_id": fid}
            for key in ("position", "format", "prefix", "suffix", "start", "continue_from_prev", "skip_first_page", "scope"):
                if key in page_number:
                    args[key] = page_number[key]
            edsdk.call("doc_set_page_number", args, timeout=120)
            applied["page_number"] = True

        edsdk.call("save_file", {"file_id": fid, "file_path": str(output_path)}, timeout=300)
    finally:
        edsdk.close_quietly(fid)
    return applied


def export_pdf(path: Path, pdf_path: Path) -> None:
    """用文档引擎导出 PDF（同文件另存为 pdf）；不修改源文件。"""
    fid = str(path)
    try:
        edsdk.call("open_file", {"file_path": fid, "file_type": "doc", "wait": True}, timeout=300)
        edsdk.call("save_file", {"file_id": fid, "file_path": str(pdf_path), "output_format": "pdf"}, timeout=300)
    finally:
        edsdk.close_quietly(fid)


def geometry_of(doc: dict) -> dict:
    """几何数据：页面、节边距、正文字号区间。"""
    model = doc["model"]
    page_style = (doc["doc_style"] or {}).get("page_style") or {}
    sections = []
    for s in (doc["sections"] or {}).get("sections") or []:
        margins = s.get("margins") or {}
        page = s.get("page") or {}
        sections.append(
            {
                "section_index": s.get("section_index"),
                "margins_pt": {k: margins.get(k) for k in ("top", "bottom", "left", "right")},
                "page_pt": {"width": page.get("width"), "height": page.get("height")},
            }
        )
    sizes = []
    smap = _style_map(model)
    styles = (model.get("styles") or {}).get("style") or {}
    for sid, style in styles.items():
        r_pr = style.get("r_pr") or {}
        sz = r_pr.get("sz")
        if isinstance(sz, dict):
            sz = sz.get("val")
        if isinstance(sz, (int, float)) and sz > 0:
            sizes.append(round(sz / 20.0, 1))  # 引擎模型里 sz = 磅 × 20
    return {
        "page_style": page_style,
        "sections": sections,
        "style_font_sizes_pt": sorted(set(sizes)),
        "has_page_number_field": _has_field(doc, "PAGE"),
        "has_toc_field": _has_field(doc, "TOC"),
    }


def _has_field(doc: dict, name: str) -> bool:
    """正文或页眉页脚里是否出现指定 Word 域（PAGE / TOC），按词边界匹配避免 PAGEREF 误命中。"""
    model = doc["model"]
    blobs = [
        model.get("text") or "",
        json.dumps(model.get("footers") or [], ensure_ascii=False),
        json.dumps(model.get("headers") or [], ensure_ascii=False),
    ]
    pattern = re.compile(rf"(?<![A-Za-z]){re.escape(name)}(?![A-Za-z])")
    return any(pattern.search(blob) for blob in blobs)
