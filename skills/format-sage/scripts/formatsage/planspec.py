"""计划（plan.json）契约校验：模型产出先校验、再执行；不合法直接打回。"""

from __future__ import annotations

import re

from . import docx as docx_mod

RUN_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{2,79}$")

ALLOWED_PARA_KEYS = {
    "spacing_before", "spacing_after", "line_spacing", "line_spacing_rule", "jc",
    "left_indent", "right_indent", "first_line_indent", "first_line_indent_chars",
    "keep_with_next", "keep_together", "page_break_before", "outline_lvl",
}
BODY_KEYS = {"jc", "line_spacing", "line_spacing_rule", "spacing_before", "spacing_after",
             "first_line_indent", "first_line_indent_chars", "left_indent", "right_indent"}
LIST_NUMBERING = {"bullet", "bullet_arrow", "bullet_hollow_circle", "decimal", "decimal_comma",
                  "multilevel_decimal", "chinese_numbering", "task", "upper_letter"}
TABLE_EXTRA_KEYS = {"borders"}
ALLOWED_TEXT_KEYS = {
    "font_size", "bold", "italic", "color", "font_family", "font_east_asia", "font_ascii",
    "underline", "small_caps", "strikethrough", "background_color",
}
ALLOWED_DEFAULTS_KEYS = {
    "font_east_asia", "font_ascii", "font_family", "font_size", "color",
    "line_spacing", "line_spacing_rule", "spacing_before", "spacing_after", "jc",
    "text_style", "paragraph_style",
}
ALLOWED_PAGE_KEYS = {"top_margin", "bottom_margin", "left_margin", "right_margin"}
ALLOWED_TOC_KEYS = {"enabled", "anchor_paragraph_id", "max_level"}
ALLOWED_PAGE_NUMBER_KEYS = {
    "enabled", "position", "format", "prefix", "suffix", "start",
    "continue_from_prev", "skip_first_page", "scope",
}
ALLOWED_TABLE_KEYS = {"table_index", "mode", "alignment", "autofit", "header_rows", "style", "width", "col_widths_dxa", "borders"}
STYLE_ENUM = set(docx_mod.STYLE_ENUM)
STYLES_ALLOWED = {"TITLE", "SUBTITLE", "HEADING_1", "HEADING_2", "HEADING_3", "NORMAL_TEXT", "TOC 1", "TOC 2", "TOC 3", "header", "footer"}


def _is_num(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _issue(issues: list, code: str, message: str) -> None:
    issues.append({"code": code, "message": message})


def _check_keys(issues: list, obj: dict, allowed: set, where: str) -> None:
    for key in obj:
        if key not in allowed:
            _issue(issues, "plan.unknown_field", f"{where} 出现未约定字段 {key!r}（可用：{', '.join(sorted(allowed))}）")


COMMON_KEYS = {"version", "format", "run_id", "style", "changes", "pending", "assumptions"}
FORMAT_KEYS = {
    "md": {"content_path"},
    "docx": {"document_defaults", "page", "page_sections", "styles", "blocks", "toc", "page_number", "tables",
              "clean_format", "body", "lists", "splits", "moves"},
    "xlsx": {"sheets", "recalc"},
    "pptx": {"default_font", "shapes", "moves", "page_numbers", "fit_bounds"},
    "pdf": {"content_path"},
}


def validate_common(plan, meta: dict, issues: list) -> None:
    if not isinstance(plan, dict):
        _issue(issues, "plan.type", "plan 必须是一个 JSON 对象")
        return
    allowed_top = COMMON_KEYS | FORMAT_KEYS.get(meta.get("format"), set())
    for key in plan:
        if key not in allowed_top:
            _issue(issues, "plan.unknown_field", f"plan 顶层出现未约定字段 {key!r}")
    if plan.get("version") != "1":
        _issue(issues, "plan.version", f"version 必须是 \"1\"，实际 {plan.get('version')!r}")
    if plan.get("format") != meta.get("format"):
        _issue(issues, "plan.format", f"format 必须是 {meta.get('format')!r}，实际 {plan.get('format')!r}")
    if plan.get("run_id") != meta.get("run_id"):
        _issue(issues, "plan.run_id", f"run_id 必须是 {meta.get('run_id')!r}，实际 {plan.get('run_id')!r}")
    if plan.get("style") != "concise":
        _issue(issues, "plan.style", "style 必须是 \"concise\"（简洁版）；仅用户明确要求活泼版时才另行处理")
    changes = plan.get("changes")
    if not isinstance(changes, list) or not changes:
        _issue(issues, "plan.changes", "changes 必须是非空数组（每条记录一处改动，用于生成排版说明）")
    else:
        for i, item in enumerate(changes):
            if not isinstance(item, dict):
                _issue(issues, "plan.changes.item", f"changes[{i}] 必须是对象")
                continue
            for key in ("location", "change", "rule"):
                if not isinstance(item.get(key), str) or not item[key].strip():
                    _issue(issues, "plan.changes.field", f"changes[{i}].{key} 必须是非空字符串")
            _check_keys(issues, item, {"location", "change", "rule"}, f"changes[{i}]")
    pending = plan.get("pending", [])
    if not isinstance(pending, list):
        _issue(issues, "plan.pending", "pending 必须是数组（可为空）")
    else:
        for i, item in enumerate(pending):
            if not isinstance(item, dict):
                _issue(issues, "plan.pending.item", f"pending[{i}] 必须是对象")
                continue
            for key in ("location", "issue"):
                if not isinstance(item.get(key), str) or not item[key].strip():
                    _issue(issues, "plan.pending.field", f"pending[{i}].{key} 必须是非空字符串")
            _check_keys(issues, item, {"location", "issue", "excerpt"}, f"pending[{i}]")
    assumptions = plan.get("assumptions", [])
    if not isinstance(assumptions, list) or any(not isinstance(x, str) for x in assumptions):
        _issue(issues, "plan.assumptions", "assumptions 必须是字符串数组（可为空）")


def validate_md(plan: dict, structure: dict, issues: list) -> None:
    content_path = plan.get("content_path")
    if not isinstance(content_path, str) or not content_path.strip():
        _issue(issues, "plan.md.content_path", "md 计划必须提供 content_path（重排后的 Markdown 全文文件路径）")


def validate_docx(plan: dict, structure: dict, issues: list) -> None:
    para_ids = {p["paragraph_id"] for p in structure.get("paragraphs") or [] if p.get("paragraph_id")}
    table_ids = {t["table_id"] for t in structure.get("tables") or [] if t.get("table_id")}
    movable_ids = para_ids | table_ids
    table_count = len(structure.get("tables") or [])

    defaults = plan.get("document_defaults")
    if defaults is not None:
        if not isinstance(defaults, dict):
            _issue(issues, "plan.docx.defaults", "document_defaults 必须是对象")
        else:
            _check_keys(issues, defaults, ALLOWED_DEFAULTS_KEYS, "document_defaults")
            if "text_style" in defaults and isinstance(defaults["text_style"], dict):
                _check_keys(issues, defaults["text_style"], ALLOWED_TEXT_KEYS, "document_defaults.text_style")
            if "paragraph_style" in defaults and isinstance(defaults["paragraph_style"], dict):
                _check_keys(issues, defaults["paragraph_style"], ALLOWED_PARA_KEYS, "document_defaults.paragraph_style")

    page = plan.get("page")
    if page is not None:
        if not isinstance(page, dict):
            _issue(issues, "plan.docx.page", "page 必须是对象")
        else:
            _check_keys(issues, page, ALLOWED_PAGE_KEYS, "page")
            for key, value in page.items():
                if not _is_num(value) or not (0 <= value <= 400):
                    _issue(issues, "plan.docx.page.value", f"page.{key} 应为 0–400 的数字（单位 pt）")
    if "page_sections" in plan and plan["page_sections"] not in ("all", "first"):
        _issue(issues, "plan.docx.page_sections", "page_sections 只能是 \"all\" 或 \"first\"")

    styles = plan.get("styles", [])
    if not isinstance(styles, list):
        _issue(issues, "plan.docx.styles", "styles 必须是数组")
    else:
        for i, item in enumerate(styles):
            if not isinstance(item, dict):
                _issue(issues, "plan.docx.styles.item", f"styles[{i}] 必须是对象")
                continue
            _check_keys(issues, item, {"named_style", "paragraph_style", "text_style"}, f"styles[{i}]")
            name = item.get("named_style")
            if not isinstance(name, str) or name not in STYLES_ALLOWED:
                _issue(issues, "plan.docx.styles.name", f"styles[{i}].named_style 不在可用集合：{sorted(STYLES_ALLOWED)}")
            if "paragraph_style" in item:
                if not isinstance(item["paragraph_style"], dict):
                    _issue(issues, "plan.docx.styles.para", f"styles[{i}].paragraph_style 必须是对象")
                else:
                    _check_keys(issues, item["paragraph_style"], ALLOWED_PARA_KEYS, f"styles[{i}].paragraph_style")
            if "text_style" in item:
                if not isinstance(item["text_style"], dict):
                    _issue(issues, "plan.docx.styles.text", f"styles[{i}].text_style 必须是对象")
                else:
                    _check_keys(issues, item["text_style"], ALLOWED_TEXT_KEYS, f"styles[{i}].text_style")
                    size = item["text_style"].get("font_size")
                    if size is not None and (not _is_num(size) or not (6 <= size <= 72)):
                        _issue(issues, "plan.docx.styles.size", f"styles[{i}].text_style.font_size 应在 6–72 之间（pt）")

    blocks = plan.get("blocks", [])
    if not isinstance(blocks, list):
        _issue(issues, "plan.docx.blocks", "blocks 必须是数组")
    else:
        for i, block in enumerate(blocks):
            if not isinstance(block, dict):
                _issue(issues, "plan.docx.blocks.item", f"blocks[{i}] 必须是对象")
                continue
            _check_keys(issues, block, {"paragraph_id", "named_style"}, f"blocks[{i}]")
            pid = block.get("paragraph_id")
            if not isinstance(pid, str) or not pid:
                _issue(issues, "plan.docx.blocks.pid", f"blocks[{i}].paragraph_id 必须是非空字符串")
            elif pid not in para_ids:
                _issue(issues, "plan.docx.blocks.pid", f"blocks[{i}].paragraph_id {pid!r} 不在文档结构里")
            if block.get("named_style") not in STYLE_ENUM:
                _issue(issues, "plan.docx.blocks.style", f"blocks[{i}].named_style 必须是 {sorted(STYLE_ENUM)} 之一")

    toc = plan.get("toc")
    if toc is not None:
        if not isinstance(toc, dict):
            _issue(issues, "plan.docx.toc", "toc 必须是对象")
        else:
            _check_keys(issues, toc, ALLOWED_TOC_KEYS, "toc")
            if toc.get("enabled") and toc.get("anchor_paragraph_id") and toc["anchor_paragraph_id"] not in para_ids:
                _issue(issues, "plan.docx.toc.anchor", "toc.anchor_paragraph_id 不在文档结构里")
            if "max_level" in toc and (not isinstance(toc["max_level"], int) or not (1 <= toc["max_level"] <= 9)):
                _issue(issues, "plan.docx.toc.level", "toc.max_level 应为 1–9 的整数")

    page_number = plan.get("page_number")
    if page_number is not None:
        if not isinstance(page_number, dict):
            _issue(issues, "plan.docx.page_number", "page_number 必须是对象")
        else:
            _check_keys(issues, page_number, ALLOWED_PAGE_NUMBER_KEYS, "page_number")
            if page_number.get("position") not in (None, "center", "left", "right", "inside", "outside"):
                _issue(issues, "plan.docx.page_number.position", "page_number.position 只能是 center/left/right/inside/outside")

    # 重建式重排字段（v0.1.1）
    cf = plan.get("clean_format")
    if cf is not None and not isinstance(cf, bool):
        if not isinstance(cf, dict):
            _issue(issues, "plan.docx.clean_format", "clean_format 只能是 true/false 或 {paragraph_ids: [...]}")
        else:
            _check_keys(issues, cf, {"paragraph_ids"}, "clean_format")
            for pid in cf.get("paragraph_ids") or []:
                if not isinstance(pid, str) or pid not in para_ids:
                    _issue(issues, "plan.docx.clean_format.pid", f"clean_format 段落 id {pid!r} 不在文档结构里")
    body = plan.get("body")
    if body is not None:
        if not isinstance(body, dict):
            _issue(issues, "plan.docx.body", "body 必须是对象")
        else:
            _check_keys(issues, body, BODY_KEYS, "body")
            if body.get("jc") is not None and body["jc"] not in ("left", "center", "right", "both", "distribute"):
                _issue(issues, "plan.docx.body.jc", f"body.jc 只能是 left/center/right/both/distribute，实际 {body['jc']!r}")
    lists = plan.get("lists", [])
    if not isinstance(lists, list):
        _issue(issues, "plan.docx.lists", "lists 必须是数组")
    else:
        for i, group in enumerate(lists):
            if not isinstance(group, dict):
                _issue(issues, "plan.docx.lists.item", f"lists[{i}] 必须是对象")
                continue
            _check_keys(issues, group, {"paragraph_ids", "numbering", "strip_marker", "numbering_restart", "numbering_level"}, f"lists[{i}]")
            ids = group.get("paragraph_ids")
            if not isinstance(ids, list) or not ids:
                _issue(issues, "plan.docx.lists.ids", f"lists[{i}].paragraph_ids 必须是非空数组")
            else:
                for pid in ids:
                    if not isinstance(pid, str) or pid not in para_ids:
                        _issue(issues, "plan.docx.lists.pid", f"lists[{i}] 段落 id {pid!r} 不在文档结构里")
            if group.get("numbering") not in LIST_NUMBERING:
                _issue(issues, "plan.docx.lists.numbering", f"lists[{i}].numbering 只能是 {sorted(LIST_NUMBERING)} 之一")
    structure_texts = {p["paragraph_id"]: (p.get("text") or "") for p in structure.get("paragraphs") or []}
    splits = plan.get("splits", [])
    if not isinstance(splits, list):
        _issue(issues, "plan.docx.splits", "splits 必须是数组")
    else:
        for i, item in enumerate(splits):
            if not isinstance(item, dict):
                _issue(issues, "plan.docx.splits.item", f"splits[{i}] 必须是对象")
                continue
            _check_keys(issues, item, {"paragraph_id", "before_text", "after_text", "first_part_style"}, f"splits[{i}]")
            pid = item.get("paragraph_id")
            if not isinstance(pid, str) or pid not in para_ids:
                _issue(issues, "plan.docx.splits.pid", f"splits[{i}].paragraph_id {pid!r} 不在文档结构里")
            anchor_text = item.get("before_text") or item.get("after_text")
            if not isinstance(anchor_text, str) or not anchor_text.strip():
                _issue(issues, "plan.docx.splits.anchor", f"splits[{i}] 需要 before_text 或 after_text 作为切点")
            elif pid in structure_texts and structure_texts[pid].count(anchor_text) != 1:
                _issue(issues, "plan.docx.splits.anchor", f"splits[{i}] 切点文字 {anchor_text!r} 在段落里不是唯一命中（出现 {structure_texts[pid].count(anchor_text)} 次）")
            if item.get("first_part_style") and item["first_part_style"] not in STYLE_ENUM:
                _issue(issues, "plan.docx.splits.style", f"splits[{i}].first_part_style 必须是 {sorted(STYLE_ENUM)} 之一")
    moves = plan.get("moves", [])
    if not isinstance(moves, list):
        _issue(issues, "plan.docx.moves", "moves 必须是数组")
    else:
        for i, mv in enumerate(moves):
            if not isinstance(mv, dict):
                _issue(issues, "plan.docx.moves.item", f"moves[{i}] 必须是对象")
                continue
            _check_keys(issues, mv, {"paragraph_id", "before_paragraph_id", "after_paragraph_id"}, f"moves[{i}]")
            pid = mv.get("paragraph_id")
            if not isinstance(pid, str) or pid not in movable_ids:
                _issue(issues, "plan.docx.moves.pid", f"moves[{i}].paragraph_id {pid!r} 不在文档结构里（可用段落 id 或表格 table_id）")
            target = mv.get("before_paragraph_id") or mv.get("after_paragraph_id")
            if not target:
                _issue(issues, "plan.docx.moves.dest", f"moves[{i}] 需要 before_paragraph_id 或 after_paragraph_id")
            elif target not in movable_ids:
                _issue(issues, "plan.docx.moves.dest", f"moves[{i}] 目标 id {target!r} 不在文档结构里")
            elif target == pid:
                _issue(issues, "plan.docx.moves.dest", f"moves[{i}] 不能移动到自己旁边")

    tables = plan.get("tables", [])
    if not isinstance(tables, list):
        _issue(issues, "plan.docx.tables", "tables 必须是数组")
    else:
        for i, op in enumerate(tables):
            if not isinstance(op, dict):
                _issue(issues, "plan.docx.tables.item", f"tables[{i}] 必须是对象")
                continue
            _check_keys(issues, op, ALLOWED_TABLE_KEYS, f"tables[{i}]")
            idx = op.get("table_index", 0)
            if not isinstance(idx, int) or idx < 0 or idx >= table_count:
                _issue(issues, "plan.docx.tables.index", f"tables[{i}].table_index={idx!r} 超出范围（文档共 {table_count} 张表）")


def validate_xlsx(plan: dict, structure: dict, issues: list) -> None:
    sheets = structure.get("sheets") or []
    ops = plan.get("sheets", [])
    if not isinstance(ops, list):
        _issue(issues, "plan.xlsx.sheets", "sheets 必须是数组")
        return
    for i, op in enumerate(ops):
        if not isinstance(op, dict):
            _issue(issues, "plan.xlsx.sheets.item", f"sheets[{i}] 必须是对象")
            continue
        _check_keys(issues, op, {"index", "name", "freeze", "col_widths", "header", "body", "styles", "delete_rows", "delete_cols", "insert_rows", "insert_cols"}, f"sheets[{i}]")
        idx = op.get("index", 0)
        if not isinstance(idx, int) or not (0 <= idx < len(sheets)):
            _issue(issues, "plan.xlsx.sheets.index", f"sheets[{i}].index={idx!r} 超出范围（共 {len(sheets)} 个 sheet）")
        freeze = op.get("freeze")
        if freeze is not None:
            if not isinstance(freeze, dict):
                _issue(issues, "plan.xlsx.freeze", f"sheets[{i}].freeze 必须是对象 {{rows, cols}}")
            else:
                _check_keys(issues, freeze, {"rows", "cols"}, f"sheets[{i}].freeze")
        cw = op.get("col_widths")
        if cw is not None and cw != "auto":
            if not isinstance(cw, list):
                _issue(issues, "plan.xlsx.col_widths", f"sheets[{i}].col_widths 只能是 \"auto\" 或 [{start,end,size}] 数组")
            for w in cw if isinstance(cw, list) else []:
                if not isinstance(w, dict) or not {"start", "end", "size"} <= set(w):
                    _issue(issues, "plan.xlsx.col_widths", f"sheets[{i}].col_widths 每项需要 start/end/size")
        for key in ("body", "header"):
            if key in op and not isinstance(op[key], dict):
                _issue(issues, "plan.xlsx.style", f"sheets[{i}].{key} 必须是对象")
        for key in ("delete_rows", "delete_cols", "insert_rows", "insert_cols"):
            for item in op.get(key) or []:
                if not isinstance(item, dict) or "index" not in item:
                    _issue(issues, "plan.xlsx.dimension", f"sheets[{i}].{key} 每项需要 index（可带 count/direction）")
        hdr = op.get("header")
        if hdr is not None and not isinstance(hdr, dict):
            _issue(issues, "plan.xlsx.header", f"sheets[{i}].header 必须是对象")


def validate_pptx(plan: dict, structure: dict, issues: list) -> None:
    count = structure.get("slide_count") or 0
    shape_map = {}
    for s in structure.get("slides") or []:
        for sh in s.get("shapes") or []:
            shape_map[(s.get("index"), sh.get("shape_id"))] = sh
    df = plan.get("default_font")
    if df is not None:
        if not isinstance(df, dict):
            _issue(issues, "plan.pptx.default_font", "default_font 必须是对象")
        else:
            _check_keys(issues, df, {"font_size", "latin_font", "ea_font", "font_color", "bold", "italic", "spacing"}, "default_font")
    for i, item in enumerate(plan.get("shapes") or []):
        if not isinstance(item, dict):
            _issue(issues, "plan.pptx.shapes.item", f"shapes[{i}] 必须是对象")
            continue
        _check_keys(issues, item, {"page_index", "shape_id", "font_size", "font_name", "bold", "italic", "color", "underline", "strikethrough"}, f"shapes[{i}]")
        pi = item.get("page_index")
        sid = item.get("shape_id")
        if not isinstance(pi, int) or not (0 <= pi < count):
            _issue(issues, "plan.pptx.shapes.page", f"shapes[{i}].page_index={pi!r} 超出范围（共 {count} 页）")
        elif not isinstance(sid, str) or (pi, sid) not in shape_map:
            _issue(issues, "plan.pptx.shapes.sid", f"shapes[{i}].shape_id={sid!r} 不在第 {pi} 页的形状里")
    for i, mv in enumerate(plan.get("moves") or []):
        if not isinstance(mv, dict):
            _issue(issues, "plan.pptx.moves.item", f"moves[{i}] 必须是对象")
            continue
        _check_keys(issues, mv, {"from", "to"}, f"moves[{i}]")
        for k in ("from", "to"):
            v = mv.get(k)
            if not isinstance(v, int) or not (0 <= v <= count):
                _issue(issues, "plan.pptx.moves.range", f"moves[{i}].{k}={v!r} 超出范围（共 {count} 页）")
    if "page_numbers" in plan and not isinstance(plan["page_numbers"], bool):
        _issue(issues, "plan.pptx.page_numbers", "page_numbers 必须是 true/false")
    if "fit_bounds" in plan and not isinstance(plan["fit_bounds"], bool):
        _issue(issues, "plan.pptx.fit_bounds", "fit_bounds 必须是 true/false")


def validate_pdf(plan: dict, structure: dict, issues: list) -> None:
    content_path = plan.get("content_path")
    if not isinstance(content_path, str) or not content_path.strip():
        _issue(issues, "plan.pdf.content_path", "pdf 计划必须提供 content_path（重排后的 Markdown 全文文件路径）")


def validate(plan, meta: dict, structure: dict) -> list[dict]:
    issues: list[dict] = []
    validate_common(plan, meta, issues)
    if not isinstance(plan, dict):
        return issues
    fmt = meta.get("format")
    if fmt == "md":
        validate_md(plan, structure, issues)
    elif fmt == "docx":
        validate_docx(plan, structure, issues)
    elif fmt == "xlsx":
        validate_xlsx(plan, structure, issues)
    elif fmt == "pptx":
        validate_pptx(plan, structure, issues)
    elif fmt == "pdf":
        validate_pdf(plan, structure, issues)
    return issues
