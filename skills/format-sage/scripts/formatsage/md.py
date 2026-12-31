"""Markdown：轻量解析（标题/段落/列表/代码块/引用/表格）、规范检查、抽取。"""

from __future__ import annotations

import re
from pathlib import Path

from . import common

_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
_FENCE_RE = re.compile(r"^\s*(```+|~~~+)\s*(\S*)\s*$")
_HR_RE = re.compile(r"^\s*([-*_])(?:\s*\1){2,}\s*$")
_LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
_QUOTE_RE = re.compile(r"^\s*>\s?(.*)$")
_SEP_CELL_RE = re.compile(r"^\s*:?-{1,}:?\s*$")
_EMOJI_RE = re.compile(
    "[\U0001f300-\U0001faff\u2600-\u27bf\u2b50\u2705\u26a0\u2757\u2753\u203c]"
)

MAX_PARAGRAPH_CHARS = 200  # 约 4–5 行（手机阅读）


def split_row(line: str) -> list[str]:
    """拆分 Markdown 表格行；保留单元格内转义的竖线。"""
    text = line.strip()
    if text.startswith("|"):
        text = text[1:]
    if text.endswith("|") and not text.endswith("\\|"):
        text = text[:-1]
    cells: list[str] = []
    buf = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            buf.append(text[i + 1])
            i += 2
            continue
        if ch == "|":
            cells.append("".join(buf).strip())
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    cells.append("".join(buf).strip())
    return cells


def is_separator_row(line: str) -> bool:
    if "|" not in line and "-" not in line:
        return False
    cells = split_row(line)
    return bool(cells) and all(c and _SEP_CELL_RE.match(c) for c in cells)


def parse_blocks(text: str) -> tuple[list[dict], dict]:
    """按行解析为块列表与统计。块是粗粒度结构，不追求完整 CommonMark。"""
    lines = text.splitlines()
    blocks: list[dict] = []
    headings: list[dict] = []
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue

        fence = _FENCE_RE.match(line)
        if fence:
            marker = fence.group(1)[0]
            lang = fence.group(2)
            start = i + 1
            i += 1
            closed = False
            while i < n:
                if _FENCE_RE.match(lines[i]) and lines[i].strip().startswith(marker * 3):
                    closed = True
                    break
                i += 1
            blocks.append(
                {
                    "index": len(blocks),
                    "type": "code",
                    "lang": lang,
                    "start_line": start,
                    "end_line": i + 1,
                    "lines": i - start,
                    "closed": closed,
                }
            )
            i += 1
            continue

        heading = _HEADING_RE.match(stripped)
        if heading:
            level = len(heading.group(1))
            title = heading.group(2).strip()
            item = {"index": len(blocks), "type": "heading", "level": level, "text": title, "line": i + 1}
            blocks.append(item)
            headings.append({"level": level, "text": title, "block_index": item["index"], "line": i + 1})
            i += 1
            continue

        if "|" in stripped and i + 1 < n and is_separator_row(lines[i + 1]):
            header = split_row(stripped)
            rows = []
            j = i + 2
            while j < n and lines[j].strip() and "|" in lines[j]:
                rows.append(split_row(lines[j]))
                j += 1
            blocks.append(
                {
                    "index": len(blocks),
                    "type": "table",
                    "columns": len(header),
                    "header": header,
                    "data_rows": len(rows),
                    "inconsistent_rows": [k + 1 for k, r in enumerate(rows) if len(r) != len(header)],
                    "line": i + 1,
                }
            )
            i = j
            continue

        if _HR_RE.match(line):
            blocks.append({"index": len(blocks), "type": "hr", "line": i + 1})
            i += 1
            continue

        if _QUOTE_RE.match(line):
            start = i + 1
            content = []
            while i < n and _QUOTE_RE.match(lines[i]):
                content.append(_QUOTE_RE.match(lines[i]).group(1))
                i += 1
            blocks.append(
                {
                    "index": len(blocks),
                    "type": "quote",
                    "line": start,
                    "end_line": i,
                    "lines": len(content),
                    "text": " ".join(x.strip() for x in content if x.strip())[:80],
                }
            )
            continue

        if _LIST_RE.match(line):
            start = i
            items = 0
            ordered = bool(re.match(r"^\s*\d+[.)]\s+", line))
            while i < n and (not lines[i].strip() or _LIST_RE.match(lines[i]) or lines[i].startswith(("  ", "\t"))):
                if _LIST_RE.match(lines[i]):
                    items += 1
                i += 1
            blocks.append(
                {
                    "index": len(blocks),
                    "type": "list",
                    "ordered": ordered,
                    "items": items,
                    "line": start + 1,
                }
            )
            continue

        if stripped.startswith("<"):
            start = i
            while i < n and lines[i].strip():
                i += 1
            blocks.append({"index": len(blocks), "type": "html", "line": start + 1, "text": stripped[:60]})
            continue

        start = i
        parts = []
        while i < n and lines[i].strip() and not _HEADING_RE.match(lines[i].strip()):
            if _FENCE_RE.match(lines[i]) or _QUOTE_RE.match(lines[i]) or _LIST_RE.match(lines[i]) or _HR_RE.match(lines[i]):
                break
            if "|" in lines[i] and i + 1 < n and is_separator_row(lines[i + 1]):
                break
            parts.append(lines[i])
            i += 1
        body = " ".join(parts).strip()
        blocks.append(
            {
                "index": len(blocks),
                "type": "paragraph",
                "line": start + 1,
                "chars": common.count_chars(body),
                "preview": body[:70],
            }
        )

    stats = {
        "lines": len(lines),
        "chars": common.count_chars(text),
        "headings": len(headings),
        "h1": sum(1 for h in headings if h["level"] == 1),
        "paragraphs": sum(1 for b in blocks if b["type"] == "paragraph"),
        "lists": sum(1 for b in blocks if b["type"] == "list"),
        "tables": sum(1 for b in blocks if b["type"] == "table"),
        "code_blocks": sum(1 for b in blocks if b["type"] == "code"),
        "quotes": sum(1 for b in blocks if b["type"] == "quote"),
    }
    return blocks, {"headings": headings, "stats": stats}


def rules_check(text: str, style: str = "concise") -> list[dict]:
    """规范里可用脚本判定的条目；返回检查结果列表。"""
    blocks, info = parse_blocks(text)
    headings = info["headings"]
    checks: list[dict] = []

    # 1. 一级标题唯一
    h1s = [h for h in headings if h["level"] == 1]
    checks.append(
        {
            "id": "md.single_h1",
            "ok": len(h1s) == 1,
            "severity": "error",
            "detail": f"一级标题 {len(h1s)} 个" + (f"：{', '.join('#' + ' ' + h['text'] for h in h1s)[:120]}" if h1s else ""),
        }
    )

    # 2. 标题层级不跳级，且一级标题在最前
    jump = None
    prev = 0
    for h in headings:
        level = h["level"]
        if prev == 0 and level != 1:
            jump = f"首个标题是 {level} 级（应是一级标题）：{h['text'][:40]}"
            break
        if level > prev + 1:
            jump = f"第 {h['line']} 行从 {prev} 级跳到 {level} 级：{h['text'][:40]}"
            break
        prev = level
    checks.append(
        {
            "id": "md.heading_levels",
            "ok": jump is None,
            "severity": "error",
            "detail": jump or "层级连续、不跳级",
        }
    )

    # 3. 代码围栏闭合
    unclosed = [b for b in blocks if b["type"] == "code" and not b["closed"]]
    checks.append(
        {
            "id": "md.code_fence_closed",
            "ok": not unclosed,
            "severity": "error",
            "detail": "全部闭合" if not unclosed else f"第 {', '.join(str(b['start_line']) for b in unclosed)} 行起的代码围栏未闭合",
        }
    )

    # 4. 表格：有分隔行、各行列数一致
    bad_tables = [
        b for b in blocks if b["type"] == "table" and (b["columns"] < 2 or b["inconsistent_rows"])
    ]
    checks.append(
        {
            "id": "md.table_shape",
            "ok": not bad_tables,
            "severity": "error",
            "detail": "表格均带对齐行、列数一致"
            if not bad_tables
            else "; ".join(
                f"第 {b['line']} 行表格列数 {b['columns']}，异常数据行 {b['inconsistent_rows'] or '少于 2 列'}"
                for b in bad_tables
            ),
        }
    )

    # 5. 段落长度（提示级）
    long_paras = [b for b in blocks if b["type"] == "paragraph" and b["chars"] > MAX_PARAGRAPH_CHARS]
    checks.append(
        {
            "id": "md.paragraph_length",
            "ok": not long_paras,
            "severity": "warning",
            "detail": f"没有超过 {MAX_PARAGRAPH_CHARS} 字的段落"
            if not long_paras
            else "; ".join(f"第 {b['line']} 行段落 {b['chars']} 字" for b in long_paras[:5]),
        }
    )

    # 6. 简洁版不用 emoji（提示级）
    emoji_hits = []
    if style == "concise":
        for b in blocks:
            if b["type"] in ("heading", "paragraph") and _EMOJI_RE.search(b.get("text", "") or b.get("preview", "")):
                emoji_hits.append(b.get("line") or b.get("line"))
    checks.append(
        {
            "id": "md.emoji_concise",
            "ok": not emoji_hits,
            "severity": "warning",
            "detail": "未使用 emoji" if not emoji_hits else f"第 {', '.join(str(x) for x in emoji_hits[:6])} 行含 emoji（简洁版不用）",
        }
    )

    # 7. 视平台元素（简洁版不用高亮 ==..==、下划线 <u>）与代码块语言标注
    platform_hits = []
    no_lang = []
    for b in blocks:
        if b["type"] in ("heading", "paragraph"):
            text_b = b.get("text", "") or b.get("preview", "")
            if "==" in text_b and text_b.count("==") >= 2:
                platform_hits.append(b.get("line"))
            if "<u>" in text_b:
                platform_hits.append(b.get("line"))
    for b in blocks:
        if b["type"] == "code" and not b.get("lang"):
            no_lang.append(b.get("start_line"))
    checks.append(
        {
            "id": "md.no_platform_elements",
            "ok": not platform_hits,
            "severity": "warning",
            "detail": "未使用高亮/下划线等视平台元素" if not platform_hits else f"第 {', '.join(str(x) for x in platform_hits[:6])} 行使用了 ==高亮== 或 <u> 下划线（简洁版建议去掉）",
        }
    )
    checks.append(
        {
            "id": "md.code_block_lang",
            "ok": not no_lang,
            "severity": "warning",
            "detail": "代码块均标注语言" if not no_lang else f"第 {', '.join(str(x) for x in no_lang[:6])} 行代码块缺语言标注",
        }
    )
    return checks


def read_text(path: Path) -> str:
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            text = raw.decode(enc)
            return text.replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeDecodeError:
            continue
    raise ValueError("无法按 UTF-8 或 GB18030 解码该 Markdown 文件")


def extract_data(source: Path) -> tuple[dict, str]:
    """返回 (structure, text)。"""
    text = read_text(source)
    blocks, info = parse_blocks(text)
    structure = {
        "format": "md",
        "source_name": source.name,
        "stats": info["stats"],
        "headings": info["headings"],
        "blocks": blocks,
    }
    return structure, text


def tokens_of(text: str) -> dict:
    return common.extract_tokens(common.strip_md_markers(text))
