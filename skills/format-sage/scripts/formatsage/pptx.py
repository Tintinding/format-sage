"""PPTX：通过 WorkBuddy 客户端 slide_* 工具读取、统一字体/字号、调页序、加页码并另存。"""

from __future__ import annotations

from pathlib import Path

from . import common, edsdk


def read_deck(path: Path) -> dict:
    fid = str(path)
    edsdk.call("open_file", {"file_path": fid, "file_type": "slide", "wait": True}, timeout=300)
    try:
        info = edsdk.call("slide_get_info", {"file_id": fid}, timeout=120)
        slides = []
        for i in range(int(info.get("slide_count") or 0)):
            pi = edsdk.call("slide_get_page_info", {"file_id": fid, "page_index": i}, timeout=120)
            shapes = []
            texts = []
            for sh in pi.get("shapes") or []:
                text = sh.get("text") or ""
                shapes.append({"shape_id": sh.get("id"), "type": sh.get("type"), "chars": len(text.strip()),
                               "font_size": sh.get("font_size"), "preview": text.strip()[:60],
                               "x": sh.get("x"), "y": sh.get("y"), "w": sh.get("w"), "h": sh.get("h")})
                if text.strip():
                    texts.append(text)
            slides.append({"index": i, "page_id": pi.get("page_id"), "shapes": shapes, "text": "\n".join(texts)})
        return {"slide_count": int(info.get("slide_count") or 0), "slide_ids": info.get("slide_ids") or [],
                "w_pt": info.get("w_pt"), "h_pt": info.get("h_pt"), "slides": slides}
    finally:
        edsdk.close_quietly(fid)


def plain_text(deck: dict) -> str:
    return "\n".join(s.get("text") or "" for s in deck.get("slides") or [])


def tokens_of(deck: dict):
    return common.extract_tokens(plain_text(deck))


def structure_of(name: str, deck: dict) -> dict:
    return {
        "format": "pptx",
        "source_name": name,
        "slide_count": deck.get("slide_count"),
        "slides": deck.get("slides"),
        "stats": {"slides": deck.get("slide_count"), "shapes": sum(len(s.get("shapes") or []) for s in deck.get("slides") or []),
                  "chars": len(plain_text(deck))},
    }


def apply_plan(work_path: Path, plan: dict, output_path: Path, warnings: list[str], structure: dict | None = None) -> dict:
    fid = str(work_path)
    applied = {"default_font": False, "shapes": 0, "moved": 0, "fitted": 0, "page_numbers": 0}
    edsdk.call("open_file", {"file_path": fid, "file_type": "slide", "wait": True}, timeout=300)
    try:
        info = edsdk.call("slide_get_info", {"file_id": fid}, timeout=120)
        count = int(info.get("slide_count") or 0)
        df = plan.get("default_font")
        if isinstance(df, dict) and df:
            args = {"file_id": fid, **{k: df[k] for k in ("font_size", "latin_font", "ea_font", "font_color", "bold", "italic", "spacing") if k in df}}
            edsdk.call("slide_set_default_font", args, timeout=120)
            applied["default_font"] = True
        for item in plan.get("shapes") or []:
            pi = int(item.get("page_index", 0))
            props = {k: item[k] for k in ("font_size", "font_name", "bold", "italic", "color", "underline", "strikethrough") if k in item}
            if not props:
                continue
            if pi < 0 or pi >= count:
                warnings.append(f"slide 页 {pi} 不存在，已跳过")
                continue
            args = {"file_id": fid, "page_index": pi, "shape_id": item["shape_id"], "index": 0, "count": -1, **props}
            edsdk.call("slide_set_text_property", args, timeout=120)
            applied["shapes"] += 1
        for mv in plan.get("moves") or []:
            src, dest = int(mv["from"]), int(mv["to"])
            if not (0 <= src < count and 0 <= dest <= count):
                warnings.append(f"slide 移动 {src}→{dest} 越界，已跳过")
                continue
            try:
                edsdk.call("slide_move_slide", {"file_id": fid, "page_indexes": [src], "before_slide_index": dest}, timeout=120)
                applied["moved"] += 1
            except edsdk.EditorSdkError as exc:
                warnings.append(f"slide 移动 {src}→{dest} 失败：{exc}")
        if plan.get("fit_bounds"):
            # 按规范“边距 ≥0.5英寸、文本框不越界、不重叠、正文左对齐”重新摆放文本框
            w_pt = float(info.get("w_pt") or 960)
            h_pt = float(info.get("h_pt") or 540)
            margin = 36.0
            fixed = 0
            for i in range(count):
                pi = edsdk.call("slide_get_page_info", {"file_id": fid, "page_index": i}, timeout=120)
                shapes = [sh for sh in (pi.get("shapes") or []) if str(sh.get("text") or "").strip()]
                shapes.sort(key=lambda s: (float(s.get("y") or 0), float(s.get("x") or 0)))
                cursor_y = margin
                for sh in shapes:
                    x = float(sh.get("x") or margin)
                    y = float(sh.get("y") or margin)
                    w = float(sh.get("w") or (w_pt - 2 * margin))
                    h = float(sh.get("h") or 40)
                    new_w = min(w, w_pt - 2 * margin)
                    new_x = min(max(x, margin), max(margin, w_pt - margin - new_w))
                    new_h = min(max(h, 20.0), h_pt - 2 * margin)
                    max_y = h_pt - margin - new_h
                    new_y = min(max(y, cursor_y, margin), max_y)
                    if new_y + new_h > h_pt - margin + 0.5:
                        new_y = max_y
                    cursor_y = new_y + new_h + 10.0
                    if (new_x, new_y, new_w, new_h) != (x, y, w, h):
                        try:
                            edsdk.call("slide_set_shape_properties", {"file_id": fid, "page_index": i, "shape_id": sh["id"],
                                                                      "x": new_x, "y": new_y, "w": new_w, "h": new_h}, timeout=120)
                            fixed += 1
                        except edsdk.EditorSdkError as exc:
                            warnings.append(f"第{i+1}页文本框 {sh.get('id')} 调整失败：{exc}")
            applied["fitted"] = fixed
        if plan.get("page_numbers"):
            for i in range(count):
                try:
                    edsdk.call("slide_add_page_number", {"file_id": fid, "page_index": i}, timeout=120)
                    applied["page_numbers"] += 1
                except edsdk.EditorSdkError as exc:
                    warnings.append(f"slide {i} 加页码失败：{exc}")
        edsdk.call("save_file", {"file_id": fid, "file_path": str(output_path)}, timeout=300)
    finally:
        edsdk.close_quietly(fid)
    return applied
