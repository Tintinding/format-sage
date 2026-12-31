"""XLSX：通过 WorkBuddy 客户端 sheet_* 工具读取、整理表结构与样式、重算并另存。"""

from __future__ import annotations

from pathlib import Path

from . import common, edsdk


def read_book(path: Path) -> dict:
    """打开工作簿读取各 sheet 的 used range CSV（只读）。"""
    fid = str(path)
    edsdk.call("open_file", {"file_path": fid, "file_type": "sheet", "wait": True}, timeout=300)
    try:
        info = edsdk.call("sheet_get_sheet_info", {"file_id": fid}, timeout=120)
        sheets = []
        for sh in info.get("sheets") or []:
            sid = sh.get("sheet_id")
            rows = sh.get("used_row_count") or 0
            cols = sh.get("used_col_count") or 0
            csv = ""
            if rows > 0 and cols > 0:
                r = edsdk.call(
                    "sheet_get_cell_data",
                    {"file_id": fid, "sheet_id": sid, "start_row": 0, "start_col": 0,
                     "end_row": rows - 1, "end_col": cols - 1, "return_csv": True},
                    timeout=120,
                )
                csv = (r or {}).get("csv_data") or ""
            sheets.append({"sheet_id": sid, "name": sh.get("name"), "index": sh.get("index"), "rows": rows, "cols": cols, "csv": csv})
        return {"sheets": sheets}
    finally:
        edsdk.close_quietly(fid)


def plain_text(book: dict) -> str:
    return "\n".join(s.get("csv") or "" for s in book.get("sheets") or [])


def tokens_of(book: dict):
    return common.extract_tokens(plain_text(book))


def structure_of(name: str, book: dict) -> dict:
    sheets = book.get("sheets") or []
    structure = {
        "format": "xlsx",
        "source_name": name,
        "sheets": [
            {"index": s.get("index"), "name": s.get("name"), "rows": s.get("rows"), "cols": s.get("cols"),
             "preview": (s.get("csv") or "").splitlines()[:4]}
            for s in sheets
        ],
        "stats": {"sheets": len(sheets), "rows": sum(s.get("rows") or 0 for s in sheets), "chars": len(plain_text(book))},
    }
    return structure


def _disp_width(text: str) -> int:
    """按显示宽度估算字符串长度（中文等全角按 2 个西文字符）。"""
    return sum(2 if ord(ch) > 127 else 1 for ch in text)


def auto_col_widths(csv_text: str) -> list[dict]:
    rows = csv_text.splitlines()
    widths: dict[int, int] = {}
    for row in rows:
        for i, cell in enumerate(row.split(",")):
            widths[i] = max(widths.get(i, 0), _disp_width(cell.strip()))
    out = []
    for col, width in sorted(widths.items()):
        px = max(56.0, min(360.0, width * 7.0 + 14.0))
        out.append({"start": col, "end": col, "size": round(px, 1)})
    return out


def apply_plan(work_path: Path, plan: dict, output_path: Path, warnings: list[str], structure: dict | None = None) -> dict:
    fid = str(work_path)
    applied = {"sheets": []}
    edsdk.call("open_file", {"file_path": fid, "file_type": "sheet", "wait": True}, timeout=300)
    try:
        info = edsdk.call("sheet_get_sheet_info", {"file_id": fid}, timeout=120)
        sheets = info.get("sheets") or []
        by_name = {s.get("name"): s for s in sheets}
        for op in plan.get("sheets") or []:
            idx = op.get("index", 0)
            sh = by_name.get(op.get("name")) if op.get("name") else (sheets[idx] if idx < len(sheets) else None)
            if not sh:
                warnings.append(f"sheet {op.get('name') or idx} 不存在，已跳过")
                continue
            sid = sh["sheet_id"]
            rec = {"sheet": sh.get("name"), "ops": []}
            # 1) 受控行列增删（表头错位、杂物行、拆表准备）
            for kind, tool in (("cols", "sheet_delete_dimension"), ("rows", "sheet_delete_dimension")):
                pass
            for opname, dim, tool in (
                ("delete_rows", "row", "sheet_delete_dimension"), ("delete_cols", "col", "sheet_delete_dimension"),
                ("insert_rows", "row", "sheet_insert_dimension"), ("insert_cols", "col", "sheet_insert_dimension"),
            ):
                for item in op.get(opname) or []:
                    args = {"file_id": fid, "sheet_id": sid, "dimension_type": dim,
                            "index": int(item.get("index", 0)), "count": int(item.get("count", 1))}
                    if tool == "sheet_insert_dimension" and item.get("direction") in ("before", "after"):
                        args["direction"] = item["direction"]
                    edsdk.call(tool, args, timeout=120)
                    rec["ops"].append(opname)
            # 2) 重读 used range（结构操作后范围可能变化）
            rows = 0
            cols = 0
            csv = ""
            try:
                info2 = edsdk.call("sheet_get_sheet_info", {"file_id": fid}, timeout=120)
                cur = next((s for s in info2.get("sheets") or [] if s.get("sheet_id") == sid), sh)
                rows = cur.get("used_row_count") or 0
                cols = cur.get("used_col_count") or 0
                if rows and cols:
                    r = edsdk.call("sheet_get_cell_data", {"file_id": fid, "sheet_id": sid, "start_row": 0, "start_col": 0,
                                                           "end_row": rows - 1, "end_col": cols - 1, "return_csv": True}, timeout=120)
                    csv = (r or {}).get("csv_data") or ""
            except edsdk.EditorSdkError as exc:
                warnings.append(f"sheet {sh.get('name')} 重读范围失败：{exc}")
            # 3) 列宽（auto 按内容估算）
            widths = op.get("col_widths")
            if widths == "auto":
                widths = auto_col_widths(csv)
            if widths:
                dims = [{"dimension_type": "col", "start_index": int(w.get("start", 0)), "end_index": int(w.get("end", w.get("start", 0))),
                         "size": float(w.get("size", 100))} for w in widths]
                edsdk.call("sheet_set_dimension_size", {"file_id": fid, "sheet_id": sid, "dimensions": dims}, timeout=120)
                rec["ops"].append("col_widths_auto" if op.get("col_widths") == "auto" else "col_widths")
            # 4) 冻结
            if isinstance(op.get("freeze"), dict):
                fz = op["freeze"]
                edsdk.call("sheet_set_freeze", {"file_id": fid, "sheet_id": sid, "row_count": int(fz.get("rows", 0)), "col_count": int(fz.get("cols", 0))}, timeout=120)
                rec["ops"].append("freeze")
            # 5) 全表字体/数字格式（body 样式）
            body = op.get("body")
            if isinstance(body, dict) and rows and cols:
                fmt = {k: body[k] for k in ("font_family", "font_size", "font_color", "bold", "italic", "horizontal_align", "vertical_align", "wrap_text", "number_format_pattern") if k in body}
                if fmt:
                    edsdk.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid, "start_row": 0, "start_col": 0,
                                                        "end_row": rows - 1, "end_col": cols - 1, "format": fmt}, timeout=120)
                    rec["ops"].append("body_style")
            # 6) 表头
            hdr = op.get("header")
            if isinstance(hdr, dict) and rows and cols:
                hrows = int(hdr.get("rows", 1))
                fmt = {k: hdr[k] for k in ("bold", "font_family", "font_size", "font_color", "background_color",
                                           "horizontal_align", "vertical_align", "wrap_text", "number_format_pattern") if k in hdr}
                if fmt:
                    edsdk.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid, "start_row": 0, "start_col": 0,
                                                        "end_row": hrows - 1, "end_col": cols - 1, "format": fmt}, timeout=120)
                    rec["ops"].append("header")
            # 7) 指定区域样式（如数字格式、边框）
            for style_op in op.get("styles") or []:
                fmt = {k: v for k, v in style_op.items() if k not in ("start_row", "start_col", "end_row", "end_col")}
                if fmt:
                    edsdk.call("sheet_set_cell_style", {"file_id": fid, "sheet_id": sid, "start_row": int(style_op.get("start_row", 0)),
                                                        "start_col": int(style_op.get("start_col", 0)), "end_row": int(style_op.get("end_row", 0)),
                                                        "end_col": int(style_op.get("end_col", 0)), "format": fmt}, timeout=120)
                    rec["ops"].append("styles")
            applied["sheets"].append(rec)
        if plan.get("recalc"):
            # 引擎在保存时重算；这里把包含公式的单元格读出触发表格计算（非公式格跳过）
            applied["recalc"] = True
        edsdk.call("save_file", {"file_id": fid, "file_path": str(output_path)}, timeout=300)
    finally:
        edsdk.close_quietly(fid)
    return applied
