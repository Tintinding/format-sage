"""保真比对 + 规范检查 + 几何检查 + 转图渲染，给出可回读的结论。"""

from __future__ import annotations

import re

import json
import shutil
import subprocess
import sys
from collections import Counter
from pathlib import Path

import shutil
import tempfile

from . import common, docx, edsdk, md, pdf, pptx, runctx, xlsx

STYLE_TO_LEVEL = {
    "HEADING_1": 1,
    "HEADING_2": 2,
    "HEADING_3": 3,
    "NORMAL_TEXT": None,
    "TITLE": None,
    "SUBTITLE": None,
}


def _fidelity_check(before: dict, after_tokens: Counter) -> tuple[dict, dict]:
    before_counter = Counter(before)
    result = common.fidelity(before_counter, after_tokens)
    detail = (
        "内容令牌（数字 / 链接 / 邮箱）与原文一致"
        if result["ok"]
        else "缺失：{}；新增：{}".format(
            ", ".join(f"{m['token']}×{m['expected'] - m['actual']}" for m in result["missing"][:12]) or "无",
            ", ".join(f"{a['token']}×{a['actual'] - a['expected']}" for a in result["added"][:12]) or "无",
        )
    )
    check = {"id": "fidelity.tokens", "ok": result["ok"], "severity": "error", "detail": detail}
    return result, check


def _render(pdf_path: Path, out_dir: Path) -> dict:
    """用 workbuddy-pdf 把 PDF 逐页转 PNG。"""
    exe = shutil.which("workbuddy-pdf") or shutil.which("workbuddy-pdf.exe")
    info = {"pdf_path": str(pdf_path), "pages": 0, "png_dir": None, "png_pages": [], "ok": False, "detail": ""}
    if not exe:
        info["detail"] = "未找到 workbuddy-pdf，跳过转图"
        return info
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        proc = subprocess.run(
            [exe, str(pdf_path), str(out_dir), "-f", "png"],
            capture_output=True,
            text=True,
            timeout=300,
            encoding="utf-8",
            errors="replace",
        )
    except (OSError, subprocess.SubprocessError) as exc:
        info["detail"] = f"转图失败：{exc}"
        return info
    pngs = sorted(str(p) for p in out_dir.glob("*.png"))
    info["png_dir"] = str(out_dir)
    info["png_pages"] = pngs
    info["pages"] = len(pngs)
    info["ok"] = proc.returncode == 0 and bool(pngs)
    info["detail"] = f"导出 PDF 后转出 {len(pngs)} 页 PNG" if info["ok"] else (proc.stderr or proc.stdout or "转图失败")[:300]
    return info


def verify_md(run_path: Path, meta: dict, plan: dict) -> dict:
    baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
    output = Path(meta["output_path"])
    text = md.read_text(output)
    tokens_after = Counter(md.tokens_of(text))
    fidelity, check = _fidelity_check(baseline["tokens"], tokens_after)
    checks = [check] + md.rules_check(text, plan.get("style") or "concise")
    passed = all(c["ok"] for c in checks if c["severity"] == "error")
    return {
        "format": "md",
        "output_path": str(output),
        "checks": checks,
        "fidelity": fidelity,
        "pass": passed,
    }


def verify_docx(run_path: Path, meta: dict, plan: dict, warnings: list[str]) -> dict:
    baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
    output = Path(meta["output_path"])
    doc = docx.read_document(output)
    model = doc["model"]
    tokens_after = Counter(docx.tokens_of(model))
    fidelity, fcheck = _fidelity_check(baseline["tokens"], tokens_after)
    checks = [fcheck]

    paragraphs = docx.paragraphs_from_model(model)
    headings = [p for p in paragraphs if p["type"] == "Heading"]
    h1 = [h for h in headings if h["heading_level"] == 1]

    # 1. 一级标题唯一
    checks.append(
        {
            "id": "docx.single_h1",
            "ok": len(h1) <= 1,
            "severity": "error",
            "detail": f"一级标题 {len(h1)} 个",
        }
    )

    # 2. 标题层级不跳级
    jump = None
    prev = 0
    for h in headings:
        level = h["heading_level"]
        if prev == 0 and level != 1:
            jump = f"首个标题是 {level} 级：{h['text'][:40]}"
            break
        if level > prev + 1:
            jump = f"标题从 {prev} 级跳到 {level} 级：{h['text'][:40]}"
            break
        prev = level
    checks.append(
        {
            "id": "docx.heading_levels",
            "ok": jump is None,
            "severity": "error",
            "detail": jump or "标题层级连续、不跳级",
        }
    )

    # 3. 计划里的段落样式是否落实（被移动过的段落会换新 id，用 apply 记录的 id_map 换算）
    id_map = (meta.get("applied") or {}).get("id_map") or {}

    def remap(pid: str) -> str:
        return id_map.get(pid, pid)

    by_id = {p["paragraph_id"]: p for p in paragraphs}
    expected = plan.get("blocks") or []
    missing_ids = []
    mismatched = []
    matched = 0
    for block in expected:
        para = by_id.get(remap(block["paragraph_id"]))
        if para is None:
            missing_ids.append(block["paragraph_id"])
            continue
        want = block["named_style"]
        want_level = STYLE_TO_LEVEL.get(want)
        style_name = (para["style"] or "").lower()
        if want.startswith("HEADING_"):
            ok = para["type"] == "Heading" and para["heading_level"] == want_level
        elif want == "NORMAL_TEXT":
            ok = para["type"] == "Paragraph"
        elif want == "TITLE":
            ok = para["type"] == "Title" or "title" in style_name
        else:  # SUBTITLE
            ok = para["type"] == "Subtitle" or "subtitle" in style_name
        if ok:
            matched += 1
        else:
            mismatched.append(f"{block['paragraph_id']}→{para['style'] or para['type']}")
    if missing_ids:
        warnings.append(f"复检时未找到 {len(missing_ids)} 个段落 id（{', '.join(missing_ids[:5])}），样式落实以已找到的为准")
    checks.append(
        {
            "id": "docx.style_applied",
            "ok": not mismatched,
            "severity": "error",
            "detail": (
                f"计划 {len(expected)} 段，已落实 {matched} 段"
                if not mismatched
                else f"未落实：{'; '.join(mismatched[:10])}"
            ),
        }
    )

    # 3.5 标题字号层级：H1 ≥ H2 ≥ H3（只比较文档里实际用到的级别）
    sizes = {}
    for style in ((model.get("styles") or {}).get("style") or {}).values():
        name = style.get("name")
        if isinstance(name, dict):
            name = name.get("val")
        m = re.match(r"heading\s*(\d)$", str(name or ""), re.I)
        if not m:
            continue
        sz = (style.get("r_pr") or {}).get("sz")
        if isinstance(sz, dict):
            sz = sz.get("val")
        if isinstance(sz, (int, float)) and sz > 0:
            sizes[int(m.group(1))] = round(float(sz) / 20.0, 1)
    used = sorted({p["heading_level"] for p in paragraphs if p["type"] == "Heading" and p.get("heading_level")})
    hierarchy_bad = []
    for a, b in zip(used, used[1:]):
        if a in sizes and b in sizes and not (sizes[a] > sizes[b]):
            hierarchy_bad.append(f"H{a}={sizes[a]}pt 应大于 H{b}={sizes[b]}pt")
    if used:
        checks.append({"id": "docx.heading_font_hierarchy", "ok": not hierarchy_bad, "severity": "error",
                       "detail": "标题字号逐级递减（" + "、".join(f"H{k}={sizes.get(k)}pt" for k in used) + "）" if not hierarchy_bad else "; ".join(hierarchy_bad)})

    # 4. 页面与页面号、目录是否生效
    geo = docx.geometry_of(doc)
    page = plan.get("page") or {}
    margin_args = {k: page[k] for k in docx.PAGE_FIELDS if k in page}
    if margin_args:
        sections = geo["sections"]
        targets = sections[:1] if plan.get("page_sections") == "first" else sections
        bad = []
        for s in targets:
            for k, v in margin_args.items():
                want = {"top_margin": "top", "bottom_margin": "bottom", "left_margin": "left", "right_margin": "right"}[k]
                actual = s["margins_pt"].get(want)
                if actual is None or abs(float(actual) - float(v)) > 1.0:
                    bad.append(f"节{s.get('section_index')} {want}={actual}（期望 {v}）")
        checks.append(
            {
                "id": "docx.page_margins",
                "ok": not bad,
                "severity": "error",
                "detail": "节边距已按计划生效" if not bad else "; ".join(bad[:6]),
            }
        )

    if (plan.get("page_number") or {}).get("enabled"):
        ok = geo["has_page_number_field"]
        checks.append(
            {
                "id": "docx.page_number",
                "ok": ok,
                "severity": "error",
                "detail": "已插入 PAGE 页码域" if ok else "未检测到 PAGE 页码域",
            }
        )
    if (plan.get("toc") or {}).get("enabled"):
        ok = geo["has_toc_field"]
        checks.append(
            {
                "id": "docx.toc",
                "ok": ok,
                "severity": "error",
                "detail": "已插入目录域（页码需在 Word 中更新域后显示）" if ok else "未检测到目录域",
            }
        )

    # 5. 表格是否越出版心
    overflow = []
    for t in (doc.get("tables") or {}).get("tables") or []:
        if not isinstance(t, dict):
            continue
        width = t.get("width_dxa") or t.get("width") or None
        if isinstance(width, dict):
            width = width.get("value") if width.get("type") == "dxa" else None
        if isinstance(width, (int, float)) and geo["sections"]:
            s0 = geo["sections"][0]
            page_w = (s0.get("page_pt") or {}).get("width") or 595.3
            margins = s0.get("margins_pt") or {}
            usable = page_w - (margins.get("left") or 0) - (margins.get("right") or 0)
            if width / 20.0 > usable + 1.0:
                overflow.append(f"表格宽 {width / 20.0:.1f}pt > 版心 {usable:.1f}pt")
    checks.append(
        {
            "id": "docx.table_width",
            "ok": not overflow,
            "severity": "error",
            "detail": "表格宽度未超出版心" if not overflow else "; ".join(overflow[:5]),
        }
    )

    # 5.5 重建式重排的落实检查（清直接格式 / 删空段 / 正文归一）
    if plan.get("clean_format"):
        direct_keys = {"sz", "b", "i", "u", "color", "highlight", "rFonts", "strike", "strike_through", "vert_align", "shd"}
        bad_runs = 0
        for run in model.get("runs") or []:
            prop = run.get("property") or {}
            hit = any(k in prop for k in direct_keys)
            fonts = prop.get("r_fonts")
            if isinstance(fonts, dict) and set(fonts) - {"hint"}:  # 仅带 hint 不算直接字体
                hit = True
            if hit:
                bad_runs += 1
        checks.append(
            {
                "id": "docx.no_direct_run_format",
                "ok": bad_runs == 0,
                "severity": "error",
                "detail": "正文与标题均已清除直接字符格式（字体/字号/颜色/加粗等）"
                if bad_runs == 0
                else f"仍有 {bad_runs} 个 run 带直接字符格式",
            }
        )
    body_spec = plan.get("body")
    if body_spec:
        text_all = model.get("text") or ""
        skip_ids = {remap(b["paragraph_id"]) for b in (plan.get("blocks") or []) if b.get("named_style", "").startswith(("HEADING_", "TITLE", "SUBTITLE"))}
        skip_ids |= {remap(pid) for g in (plan.get("lists") or []) for pid in (g.get("paragraph_ids") or [])}
        skip_ids |= {s.get("new_paragraph_id") for s in ((meta.get("applied") or {}).get("split") or []) if s.get("new_paragraph_id")}
        smap = docx._style_map(model)
        bad_body = []
        checked = 0
        expected_line = body_spec.get("line_spacing")
        for pgh in model.get("paragraphs") or []:
            prop = pgh.get("property") or {}
            pid = prop.get("para_id")
            if not pid or pid in skip_ids:
                continue
            style_id = (prop.get("p_style") or {}).get("val")
            style_name = (smap.get(style_id or "", {}).get("name") or "").lower()
            if style_name.startswith("toc") or style_name.startswith("heading") or style_name == "title":
                continue
            if not docx.common.strip_ooxml_fields(text_all[pgh.get("range_begin", 0) : pgh.get("range_end", 0)]).strip():
                continue
            checked += 1
            ind = prop.get("ind") or {}
            first_line = ind.get("first_line") or 0
            left_ind = ind.get("left") or 0
            spacing = prop.get("spacing") or {}
            line = spacing.get("line")
            jc = prop.get("jc") or {}
            jc_val = jc.get("val") if isinstance(jc, dict) else jc
            problems = []
            if first_line and float(first_line) > 1:
                problems.append(f"首行缩进 {first_line}")
            if left_ind and float(left_ind) > 1:
                problems.append(f"左缩进 {left_ind}")
            if expected_line is not None and (body_spec.get("line_spacing_rule") in (None, 1)) and line != int(round(float(expected_line) * 240)):
                problems.append(f"行距 {line}")
            if body_spec.get("jc") and jc_val and str(jc_val).split("Wml_")[-1] != str(body_spec["jc"]).lower():
                problems.append(f"对齐 {jc_val}")
            if problems:
                bad_body.append(pid + "：" + "/".join(problems))
        checks.append(
            {
                "id": "docx.body_normalized",
                "ok": not bad_body,
                "severity": "error",
                "detail": f"{checked} 个正文段落已统一对齐/行距/缩进" if not bad_body else "未归一：" + "; ".join(bad_body[:8]),
            }
        )

    # 6. 转图自检：引擎导出 PDF → 出图
    render = {"ok": False, "pdf_path": None, "pages": 0, "png_pages": [], "detail": "未执行"}
    pdf_path = run_path / "render.pdf"
    try:
        docx.export_pdf(output, pdf_path)
        render = _render(pdf_path, run_path / "pages")
    except Exception as exc:  # noqa: BLE001 - 渲染失败只影响转图结论，不影响其他校验
        render["detail"] = f"导出 PDF 失败：{exc}"
        warnings.append(render["detail"])
    passed = all(c["ok"] for c in checks if c["severity"] == "error")

    return {
        "format": "docx",
        "output_path": str(output),
        "checks": checks,
        "fidelity": fidelity,
        "geometry": {
            "page_style": geo["page_style"],
            "sections": geo["sections"],
            "style_font_sizes_pt": geo["style_font_sizes_pt"],
            "has_page_number_field": geo["has_page_number_field"],
            "has_toc_field": geo["has_toc_field"],
        },
        "render": render,
        "pass": passed,
    }


def verify_xlsx(run_path: Path, meta: dict, plan: dict, warnings: list[str]) -> dict:
    baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
    output = Path(meta["output_path"])
    book = xlsx.read_book(output)
    fidelity, check = _fidelity_check(baseline["tokens"], Counter(xlsx.tokens_of(book)))
    checks = [check]
    before = [(s["name"], s["rows"], s["cols"]) for s in baseline.get("sheets") or []]
    after_struct = xlsx.structure_of(output.name, book)
    after = [(s["name"], s["rows"], s["cols"]) for s in after_struct["sheets"]]
    checks.append({"id": "xlsx.sheets", "ok": before == after, "severity": "error",
                   "detail": "sheet 数量、名称与数据范围未变" if before == after else f"sheet 结构变化：{before} → {after}"})
    # 公式错误门禁：任何单元格值出现 Excel 错误码即不通过
    err_re = re.compile(r"(?<![A-Za-z])(#DIV/0!|#REF!|#NAME\?|#VALUE!|#N/A|#NUM!|#NULL!)(?![A-Za-z])")
    bad_cells = [line for line in xlsx.plain_text(book).splitlines() if err_re.search(line)]
    checks.append({"id": "xlsx.formula_errors", "ok": not bad_cells, "severity": "error",
                   "detail": "无公式错误值（#DIV/0!/#REF!/#NAME? 等）" if not bad_cells else f"发现 {len(bad_cells)} 行含错误值：{bad_cells[:2]}"})
    # 字体一致：计划 sheet 指定 body.font_family 时抽查全表
    font_issues = []
    for op in plan.get("sheets") or []:
        body = op.get("body") if isinstance(op.get("body"), dict) else {}
        fam = body.get("font_family")
        if not fam:
            continue
        want_name = op.get("name")
        ws = next((s for s in book.get("sheets") or [] if (want_name is None or s.get("name") == want_name) and (op.get("index", 0) == s.get("index") or want_name)), None)
        if not ws or not ws.get("rows") or not ws.get("cols"):
            continue
        try:
            st = docx_edsdk_call_style(output, ws["sheet_id"], ws["rows"], ws["cols"])
            bad = {c.get("font_family") for c in st.get("cells") or [] if c.get("font_family") and c.get("font_family") != fam}
            if bad:
                font_issues.append(f"{ws.get('name')}: 出现 {sorted(bad)[:3]}")
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"字体抽查失败：{exc}")
    if any(isinstance(op.get("body"), dict) and op["body"].get("font_family") for op in plan.get("sheets") or []):
        checks.append({"id": "xlsx.font_consistent", "ok": not font_issues, "severity": "error",
                       "detail": "全表字体与计划一致" if not font_issues else "字体不一致：" + "; ".join(font_issues[:3])})
    passed = all(c["ok"] for c in checks if c["severity"] == "error")
    return {"format": "xlsx", "output_path": str(output), "checks": checks, "fidelity": fidelity, "pass": passed}


def docx_edsdk_call_style(path: Path, sheet_id: str, rows: int, cols: int) -> dict:
    """读取 used range 的单元格样式（用于字体一致性抽查）。"""
    import shutil as _shutil
    import tempfile as _tempfile
    from . import edsdk as _edsdk
    with _tempfile.TemporaryDirectory(prefix="formatsage-style-") as tmp:
        src = Path(tmp) / "in.xlsx"
        _shutil.copyfile(path, src)
        fid = str(src)
        _edsdk.call("open_file", {"file_path": fid, "file_type": "sheet", "wait": True})
        try:
            return _edsdk.call("sheet_get_cell_style", {"file_id": fid, "sheet_id": sheet_id, "start_row": 0, "start_col": 0,
                                                        "end_row": rows - 1, "end_col": cols - 1}, timeout=120)
        finally:
            _edsdk.close_quietly(fid)


def verify_pptx(run_path: Path, meta: dict, plan: dict, warnings: list[str]) -> dict:
    baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
    output = Path(meta["output_path"])
    deck = pptx.read_deck(output)
    fidelity, check = _fidelity_check(baseline["tokens"], Counter(pptx.tokens_of(deck)))
    checks = [check]
    expect = baseline.get("slide_count")
    ok = expect == deck.get("slide_count")
    checks.append({"id": "pptx.slide_count", "ok": ok, "severity": "error",
                   "detail": f"页数未变（{deck.get('slide_count')} 页）" if ok else f"页数变化：{expect} → {deck.get('slide_count')}"})
    # 内容 QA：残留占位符
    raw_text = pptx.plain_text(deck)
    bad_ph = re.findall(r"(?i)(lorem|ipsum|\bTODO\b|x{3,}|\[insert)", raw_text)
    checks.append({"id": "pptx.no_placeholder", "ok": not bad_ph, "severity": "error",
                   "detail": "无残留占位内容" if not bad_ph else f"发现占位内容：{bad_ph[:5]}"})
    # 几何门禁：边距 ≥ 0.5″(36pt)、不出页、字号不低于 10pt、文本框两两重叠检查
    page_w = deck.get("w_pt") or 0
    page_h = deck.get("h_pt") or 0
    margin = 36.0
    geo_bad = []
    small_font = []
    overlap = []
    for s in deck.get("slides") or []:
        boxes = []
        for sh in s.get("shapes") or []:
            if not sh.get("chars"):
                continue
            x, y, w, h = sh.get("x"), sh.get("y"), sh.get("w"), sh.get("h")
            if None in (x, y, w, h):
                continue
            if x < margin - 1 or y < margin - 1 or (page_w and x + w > page_w - margin + 1) or (page_h and y + h > page_h - margin + 1):
                geo_bad.append(f"第{s['index']+1}页 {sh['shape_id']} x={x},y={y},w={w},h={h}")
            fs = sh.get("font_size")
            if fs is not None and float(fs) < 10:
                small_font.append(f"第{s['index']+1}页 {sh['shape_id']} {fs}pt")
            boxes.append((sh["shape_id"], x, y, x + w, y + h))
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                ix = max(0, min(a[3], b[3]) - max(a[1], b[1]))
                iy = max(0, min(a[4], b[4]) - max(a[2], b[2]))
                if ix > 0 and iy > 0:
                    ratio = ix * iy / max(1, min((a[3]-a[1])*(a[4]-a[2]), (b[3]-b[1])*(b[4]-b[2])))
                    if ratio > 0.15:
                        overlap.append(f"第{s['index']+1}页 {a[0]}/{b[0]} 重叠 {ratio:.0%}")
    checks.append({"id": "pptx.margins_and_bounds", "ok": not geo_bad, "severity": "error",
                   "detail": "所有文本框在页内且留足 0.5英寸边距" if not geo_bad else "越界：" + "; ".join(geo_bad[:5])})
    checks.append({"id": "pptx.no_overlap", "ok": not overlap, "severity": "error",
                   "detail": "文本框无显著重叠" if not overlap else "重叠：" + "; ".join(overlap[:5])})
    checks.append({"id": "pptx.min_font", "ok": not small_font, "severity": "error",
                   "detail": "字号均不低于 10pt" if not small_font else "字号过小：" + "; ".join(small_font[:5])})
    # 视觉 QA：尝试把 pptx 导出 PDF 再转 PNG 逐页看
    render = {"ok": False, "pages": 0, "png_pages": [], "png_dir": None, "detail": "未执行"}
    try:
        tmp_pdf = run_path / "render.pdf"
        fid = str(output)
        edsdk.open_file if False else None
        from . import edsdk as _edsdk
        with tempfile.TemporaryDirectory(prefix="formatsage-pptxpdf-") as td:
            src = Path(td) / "in.pptx"
            shutil.copyfile(output, src)
            _edsdk.call("open_file", {"file_path": str(src), "file_type": "slide", "wait": True}, timeout=120)
            try:
                _edsdk.call("save_file", {"file_id": str(src), "file_path": str(tmp_pdf), "output_format": "pdf"}, timeout=180)
            finally:
                _edsdk.close_quietly(str(src))
        if tmp_pdf.is_file():
            render = pdf.render_pdf(run_path / "pages", tmp_pdf)
            render["detail"] = f"导出 PDF 后转出 {render.get('pages')} 页 PNG"
        else:
            render["detail"] = "引擎未导出 PDF"
    except Exception as exc:  # noqa: BLE001
        render["detail"] = f"转图失败：{exc}"
        warnings.append(render["detail"])
    checks.append({"id": "pptx.visual_pages", "ok": bool(render.get("ok")), "severity": "error",
                   "detail": "输出已转 PNG 逐页图，溢出/重叠需看图确认" if render.get("ok") else render.get("detail", "转图失败")})
    passed = all(c["ok"] for c in checks if c["severity"] == "error")
    return {"format": "pptx", "output_path": str(output), "checks": checks, "fidelity": fidelity,
            "stats": {"slides": deck.get("slide_count"), "page": [page_w, page_h]}, "render": render, "pass": passed}


def verify_pdf(run_path: Path, meta: dict, plan: dict, warnings: list[str]) -> dict:
    baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
    output = Path(meta["output_path"])
    text = pdf.extract_text(output)
    fidelity, check = _fidelity_check(baseline["tokens"], Counter(md.tokens_of(text)))
    checks = [check]
    render = {"ok": False, "pages": 0, "png_pages": [], "png_dir": None, "detail": ""}
    try:
        render = pdf.render_pdf(run_path / "pages", output)
        render["detail"] = f"转出 {render.get('pages')} 页 PNG"
    except Exception as exc:  # noqa: BLE001
        render["detail"] = f"转图失败：{exc}"
        warnings.append(render["detail"])
    checks.append({"id": "pdf.pages", "ok": render.get("ok") and render.get("pages", 0) >= 1, "severity": "error",
                   "detail": f"输出 PDF 共 {render.get('pages')} 页，已转 PNG 供看图" if render.get("ok") else render.get("detail")})
    passed = all(c["ok"] for c in checks if c["severity"] == "error")
    return {"format": "pdf", "output_path": str(output), "checks": checks, "fidelity": fidelity, "render": render, "pass": passed}
