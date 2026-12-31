"""交付物：排版说明与待确认清单（Markdown），内容只引用脚本实际输出。"""

from __future__ import annotations

import time
from pathlib import Path

from . import common

RESULT_LABEL = {"ok": "通过", "warn": "提示"}


def _check_rows(checks: list[dict]) -> list[str]:
    rows = ["| 检查 | 结果 | 说明 |", "| :--- | :---: | :--- |"]
    for c in checks:
        mark = "✅ 通过" if c["ok"] else ("⚠️ 提示" if c.get("severity") == "warning" else "❌ 未通过")
        rows.append(f"| `{c['id']}` | {mark} | {c.get('detail', '').replace('|', '/')} |")
    return rows


def build(meta: dict, plan: dict, verify_result: dict) -> tuple[str, str]:
    """返回 (排版说明 Markdown, 待确认清单 Markdown)。"""
    changed = plan.get("changes") or []
    pending = plan.get("pending") or []
    assumptions = plan.get("assumptions") or []
    checks = verify_result.get("checks") or []
    render = verify_result.get("render")
    passed = verify_result.get("pass")

    lines: list[str] = []
    lines.append("# 排版说明")
    lines.append("")
    lines.append(f"- 原文件：`{meta.get('source_path')}`")
    lines.append(f"- 重排结果：`{verify_result.get('output_path')}`")
    lines.append(f"- 风格：简洁版（无 emoji，靠序号、加粗、引用块区分层次）")
    lines.append(f"- 说明生成时间：{time.strftime('%Y-%m-%d %H:%M:%S')}")
    if verify_result.get("renamed"):
        lines.append("- 文件命名：目标名已存在，按“不覆盖”规则自动递增了序号")
    lines.append("")
    lines.append(f"## 改了什么（共 {len(changed)} 处）")
    lines.append("")
    lines.append("| # | 位置 | 改动 | 依据 |")
    lines.append("| :-: | :--- | :--- | :--- |")
    for i, item in enumerate(changed, 1):
        loc = str(item.get("location", "")).replace("|", "/")
        chg = str(item.get("change", "")).replace("|", "/")
        rule = str(item.get("rule", "")).replace("|", "/")
        lines.append(f"| {i} | {loc} | {chg} | {rule} |")
    if assumptions:
        lines.append("")
        lines.append("## 采用的默认做法")
        lines.append("")
        for item in assumptions:
            lines.append(f"- {item}")
    lines.append("")
    lines.append("## 自检结果（引用 `verify` 脚本输出）")
    lines.append("")
    rows = _check_rows(checks)
    lines.extend(rows)
    if render:
        lines.append("")
        if render.get("ok"):
            lines.append(
                f"- 转图自检：已用文档引擎导出 PDF 并转出 {render.get('pages')} 页 PNG（`{render.get('png_dir')}`），"
                "溢出、截断、空页、重叠需结合这些页面图核对。"
            )
        else:
            lines.append(f"- 转图自检：未完成 —— {render.get('detail')}")
    lines.append("")
    lines.append(f"**结论**：{'结构 + 保真校验通过' if passed else '存在未通过项，见上表与待确认清单'}。")
    report_text = "\n".join(lines) + "\n"

    plines: list[str] = []
    plines.append("# 待确认清单")
    plines.append("")
    plines.append("重排只改排版、未改原文。以下事项请确认或补充：")
    plines.append("")
    if pending:
        for i, item in enumerate(pending, 1):
            loc = item.get("location", "")
            issue = item.get("issue", "")
            excerpt = item.get("excerpt")
            line = f"{i}. **{loc}**：{issue}"
            if excerpt:
                line += f"（原文：{excerpt}）"
            plines.append(line)
    else:
        plines.append("本次未发现需要确认的事项。")
    failed = [c for c in checks if not c["ok"] and c.get("severity") != "warning"]
    if failed:
        plines.append("")
        plines.append("## 脚本检查未通过项")
        plines.append("")
        for c in failed:
            plines.append(f"- `{c['id']}`：{c.get('detail', '')}")
    pending_text = "\n".join(plines) + "\n"
    return report_text, pending_text


def write_reports(meta: dict, plan: dict, verify_result: dict) -> dict:
    """写到输出文件同目录；不覆盖已有文件。"""
    output = Path(verify_result["output_path"])
    stem = meta.get("source_stem") or output.stem.replace("-重排", "")
    directory = output.parent
    report_text, pending_text = build(meta, plan, verify_result)
    report_path = common.unique_output_path(directory, stem, "-排版说明", ".md")
    report_path.write_text(report_text, encoding="utf-8")
    pending_path = common.unique_output_path(directory, stem, "-待确认清单", ".md")
    pending_path.write_text(pending_text, encoding="utf-8")
    return {"report_path": str(report_path), "pending_path": str(pending_path)}
