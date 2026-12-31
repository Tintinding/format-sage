#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format-sage 唯一入口：python cli.py <子命令> ...

stdout 只输出一个 JSON 对象：
  {"ok": bool, "command": str, "exit_code": int, "duration_ms": int,
   "data": {...}, "errors": [...], "warnings": [...]}
退出码：0 成功 / 2 校验未通过 / 3 环境不可用 / 1 脚本异常。
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from formatsage import (  # noqa: E402
    common, docx, edsdk, envcheck, md, pdf, planspec, pptx, report, route, runctx, verify, xlsx,
)


# ---------------- 小工具 ----------------

def _resolve_plan_path(run_path: Path, value: str) -> Path:
    p = Path(value).expanduser()
    if p.is_file():
        return p
    alt = run_path / value
    if alt.is_file():
        return alt
    raise ValueError(f"找不到计划文件：{value}")


def _resolve_content_path(run_path: Path, plan_path: Path, value: str) -> Path:
    p = Path(value).expanduser()
    candidates = [p] if p.is_absolute() else [plan_path.parent / p, run_path / p, Path.cwd() / p]
    for cand in candidates:
        if cand.is_file():
            return cand
    raise ValueError(
        f"找不到 content_path 指向的 Markdown 文件：{value}（已找：{', '.join(str(c) for c in candidates)}）"
    )


def _load_structure(run_path: Path) -> dict:
    file = run_path / "structure.json"
    if not file.is_file():
        raise ValueError("运行目录缺少 structure.json，请先 extract")
    return json.loads(file.read_text(encoding="utf-8"))


def _load_plan_file(path: Path) -> dict:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (ValueError, UnicodeDecodeError) as exc:
        raise ValueError(f"计划文件不是合法 JSON：{exc}") from exc
    return data


def _load_saved_plan(run_path: Path) -> dict:
    file = run_path / "plan.json"
    if not file.is_file():
        raise ValueError("运行目录里没有已校验的 plan.json，请先 check-plan")
    return json.loads(file.read_text(encoding="utf-8"))


def _check_plan_content(run_path: Path, plan_path: Path, plan: dict, meta: dict) -> tuple[list[dict], dict]:
    """格式相关的计划校验（md 还要看内容与基线）。返回 (issues, extra_data)。"""
    structure = _load_structure(run_path)
    issues = planspec.validate(plan, meta, structure)
    extra: dict = {}
    if meta.get("format") in ("md", "pdf") and not issues:
        content = _resolve_content_path(run_path, plan_path, plan["content_path"])
        text = md.read_text(content)
        if not text.strip():
            issues.append({"code": "plan.md.empty", "message": "content_path 指向的 Markdown 文件是空的"})
            return issues, extra
        checks = md.rules_check(text, plan.get("style") or "concise")
        extra["rules"] = checks
        for c in checks:
            if c["severity"] == "error" and not c["ok"]:
                issues.append({"code": f"plan.md.{c['id']}", "message": f"Markdown 规范未通过：{c['detail']}"})
        baseline = json.loads((run_path / "baseline.json").read_text(encoding="utf-8"))
        fid = common.fidelity(Counter(baseline["tokens"]), Counter(md.tokens_of(text)))
        extra["fidelity"] = fid
        if not fid["ok"]:
            issues.append(
                {
                    "code": "plan.md.fidelity",
                    "message": "内容令牌与原文不一致（缺失：{}；新增：{}）".format(
                        ", ".join(f"{m['token']}×{m['expected'] - m['actual']}" for m in fid["missing"][:10]) or "无",
                        ", ".join(f"{a['token']}×{a['actual'] - a['expected']}" for a in fid["added"][:10]) or "无",
                    ),
                }
            )
    return issues, extra


# ---------------- 子命令 ----------------

def cmd_env_check(_args):
    result = envcheck.check()
    errors = result.pop("errors", [])
    warnings = result.pop("warnings", [])
    code = common.EXIT_OK if result.get("ok") else common.EXIT_ENV
    return code, result, errors, warnings


def cmd_route(args):
    data = route.route_path(args.file)
    errors = []
    code = common.EXIT_OK
    if data["route"] == "not_found":
        code = common.EXIT_VALIDATION
        errors.append(common.error("route.not_found", data["reason"], next_step=data["next_step"]))
    return code, data, errors, []


def cmd_extract(args):
    route_data = route.route_path(args.file)
    if route_data["route"] == "not_found":
        return common.EXIT_VALIDATION, {"route": route_data}, [
            common.error("route.not_found", route_data["reason"], next_step=route_data["next_step"])
        ], []
    if not route_data["supported"]:
        return common.EXIT_VALIDATION, {"route": route_data}, [
            common.error("route.unsupported", route_data["reason"], next_step=route_data["next_step"])
        ], []

    source = Path(route_data["path"]).resolve()
    fmt = route_data["format"]
    ext = source.suffix.lower()
    run_id, run_path = runctx.create_run()
    meta = {
        "run_id": run_id,
        "format": fmt,
        "source_path": str(source),
        "source_name": source.name,
        "source_stem": source.stem,
        "source_ext": ext,
        "source_dir": str(source.parent),
        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "output_path": None,
    }
    warnings: list[str] = []

    if fmt == "md":
        work = run_path / f"source{ext}"
        shutil.copyfile(source, work)
        structure, text = md.extract_data(work)
        baseline = {
            "format": "md",
            "chars": structure["stats"]["chars"],
            "tokens": dict(md.tokens_of(text)),
        }
        summary = {
            "stats": structure["stats"],
            "headings": [
                {"level": h["level"], "text": h["text"], "line": h["line"]} for h in structure["headings"][:30]
            ],
            "next": "读 references/markdown.md 写重排后全文 → 写 plan.json（content_path 指向该文件）→ check-plan",
        }
    elif fmt == "docx":
        work = run_path / "work.docx"
        shutil.copyfile(source, work)
        doc = docx.read_document(work)
        structure = docx.structure_of(source.name, doc)
        baseline = {
            "format": "docx",
            "chars": structure["stats"]["chars"],
            "tokens": dict(docx.tokens_of(doc["model"])),
        }
        headings = [p for p in structure["paragraphs"] if p["type"] in ("Heading", "Title", "Subtitle")]
        summary = {
            "stats": structure["stats"],
            "headings": [
                {"paragraph_id": p["paragraph_id"], "type": p["type"], "level": p["heading_level"], "text": p["text"][:50]}
                for p in headings[:40]
            ],
            "tables": structure["tables"],
            "sections": structure["sections"],
            "has_comments": structure["has_comments"],
            "has_footnotes": structure["has_footnotes"],
            "plan_hint": "plan.json 用 blocks[].paragraph_id 引用 structure.json 里的段落；roles 用 named_style（HEADING_1/2/3、NORMAL_TEXT、TITLE）",
            "next": "读 references/docx.md 写 plan.json → check-plan → apply → verify",
        }
        if structure["has_comments"]:
            warnings.append("原文档含批注：重排后不保留（Q3），需写入待确认清单/说明的“无法保留项”")
        if structure["has_footnotes"]:
            warnings.append("原文档含脚注：重排只套样式，脚注内容保持原样")
    elif fmt == "xlsx":
        work = run_path / "work.xlsx"
        shutil.copyfile(source, work)
        book = xlsx.read_book(work)
        structure = xlsx.structure_of(source.name, book)
        baseline = {"format": "xlsx", "tokens": dict(xlsx.tokens_of(book)), "chars": structure["stats"]["chars"],
                    "sheets": [{"name": s["name"], "rows": s["rows"], "cols": s["cols"]} for s in structure["sheets"]]}
        summary = {"stats": structure["stats"], "sheets": structure["sheets"],
                   "next": "读 references/xlsx.md 写 plan.json（sheets: freeze/col_widths/header）→ check-plan → apply → verify"}
    elif fmt == "pptx":
        work = run_path / "work.pptx"
        shutil.copyfile(source, work)
        deck = pptx.read_deck(work)
        structure = pptx.structure_of(source.name, deck)
        baseline = {"format": "pptx", "tokens": dict(pptx.tokens_of(deck)), "chars": structure["stats"]["chars"],
                    "slide_count": deck.get("slide_count")}
        summary = {"stats": structure["stats"], "slides": structure["slides"],
                   "next": "读 references/pptx.md 写 plan.json（default_font/shapes/moves/page_numbers）→ check-plan → apply → verify"}
    elif fmt == "pdf":
        work = run_path / "work.pdf"
        shutil.copyfile(source, work)
        structure, text = pdf.extract_data(work)
        if len("".join(text.split())) < 20:
            shutil.rmtree(run_path, ignore_errors=True)
            return common.EXIT_VALIDATION, {"route": route_data}, [
                common.error("pdf.scanned", "该 PDF 没有可用文本层（疑似扫描件），不支持重排")
            ], []
        baseline = {"format": "pdf", "tokens": dict(md.tokens_of(text)), "chars": structure["stats"]["chars"]}
        summary = {"stats": structure["stats"], "headings": structure["headings"], "preview": structure.get("preview"),
                   "next": "读 references/pdf.md 写 plan.json（content_path 指向重排后的 Markdown）→ check-plan → apply → verify"}
    else:  # pragma: no cover - route 已拦截
        return common.EXIT_VALIDATION, {}, [common.error("route.unsupported", "不支持的格式")], []

    (run_path / "structure.json").write_text(json.dumps(structure, ensure_ascii=False, indent=1), encoding="utf-8")
    (run_path / "baseline.json").write_text(
        json.dumps(baseline, ensure_ascii=False, indent=1), encoding="utf-8"
    )
    meta["work_copy"] = runctx.rel(run_path, work)
    runctx.save_meta(run_path, meta)

    data = {
        "run_id": run_id,
        "format": fmt,
        "run_dir": str(run_path),
        "structure_path": str(run_path / "structure.json"),
        "baseline_path": str(run_path / "baseline.json"),
        "summary": summary,
    }
    return common.EXIT_OK, data, [], warnings


def cmd_check_plan(args):
    run_path, meta = runctx.load_run(args.run)
    plan_path = _resolve_plan_path(run_path, args.plan)
    plan = _load_plan_file(plan_path)
    issues, extra = _check_plan_content(run_path, plan_path, plan, meta)
    if not issues:
        (run_path / "plan.json").write_text(
            json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8"
        )
    data = {"run_id": args.run, "valid": not issues, "plan_path": str(plan_path)}
    data.update(extra)
    if issues:
        errors = [common.error(i["code"], i["message"]) for i in issues]
        return common.EXIT_VALIDATION, data, errors, []
    return common.EXIT_OK, data, [], []


def cmd_apply(args):
    run_path, meta = runctx.load_run(args.run)
    plan_path = _resolve_plan_path(run_path, args.plan)
    plan = _load_plan_file(plan_path)
    issues, extra = _check_plan_content(run_path, plan_path, plan, meta)
    if issues:
        data = {"run_id": args.run, "applied": False, "retry_hint": "按 errors 修正计划后重试一次"}
        data.update(extra)
        return common.EXIT_VALIDATION, data, [common.error(i["code"], i["message"]) for i in issues], []

    source_dir = Path(meta["source_dir"])
    stem = meta["source_stem"]
    ext = meta["source_ext"]
    output = common.unique_output_path(source_dir, stem, "-重排", ext)
    renamed = output.name != f"{stem}-重排{ext}"
    warnings: list[str] = []

    try:
        if meta["format"] == "md":
            content = _resolve_content_path(run_path, plan_path, plan["content_path"])
            text = md.read_text(content)
            output.write_text(text, encoding="utf-8", newline="\n")
            applied = {"bytes": output.stat().st_size}
        elif meta["format"] == "pdf":
            content = _resolve_content_path(run_path, plan_path, plan["content_path"])
            pdf.build_pdf(md.read_text(content), output)
            applied = {"bytes": output.stat().st_size}
        elif meta["format"] == "xlsx":
            work = run_path / meta["work_copy"]
            applied = xlsx.apply_plan(work, plan, output, warnings, _load_structure(run_path))
        elif meta["format"] == "pptx":
            work = run_path / meta["work_copy"]
            applied = pptx.apply_plan(work, plan, output, warnings, _load_structure(run_path))
        else:
            work = run_path / meta["work_copy"]
            applied = docx.apply_plan(work, plan, output, warnings, _load_structure(run_path))
    except OSError as exc:
        return common.EXIT_VALIDATION, {"run_id": args.run, "applied": False}, [
            common.error("output.unwritable", f"写入失败：{exc}", target=str(output))
        ], warnings

    meta["output_path"] = str(output)
    meta["renamed"] = renamed
    meta["applied"] = applied
    runctx.save_meta(run_path, meta)
    (run_path / "plan.json").write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")

    data = {
        "run_id": args.run,
        "output_path": str(output),
        "renamed": renamed,
        "applied": applied,
        "next": "verify --run <run_id> 拿保真/规则/几何/转图结论",
    }
    return common.EXIT_OK, data, [], warnings


def cmd_verify(args):
    run_path, meta = runctx.load_run(args.run)
    if not meta.get("output_path"):
        return common.EXIT_VALIDATION, {"run_id": args.run}, [
            common.error("verify.no_output", "还没有输出文件：请先 apply 生成重排结果")
        ], []
    plan = _load_saved_plan(run_path)
    warnings: list[str] = []
    fmt = meta["format"]
    if fmt == "md":
        result = verify.verify_md(run_path, meta, plan)
    elif fmt == "xlsx":
        result = verify.verify_xlsx(run_path, meta, plan, warnings)
    elif fmt == "pptx":
        result = verify.verify_pptx(run_path, meta, plan, warnings)
    elif fmt == "pdf":
        result = verify.verify_pdf(run_path, meta, plan, warnings)
    else:
        result = verify.verify_docx(run_path, meta, plan, warnings)
    result["run_id"] = args.run
    (run_path / "verify.json").write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    code = common.EXIT_OK if result.get("pass") else common.EXIT_VALIDATION
    if not result.get("pass"):
        warnings.append("自检未通过：按 errors 修改计划后重试一次；仍不过则如实写入说明与待确认")
    return code, result, [], warnings


def cmd_report(args):
    run_path, meta = runctx.load_run(args.run)
    verify_file = run_path / "verify.json"
    if not verify_file.is_file():
        return common.EXIT_VALIDATION, {"run_id": args.run}, [
            common.error("report.no_verify", "还没有自检结果：请先 verify --run <run_id>")
        ], []
    plan = _load_saved_plan(run_path)
    result = json.loads(verify_file.read_text(encoding="utf-8"))
    # 用户要求：只交付重排后的单个文件，不再生成排版说明与待确认清单两个 md；
    # 改动与待确认项改为在对话里用一两句话说明。
    data = {
        "run_id": args.run,
        "output_path": meta.get("output_path"),
        "verified": bool(result.get("pass")),
        "renamed": meta.get("renamed", False),
        "changes_count": len(plan.get("changes") or []),
        "pending": plan.get("pending") or [],
    }
    return common.EXIT_OK, data, [], []


def cmd_finish(args):
    run_path, meta = runctx.load_run(args.run)
    if meta.get("format") == "docx" and meta.get("work_copy"):
        edsdk.close_quietly(str(run_path / meta["work_copy"]))
    if args.keep:
        return common.EXIT_OK, {"run_id": args.run, "kept": True, "run_dir": str(run_path)}, [], []
    runctx.cleanup(run_path)
    return common.EXIT_OK, {"run_id": args.run, "kept": False}, [], []


# ---------------- 入口 ----------------

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="cli.py", description="format-sage 同格式重排脚本")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("env-check", help="环境自检")
    p = sub.add_parser("route", help="判定格式与路线")
    p.add_argument("file")
    p = sub.add_parser("extract", help="抽取结构与保真基线")
    p.add_argument("file")
    p = sub.add_parser("check-plan", help="校验计划")
    p.add_argument("plan")
    p.add_argument("--run", required=True)
    p = sub.add_parser("apply", help="按计划重排并另存")
    p.add_argument("--run", required=True)
    p.add_argument("--plan", required=True)
    p = sub.add_parser("verify", help="保真 / 规则 / 几何 / 转图自检")
    p.add_argument("--run", required=True)
    p = sub.add_parser("report", help="收口交付：只返回重排后的单个文件与改动/待确认摘要（不写额外 md）")
    p.add_argument("--run", required=True)
    p = sub.add_parser("finish", help="清理本次运行目录")
    p.add_argument("--run", required=True)
    p.add_argument("--keep", action="store_true")
    return parser


HANDLERS = {
    "env-check": cmd_env_check,
    "route": cmd_route,
    "extract": cmd_extract,
    "check-plan": cmd_check_plan,
    "apply": cmd_apply,
    "verify": cmd_verify,
    "report": cmd_report,
    "finish": cmd_finish,
}


def run(argv: list[str] | None = None) -> tuple[int, dict]:
    parser = build_parser()
    args = parser.parse_args(argv)
    command = args.command
    started = time.perf_counter()
    try:
        code, data, errors, warnings = HANDLERS[command](args)
    except edsdk.EditorSdkError as exc:
        code, data, errors, warnings = (
            common.EXIT_ENV,
            {},
            [common.error(f"editor_sdk.{exc.kind}", str(exc))],
            [envcheck.UPGRADE_HINT],
        )
    except (runctx.RunError, ValueError) as exc:
        code, data, errors, warnings = common.EXIT_VALIDATION, {}, [common.error("invalid", str(exc))], []
    except Exception as exc:  # noqa: BLE001 - 兜底成可读 JSON，不向 stdout 混入堆栈
        code, data, errors, warnings = (
            common.EXIT_ERROR,
            {},
            [common.error("internal", f"{type(exc).__name__}: {exc}")],
            [],
        )
    duration_ms = int((time.perf_counter() - started) * 1000)
    envelope = {
        "ok": code == common.EXIT_OK,
        "command": command,
        "exit_code": code,
        "duration_ms": duration_ms,
        "data": data,
        "errors": errors,
        "warnings": warnings,
    }
    return code, envelope


def main() -> int:
    try:  # 统一按 UTF-8 输出，避免 Windows 管道下中文按本地编码写出
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    code, envelope = run(sys.argv[1:])
    print(json.dumps(envelope, ensure_ascii=False))
    return code


if __name__ == "__main__":
    raise SystemExit(main())
