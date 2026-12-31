#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""cli.py 与 formatsage 包的单元测试（标准库 unittest）。

- md 路线：纯标准库，随时可跑。
- docx 路线：依赖 WorkBuddy 客户端的 editor_sdk，不可用时自动跳过。
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "skills" / "format-sage" / "scripts"
CLI = SCRIPTS / "cli.py"
FIXTURE = ROOT / "tests" / "fixtures" / "sample.docx"
sys.path.insert(0, str(SCRIPTS))

from formatsage import common, edsdk, envcheck, md, planspec, route  # noqa: E402

MESSY_MD = """#项目周报
##本周完成
1. 修复登录超时问题，影响 1,200 名用户，相关工单见 https://example.com/t/42
2. 上线导出功能（版本 v2.3.1），错误率从 4.5% 降到 0.8%
###下周计划
下周计划：性能优化、补充测试用例，联系 zhang@example.com 确认需求
# 附：风险
支付回调偶发失败（约 0.3%），待排查。
"""

FIXED_MD = """# 项目周报

## 本周完成

1. 修复登录超时问题，影响 1,200 名用户，相关工单见 https://example.com/t/42
2. 上线导出功能（版本 v2.3.1），错误率从 4.5% 降到 0.8%

## 下周计划

下周计划：性能优化、补充测试用例，联系 zhang@example.com 确认需求。

## 附：风险

支付回调偶发失败（约 0.3%），待排查。
"""


def run_cli(*args: str, cwd: Path | None = None) -> tuple[int, dict]:
    proc = subprocess.run(
        [sys.executable, str(CLI), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        cwd=str(cwd) if cwd else None,
    )
    try:
        payload = json.loads(proc.stdout)
    except ValueError as exc:  # pragma: no cover
        raise AssertionError(f"stdout 不是单个 JSON：{proc.stdout[:300]} / {proc.stderr[:300]}") from exc
    if proc.returncode != payload["exit_code"]:
        raise AssertionError(f"进程退出码 {proc.returncode} 与信封 {payload['exit_code']} 不一致")
    return proc.returncode, payload


def md_plan(run_id: str, content: str, **extra) -> dict:
    plan = {
        "version": "1",
        "format": "md",
        "run_id": run_id,
        "style": "concise",
        "content_path": content,
        "changes": [{"location": "全文", "change": "按 Markdown 规范重排", "rule": "references/markdown.md"}],
        "pending": [],
        "assumptions": ["按简洁版排版"],
    }
    plan.update(extra)
    return plan


class TestTokensAndFidelity(unittest.TestCase):
    def test_tokens_cover_numbers_links_emails(self):
        tokens = md.tokens_of("影响 1,200 人，见 https://example.com/t/42 ，联系 a.b@example.com")
        self.assertEqual(tokens["num:1,200"], 1)
        self.assertEqual(tokens["url:https://example.com/t/42"], 1)
        self.assertEqual(tokens["email:a.b@example.com"], 1)

    def test_md_list_markers_are_not_content(self):
        before = md.tokens_of("1. 第一条\n2. 第二条")
        after = md.tokens_of("- 第一条\n- 第二条")
        self.assertTrue(common.fidelity(before, after)["ok"])

    def test_md_heading_numbers_are_not_content(self):
        """「#### 2、目标」这类无空格序号与「## 2. 目标」应同等对待，否则规范化标题会误报令牌缺失。"""
        before = md.tokens_of("#### 2、目标\n\n#### 三 方案\n\n#### 4 风险")
        after = md.tokens_of("## 2. 目标\n\n## 3. 方案\n\n## 4. 风险")
        self.assertTrue(common.fidelity(before, after)["ok"])

    def test_heading_version_number_kept(self):
        """标题里的版本号不是序号，不能被剥离。"""
        tokens = md.tokens_of("## 3.14 版本说明")
        self.assertEqual(tokens["num:3.14"], 1)

    def test_missing_number_fails_fidelity(self):
        before = md.tokens_of("转化率从 4.5% 降到 0.8%")
        after = md.tokens_of("转化率从 4.5% 降到 0.8")
        result = common.fidelity(before, after)
        self.assertFalse(result["ok"])
        self.assertTrue(result["missing"])

    def test_added_number_fails_fidelity(self):
        before = md.tokens_of("共 3 项")
        after = md.tokens_of("共 4 项")
        self.assertFalse(common.fidelity(before, after)["ok"])


class TestMarkdownRules(unittest.TestCase):
    def checks(self, text: str) -> dict:
        return {c["id"]: c for c in md.rules_check(text)}

    def test_fixed_md_passes_all_errors(self):
        checks = self.checks(FIXED_MD)
        errors = [c for c in checks.values() if c["severity"] == "error" and not c["ok"]]
        self.assertEqual(errors, [])

    def test_two_h1_detected(self):
        checks = self.checks("# A\n\n## B\n\n# C\n")
        self.assertFalse(checks["md.single_h1"]["ok"])

    def test_heading_jump_detected(self):
        checks = self.checks("# A\n\n### C\n")
        self.assertFalse(checks["md.heading_levels"]["ok"])

    def test_unclosed_fence_detected(self):
        checks = self.checks("# A\n\n```python\nprint(1)\n")
        self.assertFalse(checks["md.code_fence_closed"]["ok"])

    def test_table_column_mismatch_detected(self):
        text = "# A\n\n| 列一 | 列二 |\n| --- | --- |\n| 1 | 2 | 3 |\n"
        checks = self.checks(text)
        self.assertFalse(checks["md.table_shape"]["ok"])

    def test_emoji_warning_in_concise(self):
        checks = self.checks("# A ✅\n\n正文。\n")
        self.assertTrue(checks["md.emoji_concise"]["ok"] is False)
        self.assertEqual(checks["md.emoji_concise"]["severity"], "warning")


class TestMdPipeline(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="formatsage-test-"))
        self.src = self.tmp / "周报-原始.md"
        self.src.write_text(MESSY_MD, encoding="utf-8")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _run_id(self) -> str:
        code, payload = run_cli("extract", str(self.src))
        self.assertEqual(code, 0, payload)
        return payload["data"]["run_id"]

    def test_route_unknown_format(self):
        other = self.tmp / "a.txt"
        other.write_text("x", encoding="utf-8")
        code, payload = run_cli("route", str(other))
        self.assertEqual(code, 0)
        self.assertFalse(payload["data"]["supported"])
        self.assertEqual(payload["data"]["route"], "unsupported_format")

    def test_route_missing_file(self):
        code, payload = run_cli("route", str(self.tmp / "不存在.md"))
        self.assertEqual(code, 2)
        self.assertEqual(payload["errors"][0]["code"], "route.not_found")

    def test_extract_reports_structure_and_baseline(self):
        run_id = self._run_id()
        pay_path = Path(tempfile.gettempdir()) / f"formatsage-{run_id}"
        structure = json.loads((pay_path / "structure.json").read_text(encoding="utf-8"))
        baseline = json.loads((pay_path / "baseline.json").read_text(encoding="utf-8"))
        self.assertEqual(structure["format"], "md")
        self.assertIn("num:1,200", baseline["tokens"])
        code, payload = run_cli("finish", "--run", run_id)
        self.assertEqual(code, 0)
        self.assertFalse(pay_path.exists())

    def test_full_md_pipeline(self):
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text(FIXED_MD, encoding="utf-8")
        plan = self.tmp / "plan.json"
        plan.write_text(json.dumps(md_plan(run_id, "重排稿.md"), ensure_ascii=False), encoding="utf-8")

        code, payload = run_cli("check-plan", "--run", run_id, str(plan))
        self.assertEqual(code, 0, payload)

        code, payload = run_cli("apply", "--run", run_id, "--plan", str(plan))
        self.assertEqual(code, 0, payload)
        output = Path(payload["data"]["output_path"])
        self.assertTrue(output.is_file())
        self.assertEqual(output.name, "周报-原始-重排.md")
        self.assertEqual(output.read_text(encoding="utf-8"), FIXED_MD)

        code, payload = run_cli("verify", "--run", run_id)
        self.assertEqual(code, 0, payload)
        self.assertTrue(payload["data"]["pass"])

        code, payload = run_cli("report", "--run", run_id)
        self.assertEqual(code, 0, payload)
        self.assertEqual(payload["data"]["output_path"], str(output))
        self.assertNotIn("report_path", payload["data"])
        self.assertNotIn("pending_path", payload["data"])
        self.assertFalse((output.parent / f"{output.stem.split('-')[0]}-排版说明.md").exists())

        run_cli("finish", "--run", run_id)

    def test_apply_never_overwrites_existing(self):
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text(FIXED_MD, encoding="utf-8")
        plan = self.tmp / "plan.json"
        plan.write_text(json.dumps(md_plan(run_id, "重排稿.md"), ensure_ascii=False), encoding="utf-8")
        code, first = run_cli("apply", "--run", run_id, "--plan", str(plan))
        self.assertEqual(code, 0, first)
        code, second = run_cli("apply", "--run", run_id, "--plan", str(plan))
        self.assertEqual(code, 0, second)
        self.assertEqual(Path(first["data"]["output_path"]).name, "周报-原始-重排.md")
        self.assertEqual(Path(second["data"]["output_path"]).name, "周报-原始-重排(2).md")
        self.assertTrue(second["data"]["renamed"])
        run_cli("finish", "--run", run_id)

    def test_plan_with_unknown_field_rejected(self):
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text(FIXED_MD, encoding="utf-8")
        plan = md_plan(run_id, "重排稿.md", unexpected="x")
        plan_path = self.tmp / "plan.json"
        plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", run_id, str(plan_path))
        self.assertEqual(code, 2)
        self.assertTrue(any(e["code"] == "plan.unknown_field" for e in payload["errors"]))
        run_cli("finish", "--run", run_id)

    def test_plan_losing_number_rejected_with_exit_2(self):
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text(FIXED_MD.replace("1,200", "1200"), encoding="utf-8")
        plan_path = self.tmp / "plan.json"
        plan_path.write_text(json.dumps(md_plan(run_id, "重排稿.md"), ensure_ascii=False), encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", run_id, str(plan_path))
        self.assertEqual(code, 2)
        self.assertTrue(any(e["code"] == "plan.md.fidelity" for e in payload["errors"]))
        run_cli("finish", "--run", run_id)

    def test_plan_violating_rules_rejected(self):
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text(FIXED_MD.replace("## 附：风险", "# 附：风险"), encoding="utf-8")
        plan_path = self.tmp / "plan.json"
        plan_path.write_text(json.dumps(md_plan(run_id, "重排稿.md"), ensure_ascii=False), encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", run_id, str(plan_path))
        self.assertEqual(code, 2)
        self.assertTrue(any("md.single_h1" in e["code"] for e in payload["errors"]))
        run_cli("finish", "--run", run_id)

    def test_apply_works_after_check_plan_failure_fixed(self):
        """check-plan 失败不落盘 plan.json；修正后重跑通过。"""
        run_id = self._run_id()
        content = self.tmp / "重排稿.md"
        content.write_text("只改了一个标题", encoding="utf-8")
        plan_path = self.tmp / "plan.json"
        plan_path.write_text(json.dumps(md_plan(run_id, "重排稿.md"), ensure_ascii=False), encoding="utf-8")
        code, _ = run_cli("check-plan", "--run", run_id, str(plan_path))
        self.assertEqual(code, 2)
        content.write_text(FIXED_MD, encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", run_id, str(plan_path))
        self.assertEqual(code, 0, payload)
        run_cli("finish", "--run", run_id)


def sdk_available() -> bool:
    try:
        return bool(envcheck.check()["ok"])
    except Exception:  # noqa: BLE001
        return False


SDK_OK = sdk_available()


@unittest.skipUnless(SDK_OK, "editor_sdk 不可用（需要 WorkBuddy 客户端）")
class TestDocxPipeline(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="formatsage-docx-test-"))
        self.src = self.tmp / "项目周报.docx"
        shutil.copyfile(FIXTURE, self.src)
        code, payload = run_cli("extract", str(self.src))
        self.assertEqual(code, 0, payload)
        self.run_id = payload["data"]["run_id"]
        self.run_path = Path(tempfile.gettempdir()) / f"formatsage-{self.run_id}"
        self.structure = json.loads((self.run_path / "structure.json").read_text(encoding="utf-8"))

    def tearDown(self):
        run_cli("finish", "--run", self.run_id)
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _plan(self, overrides: dict | None = None) -> dict:
        headings = {p["type"] + str(p["heading_level"]): p for p in self.structure["paragraphs"] if p["type"] == "Heading"}
        plan = {
            "version": "1",
            "format": "docx",
            "run_id": self.run_id,
            "style": "concise",
            "document_defaults": {
                "font_east_asia": "宋体",
                "font_ascii": "Times New Roman",
                "font_size": 10.5,
                "line_spacing": 1.5,
                "line_spacing_rule": 1,
            },
            "page": {"top_margin": 72, "bottom_margin": 72, "left_margin": 90, "right_margin": 90},
            "styles": [
                {
                    "named_style": "HEADING_1",
                    "paragraph_style": {"spacing_before": 18, "spacing_after": 8, "keep_with_next": True, "line_spacing": 1.25, "line_spacing_rule": 1},
                    "text_style": {"font_size": 18, "bold": True, "font_east_asia": "微软雅黑"},
                },
                {
                    "named_style": "HEADING_2",
                    "paragraph_style": {"spacing_before": 12, "spacing_after": 6, "keep_with_next": True, "line_spacing": 1.25, "line_spacing_rule": 1},
                    "text_style": {"font_size": 14, "bold": True, "font_east_asia": "微软雅黑"},
                },
            ],
            "blocks": [{"paragraph_id": headings["Heading1"]["paragraph_id"], "named_style": "HEADING_2"}],
            "tables": [{"table_index": 0, "mode": "auto", "alignment": "center", "header_rows": 1}],
            "toc": {"enabled": True, "max_level": 2},
            "page_number": {"enabled": True, "position": "center"},
            "changes": [{"location": "「附：风险」标题", "change": "降为二级标题", "rule": "一级标题只用一次"}],
            "pending": [],
            "assumptions": ["正文直接格式不动"],
        }
        if overrides:
            plan.update(overrides)
        return plan

    def test_extract_finds_headings_and_table(self):
        self.assertEqual(self.structure["stats"]["h1"], 2)
        self.assertEqual(len(self.structure["tables"]), 1)
        self.assertEqual(self.structure["tables"][0]["rows"], 3)

    def test_bad_paragraph_id_rejected(self):
        plan = self._plan({"blocks": [{"paragraph_id": "FFFFFF", "named_style": "HEADING_2"}]})
        path = self.tmp / "plan.json"
        path.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", self.run_id, str(path))
        self.assertEqual(code, 2)
        self.assertTrue(any(e["code"] == "plan.docx.blocks.pid" for e in payload["errors"]))

    def test_bad_page_margin_rejected(self):
        plan = self._plan({"page": {"top_margin": 9999}})
        issues = planspec.validate(plan, {"format": "docx", "run_id": self.run_id}, self.structure)
        self.assertTrue(any(i["code"] == "plan.docx.page.value" for i in issues))

    def test_full_docx_pipeline(self):
        plan_path = self.tmp / "plan.json"
        plan_path.write_text(json.dumps(self._plan(), ensure_ascii=False), encoding="utf-8")
        code, payload = run_cli("check-plan", "--run", self.run_id, str(plan_path))
        self.assertEqual(code, 0, payload)

        code, payload = run_cli("apply", "--run", self.run_id, "--plan", str(plan_path))
        self.assertEqual(code, 0, payload)
        output = Path(payload["data"]["output_path"])
        self.assertTrue(output.is_file())
        self.assertEqual(output.name, "项目周报-重排.docx")
        self.assertTrue(payload["data"]["applied"]["toc"])
        self.assertTrue(payload["data"]["applied"]["page_number"])

        code, payload = run_cli("verify", "--run", self.run_id)
        self.assertEqual(code, 0, payload)
        result = payload["data"]
        self.assertTrue(result["pass"])
        checks = {c["id"]: c for c in result["checks"]}
        for cid in ("fidelity.tokens", "docx.single_h1", "docx.heading_levels", "docx.style_applied", "docx.page_margins", "docx.page_number", "docx.toc"):
            self.assertTrue(checks[cid]["ok"], f"{cid}: {checks[cid]['detail']}")
        self.assertTrue(result["render"]["ok"], result["render"]["detail"])
        self.assertGreaterEqual(result["render"]["pages"], 1)
        self.assertTrue(all(Path(p).is_file() for p in result["render"]["png_pages"]))
        self.assertIn(18.0, result["geometry"]["style_font_sizes_pt"])

        code, payload = run_cli("report", "--run", self.run_id)
        self.assertEqual(code, 0, payload)
        self.assertNotIn("report_path", payload["data"])
        self.assertNotIn("pending_path", payload["data"])
        # 原文件未被改动
        self.assertEqual(self.src.read_bytes(), FIXTURE.read_bytes())


class TestPlanSpecRebuild(unittest.TestCase):
    """docx 重建式重排字段（clean_format / body / lists / splits / moves）的契约校验。"""

    STRUCTURE = {
        "paragraphs": [
            {"paragraph_id": "00000001", "text": "标题 回访时间 2026 年"},
            {"paragraph_id": "00000002", "text": "1. 第一条"},
            {"paragraph_id": "00000003", "text": "正文段落"},
        ],
        "tables": [{"table_id": "T0000001"}],
    }
    META = {"format": "docx", "run_id": "r-1"}

    def base(self, **extra):
        plan = {"version": "1", "format": "docx", "run_id": "r-1", "style": "concise",
                "changes": [{"location": "全文", "change": "统一模板重排", "rule": "规范"}]}
        plan.update(extra)
        return plan

    def test_valid_rebuild_plan(self):
        plan = self.base(
            clean_format=True,
            body={"jc": "both", "line_spacing": 1.5, "line_spacing_rule": 1, "first_line_indent_chars": 0, "left_indent": 0},
            lists=[{"paragraph_ids": ["00000002"], "numbering": "decimal", "strip_marker": True}],
            splits=[{"paragraph_id": "00000001", "before_text": "回访时间", "first_part_style": "HEADING_1"}],
            moves=[{"paragraph_id": "T0000001", "after_paragraph_id": "00000003"}],
        )
        issues = planspec.validate(plan, self.META, self.STRUCTURE)
        self.assertEqual(issues, [])

    def test_bad_list_ids_and_numbering(self):
        plan = self.base(lists=[{"paragraph_ids": ["99999999"], "numbering": "rainbow"}])
        codes = {i["code"] for i in planspec.validate(plan, self.META, self.STRUCTURE)}
        self.assertIn("plan.docx.lists.pid", codes)
        self.assertIn("plan.docx.lists.numbering", codes)

    def test_split_anchor_must_be_unique(self):
        plan = self.base(splits=[{"paragraph_id": "00000001", "before_text": "2", "first_part_style": "HEADING_1"}])
        codes = {i["code"] for i in planspec.validate(plan, self.META, self.STRUCTURE)}
        self.assertIn("plan.docx.splits.anchor", codes)

    def test_move_destination_checked(self):
        plan = self.base(moves=[{"paragraph_id": "00000002", "after_paragraph_id": "00000099"}])
        codes = {i["code"] for i in planspec.validate(plan, self.META, self.STRUCTURE)}
        self.assertIn("plan.docx.moves.dest", codes)


class TestNewFormats(unittest.TestCase):
    """pptx / xlsx / pdf 放开后的路由与计划契约校验。"""

    def test_route_accepts_new_formats(self):
        for rel, fmt in (("evals/samples/pptx/pptx-01-plain.pptx", "pptx"),
                         ("evals/samples/xlsx/xlsx-01-plain.xlsx", "xlsx"),
                         ("evals/samples/pdf/pdf-01-plain.pdf", "pdf")):
            data = route.route_path(str(ROOT / rel))
            self.assertTrue(data["supported"], rel)
            self.assertEqual(data["format"], fmt)

    def test_xlsx_plan_contract(self):
        structure = {"sheets": [{"index": 0, "name": "Sheet1"}]}
        meta = {"format": "xlsx", "run_id": "r-1"}
        base = {"version": "1", "format": "xlsx", "run_id": "r-1", "style": "concise",
                "changes": [{"location": "A", "change": "B", "rule": "C"}]}
        ok = dict(base, sheets=[{"index": 0, "freeze": {"rows": 1, "cols": 0}, "col_widths": [{"start": 0, "end": 2, "size": 110}],
                                 "header": {"rows": 1, "bold": True}}])
        self.assertEqual(planspec.validate(ok, meta, structure), [])
        bad = dict(base, sheets=[{"index": 3, "col_widths": [{"start": 0}]}])
        codes = {i["code"] for i in planspec.validate(bad, meta, structure)}
        self.assertIn("plan.xlsx.sheets.index", codes)
        self.assertIn("plan.xlsx.col_widths", codes)

    def test_pptx_plan_contract(self):
        structure = {"slide_count": 2, "slides": [{"index": 0, "shapes": [{"shape_id": "000018"}]}, {"index": 1, "shapes": []}]}
        meta = {"format": "pptx", "run_id": "r-1"}
        base = {"version": "1", "format": "pptx", "run_id": "r-1", "style": "concise",
                "changes": [{"location": "A", "change": "B", "rule": "C"}]}
        ok = dict(base, default_font={"font_size": 16}, shapes=[{"page_index": 0, "shape_id": "000018", "font_size": 20}],
                  moves=[{"from": 1, "to": 0}], page_numbers=True)
        self.assertEqual(planspec.validate(ok, meta, structure), [])
        bad = dict(base, shapes=[{"page_index": 5, "shape_id": "nope"}], moves=[{"from": 0, "to": 9}])
        codes = {i["code"] for i in planspec.validate(bad, meta, structure)}
        self.assertIn("plan.pptx.shapes.page", codes)
        self.assertIn("plan.pptx.moves.range", codes)


if __name__ == "__main__":
    unittest.main()
