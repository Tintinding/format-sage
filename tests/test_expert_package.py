# -*- coding: utf-8 -*-
"""专家包与内嵌 skill 的合规测试（纯标准库，无需安装任何依赖）。

运行：python -m unittest discover -s tests -v
"""

from __future__ import annotations

import json
import os
import re
import struct
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
EXPERT = REPO / "expert"
PLUGIN_JSON = EXPERT / ".codebuddy-plugin" / "plugin.json"
AGENT_MD = EXPERT / "agents" / "format-sage.md"
SKILL_MD = REPO / "skills" / "format-sage" / "SKILL.md"
AVATAR = EXPERT / "avatars" / "expert.png"

VALID_CATEGORIES = {
    "01-ProductDesign", "02-Engineering", "03-GameSpatial", "04-DataAI",
    "05-MarketingGrowth", "06-ContentCreative", "07-SalesCommerce",
    "08-FinanceInvestment", "09-OperationsHR", "10-ProjectQuality",
    "11-SecurityCompliance", "12-IndustryConsultant",
}


def split_md(text: str) -> tuple[str, dict[str, str], str]:
    m = re.match(r"^---\n(.*?)\n---\n?(.*)$", text, re.DOTALL)
    if not m:
        raise AssertionError("缺少 YAML frontmatter")
    fm = {}
    for line in m.group(1).splitlines():
        if ":" in line and not line.strip().startswith(("#", "-")):
            k, _, v = line.partition(":")
            fm[k.strip()] = v.strip().strip('"').strip("'")
    return m.group(1), fm, m.group(2)


class PluginJsonTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = json.loads(PLUGIN_JSON.read_text(encoding="utf-8"))

    def test_identifiers_consistent(self):
        d = self.data
        self.assertEqual(d["name"], "format-sage")
        self.assertEqual(d["plugin"], d["name"])
        self.assertEqual(d["agentName"], "format-sage")
        self.assertEqual(d["expertType"], "agent")
        self.assertTrue((EXPERT / "agents" / f"{d['agentName']}.md").is_file())

    def test_required_fields_and_i18n(self):
        for field in ("version", "description", "displayName", "profession",
                      "displayDescription", "defaultInitPrompt", "categoryId", "avatar"):
            self.assertIn(field, self.data, f"缺少字段 {field}")
            if field in ("displayName", "profession", "displayDescription", "defaultInitPrompt"):
                self.assertTrue(self.data[field].get("en") and self.data[field].get("zh"),
                                f"{field} 缺 en/zh")
        self.assertRegex(self.data["version"], r"^\d+\.\d+\.\d+$")

    def test_display_rules(self):
        d = self.data
        self.assertIn(d["categoryId"], VALID_CATEGORIES)
        self.assertEqual(d["displayName"]["zh"], "排版大圣")
        self.assertEqual(d["profession"]["zh"], "文档排版重构专家")
        zh_len = len(d["displayDescription"]["zh"])
        self.assertTrue(40 <= zh_len <= 50, f"displayDescription.zh 长度 {zh_len}（应 40–50）")

    def test_tags_and_prompts(self):
        d = self.data
        self.assertEqual(len(d["tags"]), 3)
        self.assertEqual(len(d["quickPrompts"]), 3)
        for item in d["tags"] + d["quickPrompts"]:
            self.assertTrue(item.get("en") and item.get("zh"))
        self.assertEqual(d["quickPrompts"][0], d["defaultInitPrompt"])

    def test_declared_paths_exist(self):
        self.assertIn("./agents/format-sage.md", self.data["agents"])
        self.assertIn("./skills/format-sage", self.data["skills"])
        # 能力层源码在仓库根 skills/ 下，发布时映射到专家包的 skills/format-sage/
        self.assertTrue((REPO / "skills" / "format-sage" / "SKILL.md").is_file())
        self.assertTrue((EXPERT / self.data["avatar"]).is_file())


class AgentMdTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = AGENT_MD.read_text(encoding="utf-8")
        cls.fm_text, cls.fm, cls.body = split_md(cls.text)

    def test_frontmatter(self):
        self.assertEqual(self.fm.get("name"), "format-sage")
        self.assertTrue(self.fm.get("description"))
        self.assertRegex(self.fm.get("description", ""), r"[A-Za-z]")
        self.assertIn("skills: [format-sage]", self.fm_text)
        self.assertNotIn("tools:", self.fm_text, "frontmatter 禁止声明 tools")

    def test_body_sections(self):
        for heading in ("## 核心能力", "## 工作流程", "## 输出规范", "## 注意事项"):
            self.assertIn(heading, self.body, f"缺少章节 {heading}")

    def test_references_cli_and_safety(self):
        for token in ("cli.py env-check", "cli.py route", "cli.py extract",
                      "cli.py check-plan", "cli.py apply", "cli.py verify", "cli.py report"):
            self.assertIn(token, self.body)
        self.assertIn("不覆盖", self.body)
        self.assertIn("只改排版", self.body)


class SkillMdTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = SKILL_MD.read_text(encoding="utf-8")
        cls.fm_text, cls.fm, cls.body = split_md(cls.text)

    def test_frontmatter(self):
        self.assertEqual(self.fm.get("name"), "format-sage")
        self.assertTrue(self.fm.get("description"))

    def test_subcommand_table_complete(self):
        for cmd in ("env-check", "route", "extract", "check-plan", "apply", "verify", "report", "finish"):
            self.assertIn(f"`{cmd}`", self.body, f"SKILL.md 缺子命令 {cmd}")
        self.assertIn("退出码", self.body)

    def test_zero_install_stated(self):
        self.assertIn("标准库", self.body)
        self.assertIn("editor_sdk", self.body)
        self.assertIn("workbuddy-pdf", self.body)


class AvatarTest(unittest.TestCase):
    def test_png_size_and_dimensions(self):
        raw = AVATAR.read_bytes()
        self.assertEqual(raw[:8], b"\x89PNG\r\n\x1a\n")
        w, h = struct.unpack(">II", raw[16:24])
        self.assertEqual((w, h), (512, 512))
        self.assertLessEqual(len(raw), 500 * 1024)


class StageAndValidateTest(unittest.TestCase):
    """把仓库源码映射到临时专家目录，跑真实的 validate_expert.py（须零错误）。"""

    def test_stage_and_validate(self):
        sys.path.insert(0, str(REPO / "tools"))
        try:
            import publish_expert
        finally:
            sys.path.pop(0)

        try:
            em = publish_expert.find_expert_manager()
        except SystemExit as exc:
            self.skipTest(f"未找到 expert-manager，跳过真实校验：{exc}")

        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "plugins" / "marketplaces" / "my-experts" / "plugins" / "format-sage"
            publish_expert.stage(dest)

            # 映射完整性：专家层 + 能力层都到位
            for rel in (".codebuddy-plugin/plugin.json", "agents/format-sage.md",
                        "avatars/expert.png", "README.md",
                        "skills/format-sage/SKILL.md",
                        "skills/format-sage/references/markdown.md",
                        "skills/format-sage/references/docx.md"):
                self.assertTrue((dest / rel).is_file(), f"缺文件 {rel}")

            env = dict(os.environ)
            env["WORKBUDDY_CONFIG_DIR"] = tmp
            proc = subprocess.run(
                [sys.executable, str(em / "validate_expert.py"), str(dest)],
                capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
            )
            self.assertEqual(proc.returncode, 0,
                             f"validate_expert.py 未通过：\n{proc.stdout}\n{proc.stderr}")
            self.assertNotIn("error(s)", proc.stdout.lower().replace("0 error(s)", "").replace("0 errors", ""))


class TestFiveSkillsLayout(unittest.TestCase):
    """PRD v0.7：专家内嵌 5 个 skill（入口 + markdown-formatting + docx/pptx/xlsx/pdf）。"""

    EXPECTED = ["./skills/format-sage", "./skills/markdown-formatting", "./skills/docx", "./skills/pptx", "./skills/xlsx", "./skills/pdf"]

    def test_plugin_declares_five_skills(self):
        data = json.loads(PLUGIN_JSON.read_text(encoding="utf-8"))
        self.assertEqual(data["skills"], self.EXPECTED)

    def test_all_skills_have_skill_md(self):
        for item in self.EXPECTED:
            rel = item[2:]
            skill_md = REPO / rel / "SKILL.md"
            self.assertTrue(skill_md.is_file(), f"缺 {rel}/SKILL.md")
            head = skill_md.read_text(encoding="utf-8")[:200]
            name = rel.split("/")[-1]
            self.assertIn(f"name: {name}", head)


if __name__ == "__main__":
    unittest.main()
