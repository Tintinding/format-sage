#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""publish_expert.py —— 把仓库里的专家源码同步到 WorkBuddy 专家目录并走合规链路。

用法（仓库内 dev 脚本，只用标准库）：
    python tools/publish_expert.py              # 同步 → validate → register → package
    python tools/publish_expert.py --check-only  # 只同步 + validate（不注册、不打包）
    python tools/publish_expert.py --skip-package
    python tools/publish_expert.py --expert-manager <dir>   # 指定 expert-manager 的 scripts 目录
    python tools/publish_expert.py --dist-dir <dir>         # 打包输出目录（默认仓库 dist/）

做的事：
 1. 按 PRD 4.1 的映射，把 expert/ + skills/format-sage/ + references/ 复制到
    $WORKBUDDY_CONFIG_DIR/plugins/marketplaces/my-experts/plugins/format-sage/
    （未设时 ~/.workbuddy/...）；
 2. 自动发现最新版 expert-manager 的 scripts 目录；
 3. 依次执行 validate_expert.py（须零错误）→ register_expert.py → package_expert.py；
 4. 任一步失败立即中止并原样返回退出码。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
EXPERT_SRC = REPO / "expert"
SKILL_SRC = REPO / "skills" / "format-sage"
REFS_SRC = REPO / "references"

SKIP_NAMES = {"__pycache__", ".gitkeep", "Thumbs.db", ".DS_Store"}
SKIP_SUFFIXES = {".pyc", ".pyo"}


def plugin_info() -> dict:
    return json.loads((EXPERT_SRC / ".codebuddy-plugin" / "plugin.json").read_text(encoding="utf-8"))


def expert_plugins_dir() -> Path:
    config_dir = os.environ.get("WORKBUDDY_CONFIG_DIR", "").strip()
    base = Path(config_dir) if config_dir else Path.home() / ".workbuddy"
    return base / "plugins" / "marketplaces" / "my-experts" / "plugins"


def find_expert_manager(explicit: str | None = None) -> Path:
    if explicit:
        p = Path(explicit).resolve()
        if not (p / "validate_expert.py").is_file():
            raise SystemExit(f"找不到 validate_expert.py：{p}")
        return p

    root = Path.home() / ".workbuddy" / "plugins" / "cache" / "workbuddy-builtin" / "skill-expert-manager"
    candidates: list[tuple[tuple[int, ...], Path]] = []
    if root.is_dir():
        for d in root.iterdir():
            if not (d / "scripts" / "validate_expert.py").is_file():
                continue
            # 目录名形如 5.14.2-wb.47758149...，取前导语义版本号排序
            m = re.match(r"(\d+(?:\.\d+)*)", d.name)
            key = tuple(int(x) for x in (m.group(1).split(".") if m else []))
            candidates.append((key, d / "scripts"))
    if not candidates:
        raise SystemExit("未找到 expert-manager 缓存（~/.workbuddy/plugins/cache/workbuddy-builtin/skill-expert-manager/*/scripts）")
    return max(candidates, key=lambda item: item[0])[1]


def _copy_tree(src: Path, dst: Path) -> None:
    """逐文件复制，跳过缓存与垃圾文件；目录不存在则创建。"""
    for path in sorted(src.rglob("*")):
        rel = path.relative_to(src)
        if any(part in SKIP_NAMES for part in rel.parts):
            continue
        if path.is_file() and path.suffix in SKIP_SUFFIXES:
            continue
        target = dst / rel
        if path.is_dir():
            target.mkdir(parents=True, exist_ok=True)
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(path, target)


def stage(dest: Path) -> None:
    """把仓库源码映射成专家包目录（先清空目标目录再复制，只影响 dest 本身）。"""
    if dest.exists():
        shutil.rmtree(dest)
    dest.mkdir(parents=True)

    # 专家层
    _copy_tree(EXPERT_SRC / ".codebuddy-plugin", dest / ".codebuddy-plugin")
    _copy_tree(EXPERT_SRC / "agents", dest / "agents")
    _copy_tree(EXPERT_SRC / "avatars", dest / "avatars")
    if (EXPERT_SRC / "README.md").is_file():
        shutil.copy2(EXPERT_SRC / "README.md", dest / "README.md")

    # 能力层：入口 skill + 5 个 skill 目录（每个自带 SKILL.md；共享执行器在 format-sage/scripts）
    for skill_dir in sorted((REPO / "skills").iterdir()):
        if skill_dir.is_dir() and (skill_dir / "SKILL.md").is_file():
            _copy_tree(skill_dir, dest / "skills" / skill_dir.name)
    # references 只在仓库维护一份，发布时分发：入口 skill 保留合集，各 skill 拿自己的分册
    _copy_tree(REFS_SRC, dest / "skills" / "format-sage" / "references")
    for skill_name, ref_name in (("markdown-formatting", "markdown.md"), ("docx", "docx.md"),
                                 ("pptx", "pptx.md"), ("xlsx", "xlsx.md"), ("pdf", "pdf.md")):
        target = dest / "skills" / skill_name / "references"
        target.mkdir(parents=True, exist_ok=True)
        shutil.copy2(REFS_SRC / ref_name, target / ref_name)


def run_step(script: Path, args: list[str]) -> int:
    print(f"\n>> {' '.join([script.name, *args])}")
    proc = subprocess.run([sys.executable, str(script), *args], cwd=str(REPO))
    return proc.returncode


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="同步并发布 WorkBuddy 专家 format-sage")
    ap.add_argument("--check-only", action="store_true", help="只同步 + validate，不注册不打包")
    ap.add_argument("--skip-register", action="store_true", help="跳过 register_expert.py")
    ap.add_argument("--skip-package", action="store_true", help="跳过 package_expert.py")
    ap.add_argument("--expert-manager", help="expert-manager 的 scripts 目录（默认自动找最新缓存）")
    ap.add_argument("--dist-dir", default=str(REPO / "dist"), help="打包 zip 输出目录")
    args = ap.parse_args(argv)

    info = plugin_info()
    name = info["name"]

    em = find_expert_manager(args.expert_manager)
    dest = expert_plugins_dir() / name

    print(f"[publish] {name} -> {dest}")
    stage(dest)
    print(f"[publish] 已同步：{sum(1 for _ in dest.rglob('*') if _.is_file())} 个文件")

    rc = run_step(em / "validate_expert.py", [str(dest)])
    if rc != 0:
        print("\n❌ validate_expert.py 未通过，发布中止")
        return rc
    if args.check_only:
        print("\n✅ check-only：校验通过（未注册、未打包）")
        return 0

    if not args.skip_register:
        rc = run_step(em / "register_expert.py", [str(dest)])
        if rc != 0:
            print("\n❌ register_expert.py 未通过，发布中止")
            return rc

    if not args.skip_package:
        dist = Path(args.dist_dir).resolve()
        dist.mkdir(parents=True, exist_ok=True)
        rc = run_step(em / "package_expert.py", [str(dest), str(dist)])
        if rc != 0:
            print("\n❌ package_expert.py 未通过，发布中止")
            return rc

    print(f"\n✅ {name} 发布完成")
    return 0


if __name__ == "__main__":
    sys.exit(main())
