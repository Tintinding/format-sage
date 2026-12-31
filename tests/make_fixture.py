#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 docx 测试夹具（依赖 WorkBuddy 客户端自带的 editor_sdk；只在开发期跑一次）。

用法：python tests/make_fixture.py
产物：tests/fixtures/sample.docx —— 一份“排版杂乱”的样例：两个一级标题、一张表、若干段。
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "skills" / "format-sage" / "scripts"))

from formatsage import edsdk  # noqa: E402

MARKDOWN = """# 项目周报

本周完成三件事：修复登录超时、上线导出功能、整理客户反馈。

## 本周完成

| 事项 | 负责人 | 状态 |
| --- | --- | --- |
| 修复登录超时 | 张三 | 已完成 |
| 上线导出功能 | 李四 | 已完成 |

下周计划：性能优化、补充测试用例，联系 zhang@example.com 确认需求。

# 附：风险

支付回调偶发失败（约 0.3%），相关工单见 https://example.com/t/42 ，待排查。
"""


def main() -> int:
    out = ROOT / "tests" / "fixtures" / "sample.docx"
    out.parent.mkdir(parents=True, exist_ok=True)
    created = edsdk.call_raw("create_doc", {})
    text = created.get("text") or ""
    fid = text.split("file_id=")[1].split(",")[0].strip() if "file_id=" in text else None
    if not fid:
        print("create_doc 未返回 file_id：", text[:200])
        return 1
    tmp = ROOT / "tests" / "fixtures" / "_blank.docx"
    # create_doc 是异步的：等模型真正可用再保存
    import time

    for _ in range(20):
        try:
            edsdk.call("doc_get_outline", {"file_id": fid}, timeout=15)
            break
        except edsdk.EditorSdkError:
            time.sleep(0.5)
    try:
        edsdk.call("save_file", {"file_id": fid, "file_path": str(tmp)}, timeout=120)
        edsdk.close_quietly(fid)
        fid = str(tmp)
        edsdk.call("open_file", {"file_path": fid, "file_type": "doc", "wait": True}, timeout=120)
        edsdk.call("doc_insert_markdown", {"file_id": fid, "idx": 0, "markdown": MARKDOWN}, timeout=120)
        if out.exists():
            out.unlink()
        edsdk.call("save_file", {"file_id": fid, "file_path": str(out)}, timeout=120)
    finally:
        edsdk.close_quietly(fid)
        if tmp.exists():
            tmp.unlink()
    print("fixture written:", out, out.stat().st_size, "bytes")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
