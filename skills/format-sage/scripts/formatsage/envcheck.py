"""环境自检：客户端自带 Python、editor_sdk 端点与必需工具、workbuddy-pdf。"""

from __future__ import annotations

import shutil
import sys

from . import edsdk, runctx

MIN_PYTHON = (3, 8)

# 本版 docx 路线必需的 editor_sdk 工具（少一个就不能安全地读改）
REQUIRED_COMMON_TOOLS = ("open_file", "close_file", "save_file", "tools/list")
REQUIRED_DOC_TOOLS = (
    "open_file",
    "close_file",
    "save_file",
    "doc_get_version",
    "doc_resolve_document_structure",
    "doc_python_get_model",
    "doc_get_document_style",
    "doc_list_sections",
    "doc_modify_section",
    "doc_update_named_style",
    "doc_apply_named_style",
    "doc_set_document_style",
    "doc_set_page_number",
    "doc_insert_toc",
    "doc_get_paragraph_property",
    "doc_get_table_info",
    "doc_set_table_properties",
)

UPGRADE_HINT = "请把 WorkBuddy 升级到 5.14.2 或更高版本后重试，无需安装其他软件。"


def workbuddy_pdf_info() -> dict:
    exe = shutil.which("workbuddy-pdf") or shutil.which("workbuddy-pdf.exe")
    return {
        "ok": bool(exe),
        "path": exe,
        "required_for": ["pdf（v1.0）", "转图自检（verify 的渲染步骤）"],
        "note": None if exe else "未找到 workbuddy-pdf；md/docx 的结构与几何校验仍可用，转图自检不可用。",
    }


def check() -> dict:
    errors: list[dict] = []
    warnings: list[str] = []

    py_ok = sys.version_info >= MIN_PYTHON
    python = {"ok": py_ok, "version": sys.version.split()[0], "executable": sys.executable}
    if not py_ok:
        errors.append(
            {"code": "env.python", "message": f"Python 版本过低（{python['version']}），需要 3.8 及以上"}
        )

    sdk: dict = {"ok": False, "endpoint": None, "trusted": False, "tool_count": None, "missing_tools": []}
    try:
        port, url, trusted = edsdk.discover()
        sdk.update({"endpoint": url, "port": port, "trusted": trusted})
        version = edsdk.call("doc_get_version", {})
        version_tools = version.get("tools")
        if not isinstance(version_tools, list):
            raise edsdk.EditorSdkError("doc_get_version 没有返回 tools 列表", kind="protocol")
        listing = (edsdk.rpc("tools/list").get("result") or {}).get("tools") or []
        all_names = {item.get("name") for item in listing if isinstance(item, dict)}
        required = [t for t in REQUIRED_DOC_TOOLS if t != "tools/list"]
        missing = [t for t in required if t not in all_names]
        sdk.update(
            {
                "ok": not missing,
                "tool_count": len(all_names),
                "doc_tool_count": version.get("tool_count", len(version_tools)),
                "engine_version": version.get("engine_version"),
                "build_time": version.get("build_time"),
                "missing_tools": missing,
            }
        )
        if missing:
            errors.append(
                {
                    "code": "env.editor_sdk.tools",
                    "message": f"editor_sdk 缺少必需工具：{', '.join(missing)}。{UPGRADE_HINT}",
                }
            )
    except edsdk.EditorSdkError as exc:
        sdk["error"] = str(exc)
        errors.append({"code": f"env.editor_sdk.{exc.kind}", "message": f"{exc} {UPGRADE_HINT}".strip()})

    pdf = workbuddy_pdf_info()
    if not pdf["ok"]:
        warnings.append(f"workbuddy-pdf 不可用：{pdf['note']}")

    cleanup = runctx.cleanup_stale()
    ok = not errors
    return {
        "ok": ok,
        "python": python,
        "editor_sdk": sdk,
        "workbuddy_pdf": pdf,
        "stale_runs_cleaned": cleanup,
        "upgrade_hint": UPGRADE_HINT,
        "errors": errors,
        "warnings": warnings,
    }
