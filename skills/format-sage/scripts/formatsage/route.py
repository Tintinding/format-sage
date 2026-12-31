"""格式路由：按扩展名、旧格式、大小上限判定本机这一版能不能做。"""

from __future__ import annotations

import os
from pathlib import Path

from . import common

# Q8 上限（PRD FR-9）
SIZE_LIMIT = 50 * 1024 * 1024
MD_SIZE_LIMIT = 1 * 1024 * 1024

OLD_FORMATS = {".doc": "docx", ".ppt": "pptx", ".xls": "xlsx"}
NEW_FORMATS = {".md": "md", ".markdown": "md", ".docx": "docx", ".pptx": "pptx", ".xlsx": "xlsx", ".pdf": "pdf"}

# v0.1 支持的格式（其余格式在后续版本启用）
SUPPORTED_V0_1 = {"md", "docx", "pptx", "xlsx", "pdf"}

VERSION_NOTE = {
    "md": "v0.1 已支持",
    "docx": "v0.1 已支持",
    "pptx": "v0.1 已支持",
    "xlsx": "v0.1 已支持",
    "pdf": "v0.1 已支持（仅文字型 PDF，重建输出）",
}


def route_path(path: str) -> dict:
    """返回路由结论。不抛异常，由调用方决定退出码。"""
    p = Path(path).expanduser()
    data: dict = {
        "path": str(p),
        "exists": p.is_file(),
        "format": None,
        "old_format": False,
        "size_bytes": None,
        "size_limit_bytes": None,
        "over_limit": False,
        "supported": False,
        "route": None,
        "reason": "",
        "next_step": "",
    }
    if not data["exists"]:
        data["route"] = "not_found"
        data["reason"] = "找不到该文件（路径不存在或不是文件）"
        data["next_step"] = "请确认路径，或直接把文件发进来"
        return data

    ext = p.suffix.lower()
    data["size_bytes"] = os.path.getsize(p)
    if ext in OLD_FORMATS:
        data["old_format"] = True
        data["format"] = OLD_FORMATS[ext]
        data["supported"] = False
        data["route"] = "old_format"
        data["reason"] = (
            f"旧格式 {ext} 对应新格式 .{OLD_FORMATS[ext]}；旧格式支持在 v0.2 起提供，本版尚未支持"
        )
        data["next_step"] = "先询问用户是否接受换成新格式；本版可先用 Office / WPS 另存为新格式后再发"
        return data

    fmt = NEW_FORMATS.get(ext)
    if fmt is None:
        data["route"] = "unsupported_format"
        data["reason"] = f"扩展名 {ext or '(无)'} 不在支持范围（md / docx / pptx / xlsx / pdf）"
        data["next_step"] = "说明本专家只做这五种格式的同格式重排，并建议改用对应内置能力"
        return data

    data["format"] = fmt
    limit = MD_SIZE_LIMIT if fmt == "md" else SIZE_LIMIT
    data["size_limit_bytes"] = limit
    if data["size_bytes"] > limit:
        data["over_limit"] = True
        data["route"] = "over_limit"
        data["reason"] = f"文件 {data['size_bytes']} 字节，超过上限 {limit} 字节（{fmt}）"
        data["next_step"] = "告知超出上限并给出分章 / 拆表 / 拆册三个选项"
        return data

    if fmt not in SUPPORTED_V0_1:
        data["route"] = "not_supported_yet"
        data["reason"] = VERSION_NOTE.get(fmt, "本版暂不支持")
        data["next_step"] = "如实告知该格式在当前版本尚未支持"
        return data

    data["supported"] = True
    data["route"] = fmt
    data["reason"] = "可以处理"
    data["next_step"] = "extract 抽取结构与基线"
    return data


def check_or_outcome(path: str) -> tuple[dict, dict | None]:
    """路由并把不可处理情形转成结构化错误。"""
    data = route_path(path)
    if data["route"] == "not_found":
        return data, common.error("route.not_found", data["reason"], path=data["path"])
    return data, None
