"""公共工具：错误与信封、唯一输出路径、内容基线令牌。

本模块只用 Python 标准库。
"""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

# 退出码：0 成功 / 2 校验未通过 / 3 环境不可用 / 1 脚本异常
EXIT_OK = 0
EXIT_ERROR = 1
EXIT_VALIDATION = 2
EXIT_ENV = 3


def error(code: str, message: str, **extra) -> dict:
    item = {"code": code, "message": message}
    item.update({k: v for k, v in extra.items() if v is not None})
    return item


def issue(code: str, message: str) -> dict:
    """计划校验用的字段级问题（无严重级别）。"""
    return {"code": code, "message": message}


def unique_output_path(directory: Path, stem: str, suffix: str, ext: str) -> Path:
    """不覆盖任何已有文件：<原名><后缀><扩展名>，已存在则递增 (2)(3)…"""
    directory = Path(directory)
    candidate = directory / f"{stem}{suffix}{ext}"
    if not candidate.exists():
        return candidate
    n = 2
    while True:
        candidate = directory / f"{stem}{suffix}({n}){ext}"
        if not candidate.exists():
            return candidate
        n += 1


# ---- 内容基线：数字 / 链接 / 邮箱 ----
# 这些令牌代表“内容”，重排时一个都不能少、也不能凭空多出来。

_URL_RE = re.compile(r"https?://[^\s<>)\]\"'，。；）]+")
_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+")
_NUM_RE = re.compile(r"\d[\d,，]*(?:\.\d+)?%?")
# Markdown 行首的列表/标题序号属于排版记号，不算内容
_MD_LINE_MARK_RE = re.compile(r"^(\s*)(\d+)([.)、]\s)", re.M)
_MD_HEADING_MARK_RE = re.compile(
    r"^(#{1,6}\s+)(\d{1,2})(?:[.、)](?!\d)\s*|\s+)", re.M
)  # 标题行首 1–2 位序号（「## 2、目标」「## 2. 目标」「##### 4 风险」）算排版记号，不是内容
_CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def strip_md_markers(text: str) -> str:
    """去掉 Markdown 行首序号记号（列表 1. / 标题 ## 1.），避免把排版记号当内容。"""
    text = _MD_HEADING_MARK_RE.sub(r"\1", text)
    text = _MD_LINE_MARK_RE.sub(r"\1", text)
    return text


def strip_ooxml_fields(text: str) -> str:
    """去掉 OOXML 域控制段（\\x13 指令 \\x14 结果 \\x15）与控制字符，只留正文文字。"""
    out = []
    depth = 0
    for ch in text:
        o = ord(ch)
        if o == 0x13:
            depth += 1
            continue
        if o == 0x14:
            continue
        if o == 0x15:
            if depth > 0:
                depth -= 1
            continue
        if depth == 0 and o not in (0x07, 0x0D, 0x0A, 0x0B) and o >= 0x20:
            out.append(ch)
        elif depth == 0 and o in (0x07, 0x0D, 0x0A):
            out.append(" ")
    return "".join(out)


def extract_tokens(text: str) -> Counter:
    """抽取内容令牌（链接、邮箱、数字），返回计数。"""
    tokens: Counter = Counter()
    work = text
    for m in _URL_RE.finditer(work):
        value = m.group(0).rstrip(".,;:")
        tokens["url:" + value] += 1
    work = _URL_RE.sub(" ", work)
    for m in _EMAIL_RE.finditer(work):
        tokens["email:" + m.group(0)] += 1
    work = _EMAIL_RE.sub(" ", work)
    for m in _NUM_RE.finditer(work):
        value = m.group(0).replace("，", ",").rstrip(",.")
        if value and any(ch.isdigit() for ch in value):
            tokens["num:" + value] += 1
    return tokens


def fidelity(before: Counter, after: Counter) -> dict:
    """比较重排前后的令牌计数；返回缺失与新增清单。"""
    missing = []
    added = []
    for key, n in before.items():
        if after.get(key, 0) < n:
            missing.append({"token": key, "expected": n, "actual": after.get(key, 0)})
    for key, n in after.items():
        if before.get(key, 0) < n:
            added.append({"token": key, "expected": before.get(key, 0), "actual": n})
    missing.sort(key=lambda x: x["token"])
    added.sort(key=lambda x: x["token"])
    return {
        "ok": not missing and not added,
        "missing": missing,
        "added": added,
        "before_total": sum(before.values()),
        "after_total": sum(after.values()),
    }


def count_chars(text: str) -> int:
    """统计可见字符数（去空白）。"""
    return sum(1 for ch in text if not ch.isspace())
