"""editor_sdk 标准库客户端：端点发现 + JSON-RPC 调用。

协议（2026-12-31 在本机 WorkBuddy 5.14.2 实测）：
  POST http://127.0.0.1:<port>/mcp
  {"jsonrpc":"2.0","id":1,"method":"tools/list"|"tools/call","params":{...}}
  显式端口（EDITOR_SDK_PORT）时带 Authorization: Bearer <EDITOR_SDK_TOKEN>。

不引用客户端插件缓存里的任何脚本；只用 urllib。
"""

from __future__ import annotations

import json
import os
import socket
import urllib.error
import urllib.request

DEFAULT_PORT = 39099
SCAN_COUNT = 10
PROBE_TIMEOUT = 1.5
DEFAULT_TIMEOUT = 120


class EditorSdkError(Exception):
    """editor_sdk 不可用或调用失败。"""

    def __init__(self, message: str, kind: str = "unavailable", detail: dict | None = None):
        super().__init__(message)
        self.kind = kind
        self.detail = detail or {}


def _env(*names: str) -> str | None:
    for name in names:
        value = os.environ.get(name) or os.environ.get(name.lower())
        if value:
            return value
    return None


def _token() -> str | None:
    return _env("EDITOR_SDK_TOKEN", "editor_sdk_token")


def endpoint(port: int | str) -> str:
    return f"http://127.0.0.1:{port}/mcp"


def _send(url: str, method: str, params: dict | None, timeout: float, with_auth: bool) -> dict:
    data = json.dumps(
        {"jsonrpc": "2.0", "id": 1, "method": method, "params": params or {}},
        ensure_ascii=False,
    ).encode("utf-8")
    headers = {"Content-Type": "application/json", "Accept": "application/json"}
    if with_auth:
        token = _token()
        if token:
            headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, data=data, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _valid_tools_list(obj) -> bool:
    result = obj.get("result") if isinstance(obj, dict) else None
    return (
        isinstance(obj, dict)
        and obj.get("jsonrpc") == "2.0"
        and isinstance(result, dict)
        and isinstance(result.get("tools"), list)
    )


def discover() -> tuple[int, str, bool]:
    """返回 (port, url, trusted)。显式配置端口优先并视为可信（会带 token）。"""
    port = _env("EDITOR_SDK_PORT", "editor_sdk_port")
    if port:
        try:
            port_int = int(port)
        except ValueError as exc:
            raise EditorSdkError(f"EDITOR_SDK_PORT 不是数字：{port!r}", kind="config") from exc
        return port_int, endpoint(port_int), True

    failures = []
    for candidate in range(DEFAULT_PORT, DEFAULT_PORT + SCAN_COUNT):
        url = endpoint(candidate)
        try:
            obj = _send(url, "tools/list", {}, PROBE_TIMEOUT, with_auth=False)
        except urllib.error.HTTPError as exc:
            failures.append(f"{candidate}:{'需要鉴权(401)' if exc.code == 401 else f'HTTP {exc.code}'}")
            continue
        except (OSError, ValueError):
            failures.append(f"{candidate}:无服务")
            continue
        if _valid_tools_list(obj):
            return candidate, url, False
        failures.append(f"{candidate}:不是 editor_sdk 响应")
    raise EditorSdkError(
        "连接不上 editor_sdk 本地文档引擎（已探测端口 "
        f"{DEFAULT_PORT}-{DEFAULT_PORT + SCAN_COUNT - 1}：{'; '.join(failures) or '全部超时'}）。"
        "请确认 WorkBuddy 客户端正在运行且已升级到 5.14.2 或更高版本。",
        kind="unavailable",
        detail={"failures": failures},
    )


def rpc(method: str, params: dict | None = None, timeout: float = DEFAULT_TIMEOUT) -> dict:
    port, url, trusted = discover()
    try:
        obj = _send(url, method, params, timeout, with_auth=trusted)
    except urllib.error.HTTPError as exc:
        if exc.code == 401:
            raise EditorSdkError(
                "editor_sdk 拒绝访问（401 未授权）：请确认 EDITOR_SDK_TOKEN 正确。", kind="auth"
            ) from exc
        raise EditorSdkError(f"editor_sdk 返回 HTTP {exc.code}", kind="http") from exc
    except (socket.timeout, TimeoutError) as exc:
        raise EditorSdkError("editor_sdk 调用超时，文档引擎可能仍在处理大文件。", kind="timeout") from exc
    except urllib.error.URLError as exc:
        raise EditorSdkError(
            f"连接 editor_sdk 失败：{exc.reason}。请确认 WorkBuddy 客户端在运行。", kind="unavailable"
        ) from exc
    except (OSError, ValueError) as exc:
        raise EditorSdkError(f"editor_sdk 通信失败：{exc}", kind="unavailable") from exc
    if isinstance(obj, dict) and "error" in obj:
        err = obj["error"] or {}
        raise EditorSdkError(
            f"editor_sdk 返回错误：{err.get('message', err)}", kind="rpc", detail={"rpc_error": err}
        )
    return obj


def call_raw(name: str, arguments: dict | None = None, timeout: float = DEFAULT_TIMEOUT) -> dict:
    """调用工具，返回 {'text': str|None, 'data': dict, 'is_error': bool, 'raw': result}。"""
    resp = rpc("tools/call", {"name": name, "arguments": arguments or {}}, timeout)
    result = resp.get("result")
    if not isinstance(result, dict):
        raise EditorSdkError(f"editor_sdk 响应缺少 result（{name}）", kind="protocol")
    text = None
    for item in result.get("content") or []:
        if isinstance(item, dict) and isinstance(item.get("text"), str):
            text = item["text"]
            break
    data: dict = {}
    if text:
        try:
            parsed = json.loads(text)
            if isinstance(parsed, dict):
                data = parsed
        except (ValueError, TypeError):
            data = {}
    structured = result.get("structuredContent")
    if isinstance(structured, dict) and structured:
        data = structured
    return {
        "text": text,
        "data": data,
        "is_error": bool(result.get("isError")) or data.get("success") is False,
        "raw": result,
    }


def call(name: str, arguments: dict | None = None, timeout: float = DEFAULT_TIMEOUT) -> dict:
    """调用工具；isError 或 success=false 时抛 EditorSdkError(kind='tool')。"""
    out = call_raw(name, arguments, timeout)
    data = out["data"]
    if out["is_error"] or data.get("success") is False or data.get("error"):
        message = data.get("message") or (out["text"] or "")[:300] or f"{name} 调用失败"
        raise EditorSdkError(f"{name} 失败：{message}", kind="tool", detail={"data": data})
    return data


def close_quietly(file_id: str) -> None:
    """尽力关闭编辑器，不让关闭失败打断主流程。"""
    try:
        call_raw("close_file", {"file_id": file_id, "force": True}, timeout=30)
    except EditorSdkError:
        pass
