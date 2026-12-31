"""运行目录：每次调用在系统临时目录建 formatsage-<run_id>，结束或异常时清理。"""

from __future__ import annotations

import json
import re
import shutil
import tempfile
import time
import uuid
from pathlib import Path

RUN_PREFIX = "formatsage-"
RUN_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{2,79}$")


class RunError(Exception):
    """运行目录或 run_id 不合法。"""


def runs_root() -> Path:
    return Path(tempfile.gettempdir())


def run_dir(run_id: str) -> Path:
    if not isinstance(run_id, str) or not RUN_ID_RE.match(run_id):
        raise RunError(f"run_id 不合法：{run_id!r}")
    path = runs_root() / f"{RUN_PREFIX}{run_id}"
    if not path.is_dir():
        raise RunError(f"找不到运行目录（可能已 finish 或被清理）：{path}")
    return path


def create_run() -> tuple[str, Path]:
    run_id = time.strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]
    path = runs_root() / f"{RUN_PREFIX}{run_id}"
    path.mkdir(parents=True, exist_ok=False)
    return run_id, path


def meta_path(directory: Path) -> Path:
    return directory / "meta.json"


def save_meta(directory: Path, meta: dict) -> None:
    meta_path(directory).write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def load_meta(directory: Path) -> dict:
    file = meta_path(directory)
    if not file.is_file():
        raise RunError("运行目录缺少 meta.json，可能已损坏；请重新 extract")
    return json.loads(file.read_text(encoding="utf-8"))


def load_run(run_id: str) -> tuple[Path, dict]:
    directory = run_dir(run_id)
    return directory, load_meta(directory)


def cleanup(directory: Path) -> None:
    if directory.is_dir():
        shutil.rmtree(directory, ignore_errors=True)


def cleanup_stale(max_age_hours: float = 24.0) -> int:
    """清理超过 max_age_hours 的残留运行目录（env-check 顺手做）。"""
    removed = 0
    now = time.time()
    for child in runs_root().glob(f"{RUN_PREFIX}*"):
        try:
            if child.is_dir() and now - child.stat().st_mtime > max_age_hours * 3600:
                shutil.rmtree(child, ignore_errors=True)
                removed += 1
        except OSError:
            continue
    return removed


def rel(run_path: Path, target: Path) -> str:
    """把运行目录内的文件写成相对路径，方便模型引用。"""
    try:
        return str(Path(target).relative_to(run_path))
    except ValueError:
        return str(target)
