"""路径守卫与状态文件位置。

为什么必须限制路径：本服务被设计成"只读临时目录里的 PDF"，
否则任意本机进程都能借它探测文件系统（development-plan.md 9.3）。
"""

from __future__ import annotations

import os
from pathlib import Path

from .errors import PathNotAllowed

STATE_DIR_ENV = "WORDAGENT_STATE_DIR"


def state_dir() -> Path:
    """%LOCALAPPDATA%\\WordAgent，与 Bridge/Host 共用同一目录。"""
    override = os.environ.get(STATE_DIR_ENV)
    if override:
        path = Path(override)
    else:
        local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        path = Path(local) / "WordAgent"
    path.mkdir(parents=True, exist_ok=True)
    return path


def export_dir() -> Path:
    """服务自己的临时目录，用于接收 base64 上传的 PDF。"""
    path = state_dir() / "tmp"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _norm(p: Path) -> str:
    return os.path.normcase(os.path.abspath(str(p)))


def _is_within(child: str, parent: str) -> bool:
    """按路径分段比较，避免 C:\\temp2 被误判为位于 C:\\temp 之内。"""
    child_parts = child.replace("/", "\\").split("\\")
    parent_parts = parent.replace("/", "\\").split("\\")
    if len(child_parts) < len(parent_parts):
        return False
    return child_parts[: len(parent_parts)] == parent_parts


def allowed_roots(extra: tuple[str, ...] = ()) -> list[Path]:
    """允许读取 PDF 的根目录集合。"""
    roots: list[Path] = [Path(os.environ.get("TEMP") or os.path.expanduser("~")), state_dir()]
    roots.extend(Path(e) for e in extra if e)
    uniq: list[Path] = []
    seen: set[str] = set()
    for r in roots:
        key = _norm(r)
        if key not in seen:
            seen.add(key)
            uniq.append(r)
    return uniq


def resolve_pdf_path(raw: str, extra_roots: tuple[str, ...] = ()) -> Path:
    """校验并解析一个 PDF 路径；不在允许范围内直接拒绝。"""
    if not isinstance(raw, str) or not raw.strip():
        raise PathNotAllowed("path 必须是非空字符串")
    if raw.startswith("\\\\"):
        raise PathNotAllowed("拒绝 UNC 路径")
    candidate = Path(raw)
    if not candidate.is_absolute():
        raise PathNotAllowed("必须是绝对路径")
    try:
        resolved = candidate.resolve(strict=True)
    except FileNotFoundError as exc:
        raise PathNotAllowed(f"文件不存在: {raw}") from exc
    except OSError as exc:
        raise PathNotAllowed(f"无法解析路径: {raw}", str(exc)) from exc
    if not resolved.is_file():
        raise PathNotAllowed(f"不是普通文件: {raw}")
    if resolved.suffix.lower() != ".pdf":
        raise PathNotAllowed("只接受 .pdf 文件")
    target = _norm(resolved)
    for root in allowed_roots(extra_roots):
        try:
            root_resolved = root.resolve(strict=False)
        except OSError:
            continue
        if _is_within(target, _norm(root_resolved)):
            return resolved
    raise PathNotAllowed(
        "路径不在允许的临时目录内",
        {"allowedRoots": [_norm(r.resolve(strict=False)) for r in allowed_roots(extra_roots)]},
    )
