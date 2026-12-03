"""本地桥安全：token、Origin 白名单、时间戳 + nonce 防重放、文件 ACL。

为什么自己做而不引三方库：本服务只依赖标准库 + PyMuPDF，避免安装失败阻塞部署；
同时这些规则必须与 Word Bridge 完全一致（见 SERVICES-HTTP-CONTRACT.md 通用头）。
"""

from __future__ import annotations

import base64
import hmac
import os
import secrets
import subprocess
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

#: 允许的时钟偏差（毫秒）。契约要求 > 60s 拒绝。
MAX_CLOCK_SKEW_MS = 60_000

#: nonce 保留窗口（秒）。契约要求 5 分钟内不得重复。
NONCE_TTL_SECONDS = 300

#: Origin 白名单前缀。
ALLOWED_ORIGIN_PREFIXES = (
    "https://localhost:",
    "https://localhost/",
    "http://localhost:",
    "http://localhost/",
    "https://127.0.0.1:",
    "https://127.0.0.1/",
    "http://127.0.0.1:",
    "http://127.0.0.1/",
)


@dataclass
class SecurityConfig:
    """服务安全配置。"""

    token: str
    allowed_origins: tuple[str, ...] = ALLOWED_ORIGIN_PREFIXES
    max_clock_skew_ms: int = MAX_CLOCK_SKEW_MS
    nonce_ttl_seconds: int = NONCE_TTL_SECONDS
    require_origin: bool = True


@dataclass
class NonceCache:
    """nonce 去重缓存；按时间窗口淘汰，避免无界增长。"""

    ttl_seconds: int = NONCE_TTL_SECONDS
    _seen: dict[str, float] = field(default_factory=dict)
    _lock: threading.Lock = field(default_factory=threading.Lock)

    def check_and_add(self, nonce: str, now: float | None = None) -> bool:
        """返回 True 表示首次出现；False 表示重放。"""
        current = time.time() if now is None else now
        with self._lock:
            self._evict(current)
            if nonce in self._seen:
                return False
            self._seen[nonce] = current
            return True

    def _evict(self, now: float) -> None:
        expired = [k for k, ts in self._seen.items() if now - ts > self.ttl_seconds]
        for k in expired:
            self._seen.pop(k, None)


def origin_allowed(origin: str | None, allowed: Iterable[str]) -> bool:
    """Origin 必须命中白名单前缀；缺省 Origin 一律拒绝。"""
    if not origin:
        return False
    lowered = origin.strip().lower()
    return any(lowered.startswith(prefix) for prefix in allowed)


def token_matches(expected: str, provided: str | None) -> bool:
    """常量时间比较，避免通过响应时间侧信道猜测 token。"""
    if not provided:
        return False
    return hmac.compare_digest(expected, provided.strip())


def timestamp_fresh(timestamp_ms: str | None, max_skew_ms: int, now_ms: int | None = None) -> tuple[bool, str]:
    """校验 Unix 毫秒时间戳是否在允许偏差内。"""
    if not timestamp_ms:
        return False, "缺少 X-WAI-Timestamp"
    try:
        value = int(str(timestamp_ms).strip())
    except (TypeError, ValueError):
        return False, "X-WAI-Timestamp 不是整数毫秒"
    current = int(time.time() * 1000) if now_ms is None else now_ms
    if abs(current - value) > max_skew_ms:
        return False, f"X-WAI-Timestamp 偏差超过 {max_skew_ms}ms"
    return True, ""


def generate_token() -> str:
    """生成 32 字节随机 token（URL-safe base64）。"""
    return base64.urlsafe_b64encode(secrets.token_bytes(32)).decode("ascii").rstrip("=")


def write_secret_file(path: Path, content: str) -> None:
    """写入 token/port 文件，并把 ACL 收紧到当前用户。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(content, encoding="utf-8")
    os.replace(tmp, path)
    restrict_acl(path)


def restrict_acl(path: Path) -> bool:
    """用 icacls 去掉继承权限，只保留当前用户。

    为什么保留失败也不抛：非 Windows 环境或受限沙箱下 icacls 可能不可用，
    此时应记录警告而不是让服务起不来；调用方会把结果写进日志。
    """
    if os.name != "nt":
        return False
    try:
        user = os.environ.get("USERNAME") or ""
        domain = os.environ.get("USERDOMAIN") or ""
        account = f"{domain}\\{user}" if domain else user
        if not account:
            return False
        result = subprocess.run(
            ["icacls", str(path), "/inheritance:r", "/grant:r", f"{account}:F"],
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        return result.returncode == 0
    except Exception:
        return False


def read_token(path: Path) -> str | None:
    """读取已存在的 token；不存在返回 None。"""
    try:
        return path.read_text(encoding="utf-8").strip() or None
    except OSError:
        return None


def load_or_create_token(path: Path, rotate: bool = False) -> str:
    """读取或生成 token。

    为什么默认复用：服务重启不应让已经拿到 token 的加载项失效；
    只有显式 rotate 才换新 token。
    """
    if not rotate:
        existing = read_token(path)
        if existing:
            return existing
    token = generate_token()
    write_secret_file(path, token)
    return token
