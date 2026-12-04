"""基于标准库 http.server 的本地 HTTP 服务。

为什么不用 FastAPI：目标环境未安装 fastapi/uvicorn，而本服务必须"能真实启动"。
标准库 ThreadingHTTPServer 完全够用，且没有额外部署风险（见 README「已知限制」）。
"""

from __future__ import annotations

import base64
import binascii
import json
import logging
import os
import sys
import threading
import time
import uuid
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable
from urllib.parse import urlparse

from . import SERVICE_VERSION
from .analyze import PdfError, analyze_pdf, diff_pdf, mupdf_version, pymupdf_version
from .errors import InvalidRequest, PathNotAllowed, PdfUnreadable, ServiceError, Unauthorized
from .paths import export_dir, resolve_pdf_path, state_dir
from .security import (
    NonceCache,
    SecurityConfig,
    load_or_create_token,
    origin_allowed,
    timestamp_fresh,
    token_matches,
)

LOGGER = logging.getLogger("wordagent.pdf_analyzer")

#: 上传临时文件的存活上限。正常情况下 analyze 结束就会删掉；
#: 这个上限只兜底"进程崩溃/被杀"留下的残骸。
UPLOAD_MAX_AGE_SECONDS = 3600

#: 上传文件的固定前缀与后缀，清理时只碰这个形状的文件。
UPLOAD_PREFIX = "upload_"
UPLOAD_SUFFIX = ".pdf"

#: 请求体上限（base64 PDF 可能较大，给 96MB）。
MAX_BODY_BYTES = 96 * 1024 * 1024


class PdfAnalyzerService:
    """把 HTTP 细节与业务逻辑分开，便于单元测试直接调用。"""

    def __init__(self, token: str, allowed_extra_roots: tuple[str, ...] = (), state: Path | None = None) -> None:
        self.token = token
        self.extra_roots = allowed_extra_roots
        self.state = state or state_dir()
        self.started_at = time.time()
        self.nonces = NonceCache()
        self.lock = threading.Lock()

    # -- 鉴权 -------------------------------------------------------------

    def authenticate(self, headers: Any) -> None:
        """校验 token / 时间戳 / nonce / Origin，任一失败抛 Unauthorized。"""
        origin = headers.get("Origin")
        if not origin_allowed(origin, SecurityConfig(self.token).allowed_origins):
            raise Unauthorized("Origin 不在白名单内", {"origin": origin})
        if not token_matches(self.token, headers.get("X-WAI-Token")):
            raise Unauthorized("X-WAI-Token 无效")
        ok, reason = timestamp_fresh(headers.get("X-WAI-Timestamp"), SecurityConfig(self.token).max_clock_skew_ms)
        if not ok:
            raise Unauthorized(reason)
        nonce = headers.get("X-WAI-Nonce")
        if not nonce:
            raise Unauthorized("缺少 X-WAI-Nonce")
        if not self.nonces.check_and_add(nonce):
            raise Unauthorized("nonce 重放", {"nonce": nonce})

    # -- 业务 -------------------------------------------------------------

    def health(self) -> dict[str, Any]:
        return {
            "ok": True,
            "version": SERVICE_VERSION,
            "pymupdfVersion": pymupdf_version(),
            "mupdfVersion": mupdf_version(),
            "uptimeMs": int((time.time() - self.started_at) * 1000),
        }

    def analyze(self, payload: dict[str, Any]) -> dict[str, Any]:
        path, uploaded = self._resolve_input(payload)
        options = payload.get("options") if isinstance(payload.get("options"), dict) else {}
        try:
            return analyze_pdf(path, options)
        except PdfError as exc:
            raise PdfUnreadable(str(exc)) from exc
        finally:
            # 上传的 PDF 是**文档正文的明文副本**，分析完必须立刻删掉。
            # 之前它一直留在 tmp/ 里，等于在用户机器上留下了一份不受管、不过期的文档副本。
            if uploaded:
                _remove_quietly(Path(path))

    def diff(self, payload: dict[str, Any]) -> dict[str, Any]:
        before_raw = payload.get("beforePath")
        after_raw = payload.get("afterPath")
        if not isinstance(before_raw, str) or not isinstance(after_raw, str):
            raise InvalidRequest("beforePath 与 afterPath 必填")
        before = resolve_pdf_path(before_raw, self.extra_roots)
        after = resolve_pdf_path(after_raw, self.extra_roots)
        options = payload.get("options") if isinstance(payload.get("options"), dict) else {}
        try:
            return diff_pdf(str(before), str(after), options)
        except PdfError as exc:
            raise PdfUnreadable(str(exc)) from exc

    def _resolve_input(self, payload: dict[str, Any]) -> tuple[str, bool]:
        """支持 path 与 base64 两种输入。

        返回 (路径, 是否本次上传产生的临时文件)。第二个值决定调用方要不要删它——
        调用方传来的 path 属于**别人的文件**，删了就是破坏用户数据。
        """
        raw_path = payload.get("path")
        raw_b64 = payload.get("base64")
        if raw_path and raw_b64:
            raise InvalidRequest("path 与 base64 只能二选一")
        if raw_path:
            return str(resolve_pdf_path(raw_path, self.extra_roots)), False
        if not raw_b64:
            raise InvalidRequest("必须提供 path 或 base64")
        if not isinstance(raw_b64, str):
            raise InvalidRequest("base64 必须是字符串")
        data = raw_b64
        if data.startswith("data:"):
            _, _, data = data.partition(",")
        try:
            blob = base64.b64decode(data, validate=True)
        except (binascii.Error, ValueError) as exc:
            raise InvalidRequest(f"base64 解码失败: {exc}") from exc
        if not blob.startswith(b"%PDF"):
            raise InvalidRequest("base64 内容不是 PDF（缺少 %PDF 头）")
        target = export_dir() / f"upload_{uuid.uuid4().hex}.pdf"
        with self.lock:
            target.write_bytes(blob)
        return str(target), True


class _Handler(BaseHTTPRequestHandler):
    server_version = "WordAgentPdfAnalyzer/" + SERVICE_VERSION
    protocol_version = "HTTP/1.1"

    service: PdfAnalyzerService  # 由工厂注入

    # -- 路由 -------------------------------------------------------------

    def do_GET(self) -> None:  # noqa: N802 - http.server 约定
        self._dispatch("GET")

    def do_POST(self) -> None:  # noqa: N802
        self._dispatch("POST")

    def do_OPTIONS(self) -> None:  # noqa: N802
        # CORS 预检：只回白名单 Origin，不带 token 校验
        origin = self.headers.get("Origin")
        if origin_allowed(origin, SecurityConfig(self.service.token).allowed_origins):
            self.send_response(HTTPStatus.NO_CONTENT)
            self._cors_headers(origin)
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header(
                "Access-Control-Allow-Headers",
                "Content-Type, X-WAI-Token, X-WAI-Timestamp, X-WAI-Nonce",
            )
            self.send_header("Access-Control-Max-Age", "600")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        self._send_json(HTTPStatus.FORBIDDEN, {"code": "Unauthorized", "message": "Origin 不在白名单内"})

    def _dispatch(self, method: str) -> None:
        started = time.perf_counter()
        route = urlparse(self.path).path.rstrip("/") or "/"
        status = HTTPStatus.OK
        try:
            if route == "/health":
                if method != "GET":
                    raise InvalidRequest("只接受 GET")
                self._send_json(HTTPStatus.OK, self.service.health())
                return
            self.service.authenticate(self.headers)
            # 顺手清扫超龄上传：崩溃/被杀留下的明文副本不该等到"下次再说"。
            sweep_stale_uploads()
            if route == "/analyze":
                if method != "POST":
                    raise InvalidRequest("只接受 POST")
                payload = self._read_json()
                self._send_json(HTTPStatus.OK, self.service.analyze(payload))
                return
            if route == "/diff":
                if method != "POST":
                    raise InvalidRequest("只接受 POST")
                payload = self._read_json()
                self._send_json(HTTPStatus.OK, self.service.diff(payload))
                return
            raise ServiceError("NotFound", f"未知路由 {route}", 404)
        except ServiceError as exc:
            status = HTTPStatus(exc.status)
            self._send_json(status, exc.to_payload())
        except Exception as exc:  # 兜底：不泄露堆栈给调用方
            # 完整堆栈只进服务端日志；响应体只给异常类型。
            # 原实现把 str(exc) 放进 detail 返回给调用方，异常文本可能夹带
            # 文件路径、PDF 内容片段等敏感信息，等于绕过"日志脱敏"从 HTTP 侧泄漏。
            LOGGER.exception("unhandled error on %s %s", method, route)
            status = HTTPStatus.INTERNAL_SERVER_ERROR
            self._send_json(
                status,
                {"code": "Internal", "message": "服务内部错误", "detail": type(exc).__name__},
            )
        finally:
            elapsed_ms = round((time.perf_counter() - started) * 1000, 2)
            LOGGER.info(
                json.dumps(
                    {
                        "ts": _iso_now(),
                        "module": "pdf-analyzer",
                        "method": method,
                        "route": route,
                        "status": int(status),
                        "durationMs": elapsed_ms,
                    },
                    ensure_ascii=False,
                )
            )

    # -- 工具 -------------------------------------------------------------

    def _read_json(self) -> dict[str, Any]:
        length_raw = self.headers.get("Content-Length")
        if not length_raw:
            raise InvalidRequest("缺少 Content-Length")
        try:
            length = int(length_raw)
        except ValueError as exc:
            raise InvalidRequest("Content-Length 不是整数") from exc
        if length <= 0:
            raise InvalidRequest("请求体为空")
        if length > MAX_BODY_BYTES:
            raise InvalidRequest(f"请求体超过上限 {MAX_BODY_BYTES} 字节")
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise InvalidRequest(f"JSON 解析失败: {exc}") from exc
        if not isinstance(payload, dict):
            raise InvalidRequest("请求体必须是 JSON 对象")
        return payload

    def _cors_headers(self, origin: str | None) -> None:
        if origin and origin_allowed(origin, SecurityConfig(self.service.token).allowed_origins):
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")

    def _send_json(self, status: HTTPStatus, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(int(status))
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self._cors_headers(self.headers.get("Origin"))
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def log_message(self, fmt: str, *args: Any) -> None:  # noqa: D401
        """压制默认 stderr 访问日志：本服务用结构化 JSON 日志。"""
        return


def _remove_quietly(path: Path) -> None:
    """删除文件；不存在或删不掉都不抛（清理失败不该让请求失败）。"""
    try:
        path.unlink()
    except FileNotFoundError:
        return
    except OSError as exc:  # 权限/占用：记一条日志，下一次扫描还会再试
        LOGGER.warning("upload cleanup failed: %s (%s)", type(exc).__name__, exc)


def sweep_stale_uploads(now: float | None = None, max_age_seconds: int = UPLOAD_MAX_AGE_SECONDS) -> int:
    """删除超龄的上传临时文件，返回删除数量。

    为什么需要它：analyze 的 finally 只覆盖"正常走完"的路径。
    进程崩溃、被杀、或上传后请求体解析失败，都会留下文件——
    而它们全是文档正文的明文副本，不能靠"下次再说"。
    """
    directory = export_dir()
    cutoff = (now if now is not None else time.time()) - max_age_seconds
    removed = 0
    try:
        entries = list(directory.iterdir())
    except OSError:
        return 0
    for entry in entries:
        name = entry.name
        if not (name.startswith(UPLOAD_PREFIX) and name.endswith(UPLOAD_SUFFIX)):
            continue
        try:
            if not entry.is_file() or entry.stat().st_mtime > cutoff:
                continue
        except OSError:
            continue
        _remove_quietly(entry)
        removed += 1
    if removed:
        LOGGER.info(json.dumps({"module": "pdf-analyzer", "event": "uploads-swept", "removed": removed}))
    return removed


def _iso_now() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%S", time.localtime()) + f".{int(time.time() * 1000) % 1000:03d}"


def _make_handler(service: PdfAnalyzerService) -> Callable[..., _Handler]:
    class BoundHandler(_Handler):
        pass

    BoundHandler.service = service
    return BoundHandler


class _QuietHTTPServer(ThreadingHTTPServer):
    """把客户端断开类错误降级为日志，避免刷屏到 stderr。

    为什么需要：加载项在超时/取消时会主动断连，这是正常现象，
    不应被当作服务端错误打印堆栈（会污染 Host 收集的日志）。
    """

    def handle_error(self, request: Any, client_address: Any) -> None:
        exc = sys.exc_info()[1]
        if isinstance(exc, (ConnectionAbortedError, ConnectionResetError, BrokenPipeError)):
            LOGGER.info(
                json.dumps(
                    {
                        "ts": _iso_now(),
                        "module": "pdf-analyzer",
                        "event": "client-disconnected",
                        "error": type(exc).__name__,
                    },
                    ensure_ascii=False,
                )
            )
            return
        super().handle_error(request, client_address)


def create_server(
    host: str = "127.0.0.1",
    port: int = 0,
    token: str | None = None,
    extra_roots: tuple[str, ...] = (),
) -> tuple[ThreadingHTTPServer, PdfAnalyzerService, Path]:
    """创建服务实例并写 port/token 文件，返回 (server, service, stateDir)。"""
    state = state_dir()
    token_path = state / "pdf-analyzer.token"
    resolved_token = token or load_or_create_token(token_path)
    service = PdfAnalyzerService(resolved_token, extra_roots, state)
    handler = _make_handler(service)
    httpd = _QuietHTTPServer((host, port), handler)
    httpd.daemon_threads = True
    actual_port = httpd.server_address[1]
    (state / "pdf-analyzer.port").write_text(str(actual_port), encoding="utf-8")
    return httpd, service, state


def configure_logging(log_dir: Path | None = None) -> Path:
    """结构化 JSON 日志写文件（默认 %LOCALAPPDATA%\\\\WordAgent\\\\logs）。"""
    target_dir = log_dir or (state_dir() / "logs")
    target_dir.mkdir(parents=True, exist_ok=True)
    log_path = target_dir / "pdf-analyzer.jsonl"
    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(message)s"))
    root = logging.getLogger("wordagent.pdf_analyzer")
    root.setLevel(logging.INFO)
    root.handlers = [handler]
    return log_path


def main(argv: list[str] | None = None) -> int:
    """命令行入口：--port / --host / --token / --allow-root。"""
    import argparse

    parser = argparse.ArgumentParser(description="WordAgent PDF / Layout Analyzer")
    parser.add_argument("--host", default="127.0.0.1")
    # 默认端口必须与加载项的 DEFAULT_PDF_ANALYZER_URL 一致。
    # 之前这里是 0（随机端口），而加载项写死 5180——两边永远连不上，
    # 表现为"设置里填对了地址，工具却一直报不可达"。
    # 仍允许显式传 0 用于测试（随机端口 + 写 port 文件）。
    parser.add_argument("--port", type=int, default=5180, help="监听端口；0 表示随机端口（测试用）")
    parser.add_argument("--token", default=None, help="覆盖 token 文件内容（测试用）")
    parser.add_argument("--allow-root", action="append", default=[], help="额外允许的 PDF 根目录")
    parser.add_argument("--no-log-file", action="store_true")
    args = parser.parse_args(argv)

    if not args.no_log_file:
        path = configure_logging()
        LOGGER.info(json.dumps({"ts": _iso_now(), "module": "pdf-analyzer", "event": "log-file", "path": str(path)}))
    else:
        logging.basicConfig(level=logging.INFO)

    httpd, service, state = create_server(args.host, args.port, args.token, tuple(args.allow_root))
    port = httpd.server_address[1]
    print(f"pdf-analyzer listening on http://{args.host}:{port}", flush=True)
    print(f"token file: {state / 'pdf-analyzer.token'}", flush=True)
    print(f"port file:  {state / 'pdf-analyzer.port'}", flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("shutting down", flush=True)
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
