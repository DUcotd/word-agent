"""服务级错误类型。

为什么单独定义：HTTP 层需要把"业务语义失败"与"程序缺陷"区分开，
前者返回稳定的 code 供调用方分支处理，后者统一 500 且不泄露堆栈。
"""

from __future__ import annotations

from typing import Any


class ServiceError(Exception):
    """带稳定错误码的业务异常。"""

    def __init__(
        self,
        code: str,
        message: str,
        status: int = 400,
        detail: Any = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.status = status
        self.detail = detail

    def to_payload(self) -> dict[str, Any]:
        """转换成契约规定的错误体（camelCase）。"""
        payload: dict[str, Any] = {"code": self.code, "message": self.message}
        if self.detail is not None:
            payload["detail"] = self.detail
        return payload


class Unauthorized(ServiceError):
    def __init__(self, message: str, detail: Any = None) -> None:
        super().__init__("Unauthorized", message, 401, detail)


class InvalidRequest(ServiceError):
    def __init__(self, message: str, detail: Any = None) -> None:
        super().__init__("InvalidRequest", message, 400, detail)


class PathNotAllowed(ServiceError):
    def __init__(self, message: str, detail: Any = None) -> None:
        super().__init__("PathNotAllowed", message, 403, detail)


class PdfUnreadable(ServiceError):
    def __init__(self, message: str, detail: Any = None) -> None:
        super().__init__("PdfUnreadable", message, 422, detail)
