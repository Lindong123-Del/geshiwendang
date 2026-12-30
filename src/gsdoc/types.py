"""gsdoc 统一返回契约与异常类型定义。"""

from __future__ import annotations

import json
import stat
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


class GsdocError(Exception):
    """gsdoc 基础异常。"""

    code: str = "GSDOC_ERROR"

    def __init__(self, message: str, *, code: str | None = None, details: dict[str, Any] | None = None):
        super().__init__(message)
        if code:
            self.code = code
        self.details = details or {}


class SecurityError(GsdocError):
    """路径白名单或权限校验失败。"""

    code: str = "SECURITY_VIOLATION"


class OutputExistsError(GsdocError):
    """输出文件已存在且未显式允许覆盖。"""

    code: str = "OUTPUT_EXISTS"


class EngineMissingError(GsdocError):
    """可选外部引擎或模型未安装。"""

    code: str = "ENGINE_MISSING"


@dataclass
class ActionResult:
    """所有核心引擎、CLI、MCP、API 共享的标准结构化结果。"""

    ok: bool
    action: str
    inputs: list[str] = field(default_factory=list)
    outputs: list[str] = field(default_factory=list)
    input_bytes: int = 0
    output_bytes: int = 0
    summary: str = ""
    details: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    error: str | None = None
    error_code: str | None = None

    def to_dict(self) -> dict[str, Any]:
        saved_bytes = 0
        saved_percent = 0.0
        if self.input_bytes > 0 and self.output_bytes > 0:
            saved_bytes = self.input_bytes - self.output_bytes
            saved_percent = round((saved_bytes / self.input_bytes) * 100.0, 2)

        payload: dict[str, Any] = {
            "ok": self.ok,
            "action": self.action,
            "inputs": self.inputs,
            "outputs": self.outputs,
            "input_bytes": self.input_bytes,
            "output_bytes": self.output_bytes,
            "saved_bytes": saved_bytes,
            "saved_percent": saved_percent,
            "summary": self.summary,
            "details": self.details,
            "warnings": self.warnings,
            "error": self.error,
        }
        if self.error_code:
            payload["error_code"] = self.error_code
        return payload

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def file_size(path: str | Path) -> int:
    try:
        st = Path(path).stat()
    except OSError:
        return 0
    return st.st_size if stat.S_ISREG(st.st_mode) else 0


def total_size(paths: list[str | Path]) -> int:
    return sum(file_size(p) for p in paths)


def error_result(action: str, exc: Exception, *, inputs: list[str] | None = None) -> ActionResult:
    raw_code = getattr(exc, "code", None)
    code = raw_code if isinstance(raw_code, str) and raw_code else type(exc).__name__
    details = getattr(exc, "details", {})
    return ActionResult(
        ok=False,
        action=action,
        inputs=inputs or [],
        summary=f"{action} 失败: {exc}",
        details=details if isinstance(details, dict) else {},
        error=str(exc),
        error_code=code,
    )
