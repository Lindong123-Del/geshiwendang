"""gsdoc 零依赖、低 Token JSON-RPC 2.0 MCP stdio 服务器。

纯 Python 标准库实现，仅暴露 9 个高内聚复合工具，默认启用 MCP 路径白名单（PathGuard.for_mcp）
与本地审计日志（audit.jsonl），绝不向 stdout 输出任何非 JSON-RPC 协议内容。
"""

from __future__ import annotations

import contextlib
import copy
import fnmatch
import json
import os
import stat
import sys
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, TextIO

from gsdoc import __version__
from gsdoc.config import detect_engines, load_config
from gsdoc.security import PathGuard, write_audit_log
from gsdoc.types import ActionResult, GsdocError, error_result, file_size

SUPPORTED_PROTOCOL_VERSIONS = ("2025-03-26", "2024-11-05")
DEFAULT_PROTOCOL_VERSION = "2024-11-05"

_SENSITIVE_ARG_KEYS = frozenset({"user_password", "owner_password", "decrypt_password", "api_key"})
_MAX_SCAN_ENTRIES = 2000


def _build_tool_definitions() -> list[dict[str, Any]]:
    """构造 9 个低 Token MCP 工具定义（总 JSON 体积严格控制在 8,000 字符以内）。"""
    return [
        {
            "name": "gsdoc_status",
            "description": "Return gsdoc version, masked config, allowed_roots, and available engines.",
            "inputSchema": {"type": "object", "properties": {}},
        },
        {
            "name": "workspace_inspect",
            "description": "List files in allowed workspace directory or inspect a PDF/DOCX/XLSX/PPTX file.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "File path to inspect."},
                    "directory": {"type": "string", "description": "Dir to list (default: first allowed root)."},
                    "glob": {"type": "string", "description": "Glob filter (default '*')."},
                    "max_items": {"type": "integer", "description": "Max entries (default 100)."},
                },
            },
        },
        {
            "name": "pdf_process",
            "description": "PDF ops: inspect, compress, merge, split, extract, rotate, protect, to_images.",
            "inputSchema": {
                "type": "object",
                "required": ["action"],
                "properties": {
                    "action": {
                        "type": "string",
                        "enum": ["inspect", "compress", "merge", "split", "extract", "rotate", "protect", "to_images"],
                    },
                    "input_path": {"type": "string"},
                    "input_paths": {"type": "array", "items": {"type": "string"}, "description": "For merge."},
                    "output_path": {"type": "string"},
                    "output_dir": {"type": "string", "description": "For split/to_images."},
                    "level": {"type": "string", "enum": ["lossless", "balanced", "extreme"]},
                    "ranges": {"type": "string", "description": "e.g. '1-2;3-5' (split)."},
                    "chunk_size": {"type": "integer", "description": "Pages/part (split)."},
                    "pages": {"type": "string", "description": "e.g. '1-3,5' (extract/rotate/to_images)."},
                    "angle": {"type": "integer", "description": "Multiple of 90 (rotate)."},
                    "mode": {"type": "string", "enum": ["encrypt", "decrypt"]},
                    "user_password": {"type": "string"},
                    "owner_password": {"type": "string"},
                    "decrypt_password": {"type": "string"},
                    "dpi": {"type": "integer", "description": "36-600 (to_images)."},
                    "fmt": {"type": "string", "enum": ["png", "jpg", "jpeg", "webp"]},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "pdf_convert",
            "description": "Convert PDF to md/docx/xlsx/txt via auto/fast/ocr/mineru/vlm.",
            "inputSchema": {
                "type": "object",
                "required": ["input_path"],
                "properties": {
                    "input_path": {"type": "string"},
                    "to": {"type": "string", "enum": ["md", "docx", "xlsx", "txt"]},
                    "mode": {"type": "string", "enum": ["auto", "fast", "ocr", "mineru", "vlm"]},
                    "pages": {"type": "string"},
                    "output_path": {"type": "string"},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "watermark_remove",
            "description": "Detect/remove PDF or DOCX watermark. Defaults to dry_run=true; set dry_run=false to apply.",
            "inputSchema": {
                "type": "object",
                "required": ["input_path"],
                "properties": {
                    "input_path": {"type": "string"},
                    "dry_run": {"type": "boolean", "description": "Default true (preview only)."},
                    "output_path": {"type": "string"},
                    "keywords": {"type": "array", "items": {"type": "string"}},
                    "min_page_ratio": {"type": "number", "description": "PDF repeat ratio (0..1], default 0.5."},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "docx_edit",
            "description": "DOCX ops: inspect, fill_template, normalize_style, to_md, from_md.",
            "inputSchema": {
                "type": "object",
                "required": ["action", "input_path"],
                "properties": {
                    "action": {
                        "type": "string",
                        "enum": ["inspect", "fill_template", "normalize_style", "to_md", "from_md"],
                    },
                    "input_path": {"type": "string"},
                    "output_path": {"type": "string"},
                    "max_paragraphs": {"type": "integer"},
                    "replacements": {"type": "object", "description": "{{key}} map (fill_template)."},
                    "preset": {"type": "string", "enum": ["standard_cn", "official_cn", "academic_cn"]},
                    "custom_style": {"type": "object"},
                    "clean_blank_lines": {"type": "boolean"},
                    "style_tables": {"type": "boolean"},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "xlsx_edit",
            "description": "XLSX/CSV ops: inspect, update_cells, append_rows, merge, to_csv, from_csv.",
            "inputSchema": {
                "type": "object",
                "required": ["action"],
                "properties": {
                    "action": {
                        "type": "string",
                        "enum": ["inspect", "update_cells", "append_rows", "merge", "to_csv", "from_csv"],
                    },
                    "input_path": {"type": "string"},
                    "input_paths": {"type": "array", "items": {"type": "string"}, "description": "For merge."},
                    "output_path": {"type": "string"},
                    "output_dir": {"type": "string", "description": "For to_csv."},
                    "sheet": {"type": "string"},
                    "sheet_name": {"type": "string"},
                    "max_rows": {"type": "integer"},
                    "updates": {
                        "type": "array",
                        "items": {"type": "object"},
                        "description": "[{sheet,cell,value}] (update_cells).",
                    },
                    "rows": {"type": "array", "items": {"type": "array"}, "description": "For append_rows."},
                    "append_rows": {"type": "array", "items": {"type": "object"}},
                    "mode": {"type": "string", "enum": ["append_rows", "separate_sheets"]},
                    "add_source_column": {"type": "boolean"},
                    "encoding": {"type": "string"},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "pptx_edit",
            "description": "PPTX ops: inspect, fill_template, from_outline (file or raw Markdown/JSON).",
            "inputSchema": {
                "type": "object",
                "required": ["action"],
                "properties": {
                    "action": {"type": "string", "enum": ["inspect", "fill_template", "from_outline"]},
                    "input_path": {"type": "string"},
                    "outline_source": {"type": "string"},
                    "is_raw_text": {"type": "boolean"},
                    "template_path": {"type": "string"},
                    "replacements": {"type": "object"},
                    "output_path": {"type": "string"},
                    "force": {"type": "boolean"},
                },
            },
        },
        {
            "name": "office_convert",
            "description": "Convert between Office (DOCX/XLSX/PPTX), PDF, MD, CSV, TXT, and images.",
            "inputSchema": {
                "type": "object",
                "required": ["input_path", "to"],
                "properties": {
                    "input_path": {"type": "string"},
                    "to": {"type": "string", "description": "pdf/md/docx/xlsx/pptx/csv/txt/images."},
                    "output_path": {"type": "string"},
                    "output_dir": {"type": "string"},
                    "mode": {"type": "string", "enum": ["auto", "fast", "ocr", "mineru", "vlm"]},
                    "force": {"type": "boolean"},
                },
            },
        },
    ]


_TOOL_DEFINITIONS = _build_tool_definitions()


def _require_str(args: dict[str, Any], key: str) -> str:
    val = args.get(key)
    if not isinstance(val, str) or not val.strip():
        raise ValueError(f"缺少必填字符串参数: {key}")
    return val.strip()


def _require_list(args: dict[str, Any], key: str) -> list[Any]:
    val = args.get(key)
    if not isinstance(val, list) or not val:
        raise ValueError(f"缺少必填非空数组参数: {key}")
    return val


def _require_dict(args: dict[str, Any], key: str) -> dict[str, Any]:
    val = args.get(key)
    if not isinstance(val, dict):
        raise TypeError(f"缺少必填对象参数: {key}")
    return val


def _require_int(args: dict[str, Any], key: str) -> int:
    val = args.get(key)
    if isinstance(val, bool) or not isinstance(val, int):
        raise TypeError(f"参数 {key} 必须为整数")
    return val


def _optional_bool(args: dict[str, Any], key: str, default: bool) -> bool:
    val = args.get(key)
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    raise ValueError(f"参数 {key} 必须为布尔值")


def _optional_int(args: dict[str, Any], key: str, default: int) -> int:
    val = args.get(key)
    if val is None:
        return default
    if isinstance(val, bool) or not isinstance(val, int):
        raise ValueError(f"参数 {key} 必须为整数")
    return val


def _optional_float(args: dict[str, Any], key: str, default: float) -> float:
    val = args.get(key)
    if val is None:
        return default
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        raise TypeError(f"参数 {key} 必须为数字")
    return float(val)


def _is_valid_rpc_id(req_id: Any) -> bool:
    return isinstance(req_id, (str, int)) and not isinstance(req_id, bool)


def _collect_input_hints(args: dict[str, Any]) -> list[str]:
    inputs: list[str] = []
    for key in ("input_path", "path", "directory", "template_path"):
        v = args.get(key)
        if isinstance(v, str) and v.strip():
            inputs.append(v.strip())
    v_list = args.get("input_paths")
    if isinstance(v_list, list):
        inputs.extend(str(item) for item in v_list if item)
    if args.get("is_raw_text") is not True:
        outline = args.get("outline_source")
        if isinstance(outline, str) and outline.strip():
            inputs.append(outline.strip())
    return inputs


def _sanitize_audit_args(args: dict[str, Any]) -> dict[str, Any]:
    safe: dict[str, Any] = {}
    for k, v in args.items():
        if k in _SENSITIVE_ARG_KEYS:
            safe[k] = "***" if v else ""
        elif isinstance(v, (str, int, float, bool)) or v is None:
            safe[k] = v[:200] if isinstance(v, str) and len(v) > 200 else v
        elif isinstance(v, list):
            safe[k] = f"<list:{len(v)}>"
        elif isinstance(v, dict):
            safe[k] = f"<dict:{len(v)}>"
    return safe


def _jsonrpc_result(req_id: Any, result: dict[str, Any]) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": req_id, "result": result}


def _jsonrpc_error(req_id: Any, code: int, message: str, data: Any = None) -> dict[str, Any]:
    err: dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        err["data"] = data
    return {"jsonrpc": "2.0", "id": req_id, "error": err}


class GsdocMcpServer:
    """低 Token、纯标准库实现的 gsdoc MCP JSON-RPC 2.0 服务端。"""

    def list_tools(self) -> list[dict[str, Any]]:
        """返回 9 个暴露给 AI 客户端的 MCP 工具定义。"""
        return copy.deepcopy(_TOOL_DEFINITIONS)

    def handle_message(self, msg: dict[str, Any]) -> dict[str, Any] | None:
        """处理单条 JSON-RPC 2.0 消息；通知类消息返回 None。"""
        if not isinstance(msg, dict):
            return _jsonrpc_error(None, -32600, "Invalid Request: expected JSON object")

        has_id = "id" in msg
        req_id = msg.get("id")
        method = msg.get("method")
        params = msg.get("params")

        if has_id and not _is_valid_rpc_id(req_id):
            return _jsonrpc_error(None, -32600, "Invalid Request: id must be a string or integer")

        if not isinstance(method, str) or not method:
            if not has_id:
                return None
            return _jsonrpc_error(req_id, -32600, "Invalid Request: missing method")

        # JSON-RPC 2.0 notifications have no id and MUST NOT receive a response.
        if not has_id or method.startswith("notifications/"):
            return None

        if method == "initialize":
            client_ver = params.get("protocolVersion") if isinstance(params, dict) else None
            if isinstance(client_ver, str) and client_ver in SUPPORTED_PROTOCOL_VERSIONS:
                protocol_version = client_ver
            else:
                protocol_version = DEFAULT_PROTOCOL_VERSION
            return _jsonrpc_result(
                req_id,
                {
                    "protocolVersion": protocol_version,
                    "capabilities": {"tools": {}},
                    "serverInfo": {"name": "gsdoc", "version": __version__},
                },
            )

        if method == "ping":
            return _jsonrpc_result(req_id, {})

        if method == "tools/list":
            return _jsonrpc_result(req_id, {"tools": self.list_tools()})

        if method == "tools/call":
            if not isinstance(params, dict):
                return _jsonrpc_error(req_id, -32602, "Invalid params: expected object")
            tool_name = params.get("name")
            if not isinstance(tool_name, str) or not tool_name.strip():
                return _jsonrpc_error(req_id, -32602, "Invalid params: missing tool name")
            tool_args = params.get("arguments")
            if tool_args is None:
                tool_args = {}
            if not isinstance(tool_args, dict):
                return _jsonrpc_error(req_id, -32602, "Invalid params: arguments must be an object")

            payload = self.call_tool(tool_name.strip(), tool_args)
            json_str = json.dumps(payload, ensure_ascii=False)
            return _jsonrpc_result(
                req_id,
                {
                    "content": [{"type": "text", "text": json_str}],
                    "isError": not bool(payload.get("ok", False)),
                },
            )

        return _jsonrpc_error(req_id, -32601, f"Method not found: {method}")

    def call_tool(self, name: str, arguments: dict[str, Any] | None = None) -> dict[str, Any]:
        """执行指定工具并返回标准 ActionResult 字典（内置 MCP 路径护栏、异常捕获与审计日志）。"""
        args = arguments if isinstance(arguments, dict) else {}
        sub_action = str(args.get("action") or "").strip()
        audit_action = f"{name}:{sub_action}" if sub_action else name
        input_hints = _collect_input_hints(args)

        try:
            # 防止底层第三方库意外 print 到 stdout 污染 JSON-RPC 帧
            with contextlib.redirect_stdout(sys.stderr):
                result = self._dispatch_tool(name, args)
        except Exception as exc:  # noqa: BLE001
            result = error_result(audit_action, exc, inputs=input_hints)

        payload = result.to_dict()
        write_audit_log(
            source="mcp",
            action=result.action or audit_action,
            inputs=result.inputs or input_hints,
            outputs=result.outputs,
            ok=result.ok,
            error=result.error,
            details={
                "tool": name,
                "args": _sanitize_audit_args(args),
                "error_code": result.error_code,
            },
        )
        return payload

    def _dispatch_tool(self, name: str, args: dict[str, Any]) -> ActionResult:
        if name == "gsdoc_status":
            return self._handle_status()
        if name == "workspace_inspect":
            return self._handle_workspace_inspect(args)
        if name == "pdf_process":
            return self._handle_pdf_process(args)
        if name == "pdf_convert":
            return self._handle_pdf_convert(args)
        if name == "watermark_remove":
            return self._handle_watermark_remove(args)
        if name == "docx_edit":
            return self._handle_docx_edit(args)
        if name == "xlsx_edit":
            return self._handle_xlsx_edit(args)
        if name == "pptx_edit":
            return self._handle_pptx_edit(args)
        if name == "office_convert":
            return self._handle_office_convert(args)
        raise GsdocError(f"未知的 MCP 工具: {name}", code="UNKNOWN_TOOL")

    # ------------------------------------------------------------------
    # Tool handlers
    # ------------------------------------------------------------------

    def _handle_status(self) -> ActionResult:
        cfg = load_config()
        guard = PathGuard.for_mcp()
        engines = detect_engines()
        allowed_roots = [str(p) for p in guard.allowed_roots]
        return ActionResult(
            ok=True,
            action="gsdoc_status",
            summary=(
                f"gsdoc {__version__} 就绪（白名单目录 {len(allowed_roots)} 个，"
                f"MCP 路径保护={'开启' if guard.enforce else '关闭'}）"
            ),
            details={
                "version": __version__,
                "config": cfg.to_safe_dict(),
                "allowed_roots": allowed_roots,
                "enforce_mcp_roots": guard.enforce,
                "engines": engines,
            },
        )

    def _handle_workspace_inspect(self, args: dict[str, Any]) -> ActionResult:
        guard = PathGuard.for_mcp()
        raw_path = args.get("path")
        max_items = _optional_int(args, "max_items", 100)

        if isinstance(raw_path, str) and raw_path.strip():
            target = guard.check_path(raw_path.strip(), label="检视路径")
            if not target.exists():
                raise FileNotFoundError(f"路径不存在: {target}")
            if target.is_dir():
                return self._list_directory(
                    target,
                    glob_pattern=str(args.get("glob") or "*"),
                    max_items=max_items,
                    guard=guard,
                )
            return self._inspect_single_file(target, guard)

        raw_dir = args.get("directory")
        if isinstance(raw_dir, str) and raw_dir.strip():
            dir_path = guard.check_path(raw_dir.strip(), label="工作区目录")
        elif guard.allowed_roots:
            dir_path = guard.check_path(guard.allowed_roots[0], label="工作区目录")
        else:
            dir_path = guard.check_path(Path.cwd(), label="工作区目录")

        if not dir_path.exists() or not dir_path.is_dir():
            raise FileNotFoundError(f"工作区目录不存在: {dir_path}")

        return self._list_directory(
            dir_path,
            glob_pattern=str(args.get("glob") or "*"),
            max_items=max_items,
            guard=guard,
        )

    def _inspect_single_file(self, target: Path, guard: PathGuard) -> ActionResult:
        ext = target.suffix.lower()
        if ext == ".pdf":
            from gsdoc.core.pdf_ops import pdf_inspect

            return pdf_inspect(target, guard=guard)
        if ext == ".docx":
            from gsdoc.core.docx_ops import docx_inspect

            return docx_inspect(target, guard=guard)
        if ext == ".xlsx":
            from gsdoc.core.xlsx_ops import xlsx_inspect

            return xlsx_inspect(target, guard=guard)
        if ext == ".pptx":
            from gsdoc.core.pptx_ops import pptx_inspect

            return pptx_inspect(target, guard=guard)

        st = target.stat()
        mtime = datetime.fromtimestamp(st.st_mtime, tz=UTC).isoformat()
        sz = file_size(target)
        return ActionResult(
            ok=True,
            action="workspace_inspect",
            inputs=[str(target)],
            input_bytes=sz,
            summary=f"文件信息：{target.name}（{sz} 字节，类型 {ext or '无扩展名'}）",
            details={
                "path": str(target),
                "name": target.name,
                "extension": ext,
                "size_bytes": sz,
                "modified_utc": mtime,
            },
        )

    def _list_directory(
        self,
        dir_path: Path,
        *,
        glob_pattern: str,
        max_items: int,
        guard: PathGuard,
    ) -> ActionResult:
        pattern = (glob_pattern or "*").strip() or "*"
        norm_pat = pattern.replace("\\", "/")
        if (
            norm_pat.startswith("/")
            or (len(norm_pat) >= 2 and norm_pat[1] == ":")
            or ".." in norm_pat.split("/")
        ):
            raise GsdocError(
                f"非法的 glob 匹配模式（禁止绝对路径或 '..' 上级跳转）: {pattern}",
                code="SECURITY_VIOLATION",
            )

        limit = max(1, min(max_items, 500))
        collected: list[dict[str, Any]] = []
        truncated = False
        scanned = 0

        def _append_entry(entry_path: Path) -> None:
            try:
                resolved = guard.check_path(entry_path, label="工作区条目")
            except GsdocError:
                return
            try:
                st = resolved.stat()
            except OSError:
                return
            is_dir = stat.S_ISDIR(st.st_mode)
            sz = 0 if is_dir else st.st_size
            collected.append(
                {
                    "path": str(resolved),
                    "name": resolved.name,
                    "is_dir": is_dir,
                    "ext": "" if is_dir else resolved.suffix.lower(),
                    "size_bytes": sz,
                }
            )

        if "/" not in norm_pat and "**" not in norm_pat:
            match_all = norm_pat == "*"
            with os.scandir(dir_path) as it:
                for entry in it:
                    scanned += 1
                    if scanned > _MAX_SCAN_ENTRIES:
                        truncated = True
                        break
                    if not match_all and not fnmatch.fnmatch(entry.name, norm_pat):
                        continue
                    _append_entry(Path(entry.path))
        else:
            for entry in dir_path.glob(norm_pat):
                scanned += 1
                if scanned > _MAX_SCAN_ENTRIES:
                    truncated = True
                    break
                _append_entry(entry)

        collected.sort(key=lambda item: (not item["is_dir"], item["name"].lower()))
        if len(collected) > limit:
            truncated = True
            items = collected[:limit]
        else:
            items = collected

        return ActionResult(
            ok=True,
            action="workspace_inspect",
            inputs=[str(dir_path)],
            summary=f"工作区目录 {dir_path} 共匹配 {len(items)} 项" + ("（已截断）" if truncated else ""),
            details={
                "directory": str(dir_path),
                "glob": pattern,
                "count": len(items),
                "truncated": truncated,
                "allowed_roots": [str(r) for r in guard.allowed_roots],
                "items": items,
            },
        )

    def _handle_pdf_process(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.pdf_ops import (
            pdf_compress,
            pdf_extract_pages,
            pdf_inspect,
            pdf_merge,
            pdf_protect,
            pdf_rotate,
            pdf_split,
            pdf_to_images,
        )

        guard = PathGuard.for_mcp()
        action = _require_str(args, "action").lower()
        force = _optional_bool(args, "force", False)

        if action == "inspect":
            return pdf_inspect(_require_str(args, "input_path"), guard=guard)

        if action == "compress":
            return pdf_compress(
                _require_str(args, "input_path"),
                output_path=args.get("output_path"),
                level=str(args.get("level") or "balanced"),
                force=force,
                guard=guard,
            )

        if action == "merge":
            paths = _require_list(args, "input_paths")
            return pdf_merge(
                [str(p) for p in paths],
                output_path=args.get("output_path"),
                force=force,
                guard=guard,
            )

        if action == "split":
            chunk_size = args.get("chunk_size")
            if chunk_size is not None and (isinstance(chunk_size, bool) or not isinstance(chunk_size, int)):
                raise ValueError("chunk_size 必须为正整数")
            return pdf_split(
                _require_str(args, "input_path"),
                output_dir=args.get("output_dir"),
                ranges=args.get("ranges"),
                chunk_size=chunk_size,
                guard=guard,
            )

        if action == "extract":
            return pdf_extract_pages(
                _require_str(args, "input_path"),
                _require_str(args, "pages"),
                output_path=args.get("output_path"),
                force=force,
                guard=guard,
            )

        if action == "rotate":
            return pdf_rotate(
                _require_str(args, "input_path"),
                _require_int(args, "angle"),
                output_path=args.get("output_path"),
                pages=args.get("pages"),
                force=force,
                guard=guard,
            )

        if action == "protect":
            return pdf_protect(
                _require_str(args, "input_path"),
                output_path=args.get("output_path"),
                mode=str(args.get("mode") or "encrypt"),
                user_password=str(args.get("user_password") or ""),
                owner_password=args.get("owner_password"),
                decrypt_password=str(args.get("decrypt_password") or ""),
                force=force,
                guard=guard,
            )

        if action == "to_images":
            dpi_val = _optional_int(args, "dpi", 150)
            return pdf_to_images(
                _require_str(args, "input_path"),
                output_dir=args.get("output_dir"),
                dpi=dpi_val,
                fmt=str(args.get("fmt") or "png"),
                pages=args.get("pages"),
                guard=guard,
            )

        raise ValueError(
            f"不支持的 pdf_process action: '{action}'（可选: inspect/compress/merge/split/extract/rotate/protect/to_images）"
        )

    def _handle_pdf_convert(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.pdf_convert import pdf_convert

        guard = PathGuard.for_mcp()
        return pdf_convert(
            _require_str(args, "input_path"),
            to=str(args.get("to") or "md"),
            output_path=args.get("output_path"),
            mode=str(args.get("mode") or "auto"),
            pages=args.get("pages"),
            force=_optional_bool(args, "force", False),
            guard=guard,
        )

    def _handle_watermark_remove(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.watermark import remove_watermark

        guard = PathGuard.for_mcp()
        dry_run = _optional_bool(args, "dry_run", True)

        keywords = args.get("keywords")
        if keywords is not None and not isinstance(keywords, list):
            raise ValueError("keywords 必须为字符串数组")

        ratio = _optional_float(args, "min_page_ratio", 0.5)

        return remove_watermark(
            _require_str(args, "input_path"),
            output_path=args.get("output_path"),
            dry_run=dry_run,
            keywords=[str(k) for k in keywords] if keywords is not None else None,
            min_page_ratio=ratio,
            force=_optional_bool(args, "force", False),
            guard=guard,
        )

    def _handle_docx_edit(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.docx_ops import (
            docx_fill_template,
            docx_inspect,
            docx_normalize_style,
            docx_to_markdown,
            markdown_to_docx,
        )

        guard = PathGuard.for_mcp()
        action = _require_str(args, "action").lower()
        input_path = _require_str(args, "input_path")
        force = _optional_bool(args, "force", False)

        if action == "inspect":
            max_p = _optional_int(args, "max_paragraphs", 80)
            return docx_inspect(input_path, max_paragraphs=max_p, guard=guard)

        if action == "fill_template":
            replacements = _require_dict(args, "replacements")
            return docx_fill_template(
                input_path,
                replacements={str(k): "" if v is None else str(v) for k, v in replacements.items()},
                output_path=args.get("output_path"),
                force=force,
                guard=guard,
            )

        if action == "normalize_style":
            custom_style = args.get("custom_style")
            if custom_style is not None and not isinstance(custom_style, dict):
                raise ValueError("custom_style 必须为对象")
            return docx_normalize_style(
                input_path,
                output_path=args.get("output_path"),
                preset=str(args.get("preset") or "standard_cn"),
                custom_style=custom_style,
                clean_blank_lines=_optional_bool(args, "clean_blank_lines", True),
                style_tables=_optional_bool(args, "style_tables", True),
                force=force,
                guard=guard,
            )

        if action == "to_md":
            return docx_to_markdown(
                input_path,
                output_path=args.get("output_path"),
                force=force,
                guard=guard,
            )

        if action == "from_md":
            return markdown_to_docx(
                input_path,
                output_path=args.get("output_path"),
                preset=str(args.get("preset") or "standard_cn"),
                force=force,
                guard=guard,
            )

        raise ValueError(
            f"不支持的 docx_edit action: '{action}'（可选: inspect/fill_template/normalize_style/to_md/from_md）"
        )

    def _handle_xlsx_edit(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.xlsx_ops import (
            csv_to_xlsx,
            xlsx_append_rows,
            xlsx_inspect,
            xlsx_merge,
            xlsx_to_csv,
            xlsx_update_cells,
        )

        guard = PathGuard.for_mcp()
        action = _require_str(args, "action").lower()
        force = _optional_bool(args, "force", False)

        if action == "inspect":
            max_rows = _optional_int(args, "max_rows", 30)
            return xlsx_inspect(
                _require_str(args, "input_path"),
                sheet=args.get("sheet") or args.get("sheet_name"),
                max_rows=max_rows,
                guard=guard,
            )

        if action == "update_cells":
            updates = args.get("updates")
            append_blocks = args.get("append_rows")
            if updates is None and append_blocks is None:
                raise ValueError("update_cells 至少需要提供 updates 或 append_rows")
            if updates is not None and not isinstance(updates, list):
                raise ValueError("updates 必须为数组")
            if append_blocks is not None and not isinstance(append_blocks, list):
                raise ValueError("append_rows 必须为数组")
            return xlsx_update_cells(
                _require_str(args, "input_path"),
                updates=updates or [],
                output_path=args.get("output_path"),
                append_rows=append_blocks,
                force=force,
                guard=guard,
            )

        if action == "append_rows":
            rows = _require_list(args, "rows")
            return xlsx_append_rows(
                _require_str(args, "input_path"),
                rows=rows,
                output_path=args.get("output_path"),
                sheet=args.get("sheet") or args.get("sheet_name"),
                force=force,
                guard=guard,
            )

        if action == "merge":
            paths = _require_list(args, "input_paths")
            add_src = args.get("add_source_column")
            if add_src is not None and not isinstance(add_src, bool):
                raise ValueError("add_source_column 必须为布尔值")
            return xlsx_merge(
                [str(p) for p in paths],
                output_path=args.get("output_path"),
                mode=str(args.get("mode") or "append_rows"),
                sheet_name=args.get("sheet_name") or args.get("sheet"),
                add_source_column=add_src,
                force=force,
                guard=guard,
            )

        if action == "to_csv":
            return xlsx_to_csv(
                _require_str(args, "input_path"),
                output_dir=args.get("output_dir"),
                sheet=args.get("sheet") or args.get("sheet_name"),
                encoding=str(args.get("encoding") or "utf-8-sig"),
                guard=guard,
            )

        if action == "from_csv":
            return csv_to_xlsx(
                _require_str(args, "input_path"),
                output_path=args.get("output_path"),
                sheet_name=str(args.get("sheet_name") or args.get("sheet") or "Sheet1"),
                force=force,
                guard=guard,
            )

        raise ValueError(
            f"不支持的 xlsx_edit action: '{action}'（可选: inspect/update_cells/append_rows/merge/to_csv/from_csv）"
        )

    def _handle_pptx_edit(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.pptx_ops import pptx_fill_template, pptx_from_outline, pptx_inspect

        guard = PathGuard.for_mcp()
        action = _require_str(args, "action").lower()
        force = _optional_bool(args, "force", False)

        if action == "inspect":
            return pptx_inspect(_require_str(args, "input_path"), guard=guard)

        if action == "fill_template":
            replacements = _require_dict(args, "replacements")
            return pptx_fill_template(
                _require_str(args, "input_path"),
                replacements={str(k): "" if v is None else str(v) for k, v in replacements.items()},
                output_path=args.get("output_path"),
                force=force,
                guard=guard,
            )

        if action == "from_outline":
            source = args.get("outline_source")
            if source is None:
                source = args.get("input_path")
            if not isinstance(source, str) or not source.strip():
                raise ValueError("from_outline 必须提供 outline_source 或 input_path")
            return pptx_from_outline(
                source,
                output_path=args.get("output_path"),
                template_path=args.get("template_path"),
                is_raw_text=_optional_bool(args, "is_raw_text", False),
                force=force,
                guard=guard,
            )

        raise ValueError(f"不支持的 pptx_edit action: '{action}'（可选: inspect/fill_template/from_outline）")

    def _handle_office_convert(self, args: dict[str, Any]) -> ActionResult:
        from gsdoc.core.office_convert import office_convert

        guard = PathGuard.for_mcp()
        return office_convert(
            _require_str(args, "input_path"),
            to=_require_str(args, "to"),
            output_path=args.get("output_path"),
            output_dir=args.get("output_dir"),
            mode=str(args.get("mode") or "auto"),
            force=_optional_bool(args, "force", False),
            guard=guard,
        )


def _write_json_line(out_stream: TextIO, payload: dict[str, Any] | list[dict[str, Any]]) -> None:
    out_stream.write(json.dumps(payload, ensure_ascii=False) + "\n")
    out_stream.flush()


def _dispatch_single_rpc(mcp_server: GsdocMcpServer, item: Any) -> dict[str, Any] | None:
    try:
        return mcp_server.handle_message(item)
    except Exception as exc:  # noqa: BLE001
        raw_id = item.get("id") if isinstance(item, dict) else None
        req_id = raw_id if _is_valid_rpc_id(raw_id) else None
        return _jsonrpc_error(req_id, -32603, f"Internal error: {exc}")


def run_stdio(
    *,
    in_stream: TextIO | None = None,
    out_stream: TextIO | None = None,
    server: GsdocMcpServer | None = None,
) -> None:
    """MCP stdio 主循环：逐行读取 UTF-8 JSON-RPC 2.0 消息（含批处理数组）并写出单行响应。"""
    if in_stream is None and hasattr(sys.stdin, "reconfigure"):
        with contextlib.suppress(AttributeError, ValueError, OSError):
            sys.stdin.reconfigure(encoding="utf-8", errors="replace")
    if out_stream is None and hasattr(sys.stdout, "reconfigure"):
        with contextlib.suppress(AttributeError, ValueError, OSError):
            sys.stdout.reconfigure(encoding="utf-8", newline="\n")

    reader = in_stream if in_stream is not None else sys.stdin
    writer = out_stream if out_stream is not None else sys.stdout
    mcp_server = server or GsdocMcpServer()

    try:
        for raw_line in reader:
            line = raw_line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError as exc:
                _write_json_line(writer, _jsonrpc_error(None, -32700, f"Parse error: {exc.msg}"))
                continue

            if isinstance(msg, list):
                if not msg:
                    _write_json_line(writer, _jsonrpc_error(None, -32600, "Invalid Request: empty batch"))
                    continue
                batch_responses: list[dict[str, Any]] = []
                for item in msg:
                    resp = _dispatch_single_rpc(mcp_server, item)
                    if resp is not None:
                        batch_responses.append(resp)
                if batch_responses:
                    _write_json_line(writer, batch_responses)
                continue

            response = _dispatch_single_rpc(mcp_server, msg)
            if response is not None:
                _write_json_line(writer, response)
    except (KeyboardInterrupt, BrokenPipeError):
        return


if __name__ == "__main__":
    run_stdio()

