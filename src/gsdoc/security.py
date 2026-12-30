"""gsdoc 安全护栏：分场景路径白名单、防覆盖输出命名与审计日志。"""

from __future__ import annotations

import json
import os
import platform
from collections.abc import Iterable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from gsdoc.config import get_audit_log_path, load_config, normalize_win_path
from gsdoc.types import GsdocError, OutputExistsError, SecurityError


def _normalize_win_compare_path(p: Path) -> str:
    s = str(p)
    if s.startswith("\\\\?\\UNC\\") or s.startswith("\\\\?\\unc\\"):
        s = "\\\\" + s[8:]
    elif s.startswith("\\\\?\\"):
        s = s[4:]
    return s.lower().rstrip("\\")


def _is_within(target: Path, root: Path) -> bool:
    t_res = target.resolve(strict=False)
    r_res = root.resolve(strict=False)
    if platform.system() == "Windows":
        t_str = _normalize_win_compare_path(t_res)
        r_str = _normalize_win_compare_path(r_res)
        return t_str == r_str or t_str.startswith(r_str + "\\")
    try:
        t_res.relative_to(r_res)
        return True
    except ValueError:
        return False


def is_same_path(a: str | Path, b: str | Path) -> bool:
    """判断两个路径是否指向同一文件（Windows 大小写与 \\\\?\\ 前缀不敏感，并兼容硬链接/符号链接）。"""
    pa = normalize_win_path(a)
    pb = normalize_win_path(b)
    a_res = pa.resolve(strict=False)
    b_res = pb.resolve(strict=False)
    if platform.system() == "Windows":
        if _normalize_win_compare_path(a_res) == _normalize_win_compare_path(b_res):
            return True
    elif a_res == b_res:
        return True
    try:
        if pa.exists() and pb.exists() and os.path.samefile(pa, pb):
            return True
    except OSError:
        pass
    return False


class PathGuard:
    """路径白名单校验器。

    - MCP / AI 自动调用模式：默认 enforce=True，强制路径落在白名单目录内。
    - 人工 GUI / 本地 CLI 模式：默认 enforce=False，允许处理本机任意文件。
    """

    def __init__(self, allowed_roots: list[Path] | None = None, *, enforce: bool = False):
        self.enforce = enforce
        if allowed_roots is not None:
            self.allowed_roots = [normalize_win_path(p).resolve(strict=False) for p in allowed_roots]
        else:
            self.allowed_roots = load_config().resolved_allowed_roots()

    @classmethod
    def for_mcp(cls) -> PathGuard:
        cfg = load_config()
        enforce_env = os.environ.get("GSDOC_ENFORCE_MCP_ROOTS")
        enforce = cfg.enforce_mcp_roots if enforce_env is None else (enforce_env.lower() not in ("0", "false", "no"))
        return cls(cfg.resolved_allowed_roots(), enforce=enforce)

    @classmethod
    def unrestricted(cls) -> PathGuard:
        return cls([], enforce=False)

    def check_path(self, path: str | Path, *, label: str = "路径") -> Path:
        p = normalize_win_path(path).resolve(strict=False)
        if not self.enforce:
            return p
        if not self.allowed_roots:
            raise SecurityError(
                "MCP 安全保护已开启，但尚未配置白名单目录（GSDOC_ALLOWED_ROOTS 或 ~/.gsdoc/config.json）。"
                "请先设置允许 AI 访问的工作目录（如 AI-Office-Workspace）。"
            )
        for root in self.allowed_roots:
            if _is_within(p, root):
                return p
        roots_text = "; ".join(str(r) for r in self.allowed_roots)
        raise SecurityError(
            f"拒绝访问超出白名单范围的{label}: {p}。当前允许目录: {roots_text}",
            details={"path": str(p), "allowed_roots": [str(r) for r in self.allowed_roots]},
        )

    def check_paths(self, paths: Iterable[str | Path], *, label: str = "输入文件") -> list[Path]:
        return [self.check_path(p, label=label) for p in paths]


def resolve_output_path(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    suffix: str = "_out",
    ext: str | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> Path:
    """生成安全的非破坏性输出路径。

    - 若未显式指定 output_path，则基于 input_path 自动生成新文件名，若冲突自动追加 _2/_3，永不覆盖原件。
    - 若显式指定了 output_path 且文件已存在：仅当 force=True 时允许覆盖，否则抛出 OutputExistsError。
    - 若输出路径与输入文件指向同一文件：无论是否传入 force，始终拒绝并返回 SAME_INPUT_OUTPUT。
    """
    src = normalize_win_path(input_path)
    target_ext = ext if ext is not None else src.suffix
    if target_ext and not target_ext.startswith("."):
        target_ext = "." + target_ext

    if output_path is None or str(output_path).strip() == "":
        base = src.parent / f"{src.stem}{suffix}{target_ext}"
        if guard is not None:
            guard.check_path(base, label="输出路径")
        candidate = base
        idx = 2
        while (
            candidate.exists()
            or candidate.is_symlink()
            or is_same_path(candidate, src)
        ):
            candidate = src.parent / f"{src.stem}{suffix}_{idx}{target_ext}"
            idx += 1
        out = candidate
        if guard is not None:
            out = guard.check_path(out, label="输出路径")
    else:
        out = normalize_win_path(output_path)
        if guard is not None:
            out = guard.check_path(out, label="输出路径")
        if out.exists() and out.is_dir():
            out = out / f"{src.stem}{suffix}{target_ext}"
            if guard is not None:
                out = guard.check_path(out, label="输出路径")
        if is_same_path(out, src):
            raise GsdocError(
                f"输出路径与输入文件相同，为防止破坏原文件已拒绝写入: {out}",
                code="SAME_INPUT_OUTPUT",
                details={"input": str(src), "output": str(out)},
            )
        if (out.exists() or out.is_symlink()) and not force:
            raise OutputExistsError(
                f"输出文件已存在，为防止误覆盖已拒绝写入: {out}（如需覆盖请显式传 --force / force=True）",
                details={"output": str(out)},
            )

    out.parent.mkdir(parents=True, exist_ok=True)
    return out


def resolve_output_dir(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    *,
    suffix: str = "_output",
    guard: PathGuard | None = None,
) -> Path:
    src = normalize_win_path(input_path)
    if output_dir is None or str(output_dir).strip() == "":
        out_dir = src.parent / f"{src.stem}{suffix}"
    else:
        out_dir = normalize_win_path(output_dir)
    if guard is not None:
        out_dir = guard.check_path(out_dir, label="输出目录")
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def write_audit_log(
    *,
    source: str,
    action: str,
    inputs: list[str],
    outputs: list[str],
    ok: bool,
    error: str | None = None,
    details: dict[str, Any] | None = None,
) -> None:
    """追加一条 JSONL 审计记录到本地 audit.jsonl。"""
    record = {
        "ts": datetime.now(UTC).isoformat(),
        "source": source,
        "action": action,
        "ok": ok,
        "inputs": inputs,
        "outputs": outputs,
        "error": error,
        "details": details or {},
    }
    try:
        log_path = get_audit_log_path()
        with log_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(record, ensure_ascii=False, default=str) + "\n")
    except (OSError, TypeError, ValueError):
        # 审计写入失败不应阻断核心工具执行
        pass
