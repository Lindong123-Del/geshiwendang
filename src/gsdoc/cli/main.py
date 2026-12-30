"""gsdoc 统一命令行入口（基于 Click，支持全局/局部 --json 与审计日志）。"""

from __future__ import annotations

import json
import platform
import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import click

from gsdoc import __version__
from gsdoc.config import detect_engines, load_config, normalize_win_path, save_config
from gsdoc.core import (
    csv_to_xlsx,
    docx_fill_template,
    docx_inspect,
    docx_normalize_style,
    docx_to_markdown,
    markdown_to_docx,
    office_convert,
    pdf_compress,
    pdf_convert,
    pdf_extract_pages,
    pdf_inspect,
    pdf_merge,
    pdf_protect,
    pdf_rotate,
    pdf_split,
    pdf_to_images,
    pptx_fill_template,
    pptx_from_outline,
    pptx_inspect,
    remove_watermark,
    xlsx_inspect,
    xlsx_merge,
    xlsx_to_csv,
    xlsx_update_cells,
)
from gsdoc.security import write_audit_log
from gsdoc.types import ActionResult, GsdocError, error_result

SUPPORTED_COMMANDS: list[str] = [
    "status",
    "capabilities",
    "config show",
    "config set-workspace",
    "config add-root",
    "config set-vlm",
    "pdf inspect",
    "pdf compress",
    "pdf merge",
    "pdf split",
    "pdf extract",
    "pdf rotate",
    "pdf protect",
    "pdf to-images",
    "pdf convert",
    "watermark",
    "docx inspect",
    "docx fill",
    "docx normalize",
    "docx to-md",
    "docx from-md",
    "xlsx inspect",
    "xlsx update",
    "xlsx merge",
    "xlsx to-csv",
    "xlsx from-csv",
    "pptx inspect",
    "pptx fill",
    "pptx from-outline",
    "convert",
    "gui",
    "mcp",
]


@dataclass
class _CliState:
    json_output: bool = False


def _set_json_flag(ctx: click.Context, _param: click.Parameter, value: bool) -> bool:
    state = ctx.ensure_object(_CliState)
    if value:
        state.json_output = True
    return value


def _is_json(ctx: click.Context) -> bool:
    state = ctx.ensure_object(_CliState)
    return bool(state.json_output)


def _json_option(func: Callable[..., Any]) -> Callable[..., Any]:
    """允许在根命令、子命令组或任意叶子命令上使用 --json。"""
    return click.option(
        "--json",
        "json_output",
        is_flag=True,
        default=False,
        expose_value=False,
        callback=_set_json_flag,
        help="以结构化 JSON 格式输出结果",
    )(func)


def _read_text_file_auto(path: Path) -> str:
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig")
    for enc in ("utf-8", "gb18030", "big5"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _load_json_or_file(raw: str, *, label: str) -> Any:
    """解析 JSON 字符串或 JSON 文件路径（支持 @file.json 与直接文件路径）。"""
    text = (raw or "").strip()
    if not text:
        raise GsdocError(f"{label} 不能为空", code="INVALID_JSON")

    if text.startswith("@"):
        file_path = normalize_win_path(text[1:]).resolve(strict=False)
        if not file_path.exists() or not file_path.is_file():
            raise GsdocError(f"{label} 指定的 JSON 文件不存在: {file_path}", code="INPUT_NOT_FOUND")
        content = _read_text_file_auto(file_path)
    else:
        content = text
        if text[:1] not in ("{", "[") and "\n" not in text and "\r" not in text:
            maybe_path = normalize_win_path(text)
            try:
                if maybe_path.exists() and maybe_path.is_file():
                    content = _read_text_file_auto(maybe_path)
            except OSError:
                pass

    try:
        return json.loads(content)
    except json.JSONDecodeError as exc:
        raise GsdocError(f"{label} JSON 解析失败: {exc}", code="INVALID_JSON") from exc


def _load_json_dict(raw: str, *, label: str) -> dict[str, Any]:
    parsed = _load_json_or_file(raw, label=label)
    if not isinstance(parsed, dict):
        raise GsdocError(f"{label} 必须为 JSON 对象（键值映射）", code="INVALID_JSON")
    return parsed


def _load_xlsx_updates(raw: str) -> tuple[list[dict[str, Any]], list[dict[str, Any]] | None]:
    parsed = _load_json_or_file(raw, label="updates")
    if isinstance(parsed, list):
        return parsed, None
    if isinstance(parsed, dict):
        if "updates" in parsed or "append_rows" in parsed:
            updates_part = parsed.get("updates") or []
            append_part = parsed.get("append_rows")
            if not isinstance(updates_part, list):
                raise GsdocError("updates 字段必须为列表", code="INVALID_JSON")
            if append_part is not None and not isinstance(append_part, list):
                raise GsdocError("append_rows 字段必须为列表", code="INVALID_JSON")
            return updates_part, append_part
        if "cell" in parsed or "rows" in parsed:
            return [parsed], None
    raise GsdocError(
        "updates 必须为 JSON 列表（如 [{\"cell\":\"A1\",\"value\":100}]）或包含 updates/append_rows 的对象",
        code="INVALID_JSON",
    )


def _parse_keywords(raw_items: tuple[str, ...]) -> list[str] | None:
    if not raw_items:
        return None
    keywords: list[str] = []
    for item in raw_items:
        for part in item.replace("，", ",").split(","):
            kw = part.strip()
            if kw:
                keywords.append(kw)
    return keywords or None


def _path_in_list(target: Path, existing: list[str]) -> bool:
    is_win = platform.system() == "Windows"
    t_key = str(target.resolve(strict=False))
    if is_win:
        t_key = t_key.lower()
    for item in existing:
        p_key = str(normalize_win_path(item).resolve(strict=False))
        if is_win:
            p_key = p_key.lower()
        if p_key == t_key:
            return True
    return False


def _format_default_text(result: ActionResult) -> str:
    lines: list[str] = []
    if result.summary:
        lines.append(result.summary)
    if result.outputs:
        if len(result.outputs) == 1:
            lines.append(f"输出文件: {result.outputs[0]}")
        else:
            lines.append(f"输出文件 ({len(result.outputs)} 个):")
            for path_str in result.outputs[:10]:
                lines.append(f"  - {path_str}")
            if len(result.outputs) > 10:
                lines.append(f"  ... 共 {len(result.outputs)} 个文件")
    for warn in result.warnings:
        lines.append(f"提示: {warn}")
    return "\n".join(lines)


def _format_status_text(result: ActionResult) -> str:
    details = result.details
    cfg = details.get("config") or {}
    engines = details.get("engines") or {}
    commands = details.get("commands") or []

    lines = [
        f"格式文档 gsdoc v{details.get('version', __version__)}",
        f"配置文件: {cfg.get('config_path', '')}",
        f"默认工作区: {cfg.get('default_workspace') or '(未设置)'}",
        f"允许目录 ({len(cfg.get('allowed_roots') or [])} 个): "
        + (", ".join(cfg.get("allowed_roots") or []) or "(未配置)"),
        "",
        "引擎状态:",
    ]
    for name, info in engines.items():
        tag = "可用" if info.get("available") else "未安装"
        role = info.get("role", "")
        extra = ""
        if not info.get("available") and info.get("install_hint"):
            extra = f" | 安装: {info['install_hint']}"
        elif info.get("path"):
            extra = f" | 路径: {info['path']}"
        elif name == "vlm_byok" and info.get("available"):
            extra = f" | 模型: {info.get('model', '')}"
        lines.append(f"  - {name}: [{tag}] {role}{extra}")

    lines.append("")
    lines.append(f"支持命令 ({len(commands)} 个): " + ", ".join(commands))
    return "\n".join(lines)


def _format_config_text(result: ActionResult) -> str:
    cfg = result.details
    vlm = cfg.get("vlm") or {}
    lines = [
        result.summary,
        f"配置文件: {cfg.get('config_path', '')}",
        f"审计日志: {cfg.get('audit_log_path', '')}",
        f"默认工作区: {cfg.get('default_workspace') or '(未设置)'}",
        "允许目录:",
    ]
    roots = cfg.get("allowed_roots") or []
    if roots:
        for r in roots:
            lines.append(f"  - {r}")
    else:
        lines.append("  (未配置)")
    lines.append(f"MCP 路径白名单保护: {'开启' if cfg.get('enforce_mcp_roots', True) else '关闭'}")
    vlm_state = "已配置" if vlm.get("configured") else "未配置"
    lines.append(
        f"视觉大模型 (VLM): {vlm_state}"
        + (f" | base_url={vlm.get('base_url')} | model={vlm.get('model')}" if vlm.get("configured") else "")
    )
    return "\n".join(lines)


def _format_watermark_text(result: ActionResult) -> str:
    base = _format_default_text(result)
    details = result.details or {}
    if details.get("dry_run"):
        candidates = details.get("candidates") or []
        extra_lines = [base]
        if candidates:
            extra_lines.append("候选水印摘要（前 10 条）:")
            for idx, item in enumerate(candidates[:10], start=1):
                kind = item.get("kind", "")
                page = item.get("page") or item.get("member") or item.get("pages") or ""
                text = item.get("text") or item.get("watermark_text") or ""
                reasons = ",".join(item.get("reasons") or [])
                extra_lines.append(f"  {idx}. [{kind}] {page} {text} ({reasons})".strip())
            if len(candidates) > 10:
                extra_lines.append(f"  ... 共 {len(candidates)} 处候选")
            extra_lines.append("提示: 当前为安全预检模式（--dry-run），确认无误后请添加 --apply 执行实际清理。")
        return "\n".join(extra_lines)
    return base


def _format_pdf_inspect_text(result: ActionResult) -> str:
    lines = [_format_default_text(result)]
    details = result.details or {}
    lines.append(
        f"页数: {details.get('page_count', 0)} | 大小: {details.get('size_bytes', 0)} 字节"
        f" | 加密: {'是' if details.get('is_encrypted') else '否'}"
        f" | 疑似扫描件: {'是' if details.get('likely_scanned') else '否'}"
    )
    if not details.get("needs_password"):
        lines.append(
            f"文本字符: {details.get('total_text_chars', 0)} | 图片对象: {details.get('total_images', 0)}"
            f" | 扫描页数: {details.get('scanned_pages', 0)}"
        )
    meta = details.get("metadata") or {}
    meta_parts = [f"{k}={v}" for k, v in (("title", meta.get("title")), ("author", meta.get("author"))) if v]
    if meta_parts:
        lines.append("元数据: " + " | ".join(meta_parts))
    return "\n".join(lines)


def _format_docx_inspect_text(result: ActionResult) -> str:
    lines = [_format_default_text(result)]
    details = result.details or {}
    lines.append(
        f"段落: {details.get('paragraph_count', 0)}（非空 {details.get('non_empty_paragraph_count', 0)}）"
        f" | 字数: {details.get('total_chars', 0)}"
        f" | 标题: {details.get('heading_count', 0)}"
        f" | 表格: {details.get('table_count', 0)}"
    )
    placeholders = details.get("placeholders") or []
    if placeholders:
        lines.append(f"模板占位符 ({len(placeholders)} 个): " + ", ".join(f"{{{{{p}}}}}" for p in placeholders[:20]))
        if len(placeholders) > 20:
            lines.append(f"  ... 共 {len(placeholders)} 个占位符")
    headings = details.get("headings") or []
    if headings:
        lines.append("标题大纲:")
        for item in headings[:15]:
            lvl = item.get("level", 1)
            indent = "  " * max(1, int(lvl) if isinstance(lvl, int) else 1)
            lines.append(f"{indent}- {item.get('text', '')}")
        if len(headings) > 15:
            lines.append(f"  ... 共 {len(headings)} 个标题")
    return "\n".join(lines)


def _format_xlsx_inspect_text(result: ActionResult) -> str:
    lines = [_format_default_text(result)]
    details = result.details or {}
    sheet_names = details.get("sheet_names") or []
    if sheet_names:
        lines.append(f"工作表 ({len(sheet_names)} 个): " + ", ".join(str(s) for s in sheet_names))
    for sheet in (details.get("sheets") or [])[:15]:
        name = sheet.get("name", "")
        dim = sheet.get("dimensions", "")
        rows = sheet.get("non_empty_rows", 0)
        formulas = sheet.get("formula_count", 0)
        headers = sheet.get("headers") or []
        header_preview = ", ".join(str(h) for h in headers[:8] if h is not None)
        extra = f" | 表头: {header_preview}" if header_preview else ""
        lines.append(f"  - {name}: 维度 {dim}, 非空行 {rows}, 公式 {formulas}{extra}")
    return "\n".join(lines)


def _format_pptx_inspect_text(result: ActionResult) -> str:
    lines = [_format_default_text(result)]
    details = result.details or {}
    lines.append(
        f"幻灯片: {details.get('slide_count', 0)} 页"
        f" | 尺寸: {details.get('slide_width_inches', 0)}x{details.get('slide_height_inches', 0)} in"
    )
    placeholders = details.get("placeholders") or []
    if placeholders:
        lines.append(f"模板占位符 ({len(placeholders)} 个): " + ", ".join(f"{{{{{p}}}}}" for p in placeholders[:20]))
    slides = details.get("slides") or []
    if slides:
        lines.append("页面大纲:")
        for s in slides[:20]:
            idx = s.get("index", "")
            title = s.get("title") or "(无标题)"
            lines.append(f"  {idx}. {title}")
        if len(slides) > 20:
            lines.append(f"  ... 共 {len(slides)} 页")
    return "\n".join(lines)


def _emit_result(
    ctx: click.Context,
    result: ActionResult,
    *,
    text_formatter: Callable[[ActionResult], str] | None = None,
) -> None:
    if _is_json(ctx):
        click.echo(result.to_json(indent=2))
    else:
        if result.ok:
            formatter = text_formatter or _format_default_text
            click.echo(formatter(result))
        else:
            code_part = f" [{result.error_code}]" if result.error_code else ""
            msg = result.error or result.summary or "操作失败"
            click.echo(f"错误{code_part}: {msg}", err=True)
    ctx.exit(0 if result.ok else 1)


def _run_action(
    ctx: click.Context,
    action_name: str,
    fn: Callable[[], ActionResult],
    *,
    inputs: list[str] | None = None,
    audit: bool = False,
    text_formatter: Callable[[ActionResult], str] | None = None,
) -> None:
    try:
        result = fn()
    except Exception as exc:
        result = error_result(action_name, exc, inputs=inputs)

    if audit:
        write_audit_log(
            source="cli",
            action=result.action,
            inputs=result.inputs,
            outputs=result.outputs,
            ok=result.ok,
            error=result.error,
            details=result.details,
        )

    _emit_result(ctx, result, text_formatter=text_formatter)


# ---------------------------------------------------------------------------
# 根命令组
# ---------------------------------------------------------------------------


@click.group(
    name="gsdoc",
    context_settings={"help_option_names": ["-h", "--help"]},
    help="格式文档 (gsdoc) — 独立零广告的本地 PDF 与 AI Office 工具箱。",
)
@click.version_option(version=__version__, prog_name="gsdoc")
@_json_option
@click.pass_context
def cli(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


# ---------------------------------------------------------------------------
# status / capabilities
# ---------------------------------------------------------------------------


def _build_status_result(action_name: str) -> ActionResult:
    cfg = load_config()
    engines = detect_engines()
    avail_count = sum(1 for item in engines.values() if item.get("available"))
    return ActionResult(
        ok=True,
        action=action_name,
        summary=f"gsdoc v{__version__} 就绪：已发现 {avail_count}/{len(engines)} 个可用引擎",
        details={
            "version": __version__,
            "config": cfg.to_safe_dict(),
            "engines": engines,
            "commands": SUPPORTED_COMMANDS,
        },
    )


@cli.command(name="status", help="查看 gsdoc 版本、配置、可用引擎与支持命令")
@_json_option
@click.pass_context
def cmd_status(ctx: click.Context) -> None:
    _run_action(
        ctx,
        "status",
        lambda: _build_status_result("status"),
        text_formatter=_format_status_text,
    )


@cli.command(name="capabilities", help="查看 gsdoc 支持的全部能力与引擎状态（status 别名）")
@_json_option
@click.pass_context
def cmd_capabilities(ctx: click.Context) -> None:
    _run_action(
        ctx,
        "capabilities",
        lambda: _build_status_result("capabilities"),
        text_formatter=_format_status_text,
    )


# ---------------------------------------------------------------------------
# config 命令组
# ---------------------------------------------------------------------------


@cli.group(name="config", help="查看或修改本地配置（工作区、允许目录、VLM 模型）")
@_json_option
@click.pass_context
def config_group(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


@config_group.command(name="show", help="显示当前本地配置（自动脱敏 API Key）")
@_json_option
@click.pass_context
def cmd_config_show(ctx: click.Context) -> None:
    def _do() -> ActionResult:
        cfg = load_config()
        return ActionResult(
            ok=True,
            action="config_show",
            summary="已读取 gsdoc 本地配置",
            details=cfg.to_safe_dict(),
        )

    _run_action(ctx, "config_show", _do, text_formatter=_format_config_text)


@config_group.command(name="set-workspace", help="设置默认工作区目录并自动加入允许目录列表")
@click.argument("path")
@_json_option
@click.pass_context
def cmd_config_set_workspace(ctx: click.Context, path: str) -> None:
    def _do() -> ActionResult:
        resolved = normalize_win_path(path).resolve(strict=False)
        cfg = load_config()
        cfg.default_workspace = str(resolved)
        if not _path_in_list(resolved, cfg.allowed_roots):
            cfg.allowed_roots.append(str(resolved))
        cfg_path = save_config(cfg)
        warnings: list[str] = []
        if not resolved.exists():
            warnings.append(f"目录当前尚不存在，请确认路径是否正确: {resolved}")
        return ActionResult(
            ok=True,
            action="config_set_workspace",
            outputs=[str(cfg_path)],
            summary=f"已设置默认工作区: {resolved}",
            details=cfg.to_safe_dict(),
            warnings=warnings,
        )

    _run_action(ctx, "config_set_workspace", _do, audit=True, text_formatter=_format_config_text)


@config_group.command(name="add-root", help="向允许目录白名单中添加一个目录")
@click.argument("path")
@_json_option
@click.pass_context
def cmd_config_add_root(ctx: click.Context, path: str) -> None:
    def _do() -> ActionResult:
        resolved = normalize_win_path(path).resolve(strict=False)
        cfg = load_config()
        already_exists = _path_in_list(resolved, cfg.allowed_roots)
        if not already_exists:
            cfg.allowed_roots.append(str(resolved))
        cfg_path = save_config(cfg)
        warnings: list[str] = []
        if not resolved.exists():
            warnings.append(f"目录当前尚不存在，请确认路径是否正确: {resolved}")
        msg = (
            f"目录已在允许列表中: {resolved}"
            if already_exists
            else f"已添加到允许目录列表: {resolved}"
        )
        return ActionResult(
            ok=True,
            action="config_add_root",
            outputs=[str(cfg_path)],
            summary=msg,
            details=cfg.to_safe_dict(),
            warnings=warnings,
        )

    _run_action(ctx, "config_add_root", _do, audit=True, text_formatter=_format_config_text)


@config_group.command(name="set-vlm", help="配置可选 BYOK 视觉大模型（OpenAI 兼容接口）")
@click.option("--base-url", required=True, help="OpenAI 兼容 API Base URL")
@click.option("--model", required=True, help="视觉模型名称")
@click.option("--api-key", default=None, help="API Key（可选，留空保留当前值）")
@click.option("--timeout", type=int, default=None, help="单页请求超时秒数（可选）")
@_json_option
@click.pass_context
def cmd_config_set_vlm(
    ctx: click.Context,
    base_url: str,
    model: str,
    api_key: str | None,
    timeout: int | None,
) -> None:
    def _do() -> ActionResult:
        norm_url = base_url.strip()
        norm_model = model.strip()
        if not norm_url:
            raise ValueError("base-url 不能为空白字符")
        if not norm_model:
            raise ValueError("model 不能为空白字符")
        cfg = load_config()
        cfg.vlm.base_url = norm_url
        cfg.vlm.model = norm_model
        if api_key is not None:
            cfg.vlm.api_key = api_key.strip()
        if timeout is not None:
            if timeout <= 0:
                raise ValueError("timeout 必须为正整数")
            cfg.vlm.timeout_seconds = timeout
        cfg_path = save_config(cfg)
        return ActionResult(
            ok=True,
            action="config_set_vlm",
            outputs=[str(cfg_path)],
            summary=f"已保存 VLM 配置: model={cfg.vlm.model}, base_url={cfg.vlm.base_url}",
            details=cfg.to_safe_dict(),
        )

    _run_action(ctx, "config_set_vlm", _do, audit=True, text_formatter=_format_config_text)


# ---------------------------------------------------------------------------
# pdf 命令组
# ---------------------------------------------------------------------------


@cli.group(name="pdf", help="PDF 检视、压缩、合并、拆分、提取、旋转、加解密、转图与格式转换")
@_json_option
@click.pass_context
def pdf_group(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


@pdf_group.command(name="inspect", help="检视 PDF 页数、大小、加密状态、元数据与扫描件判断")
@click.argument("input_path")
@_json_option
@click.pass_context
def cmd_pdf_inspect(ctx: click.Context, input_path: str) -> None:
    _run_action(
        ctx,
        "pdf_inspect",
        lambda: pdf_inspect(input_path),
        inputs=[input_path],
        text_formatter=_format_pdf_inspect_text,
    )


@pdf_group.command(name="compress", help="多档位 PDF 压缩（lossless / balanced / extreme）")
@click.argument("input_path")
@click.option("-o", "--output", default=None, help="输出 PDF 路径（默认自动生成新文件名）")
@click.option(
    "--level",
    type=click.Choice(["lossless", "balanced", "extreme"], case_sensitive=False),
    default="balanced",
    show_default=True,
    help="压缩档位",
)
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_compress(
    ctx: click.Context,
    input_path: str,
    output: str | None,
    level: str,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "pdf_compress",
        lambda: pdf_compress(input_path, output_path=output, level=level.lower(), force=force),
        inputs=[input_path],
        audit=True,
    )


@pdf_group.command(name="merge", help="按顺序合并多个 PDF 文件")
@click.argument("inputs", nargs=-1, required=True)
@click.option("-o", "--output", default=None, help="输出合并后的 PDF 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_merge(
    ctx: click.Context,
    inputs: tuple[str, ...],
    output: str | None,
    force: bool,
) -> None:
    input_list = list(inputs)
    _run_action(
        ctx,
        "pdf_merge",
        lambda: pdf_merge(input_list, output_path=output, force=force),
        inputs=input_list,
        audit=True,
    )


@pdf_group.command(name="split", help="按页码段或固定页数拆分 PDF")
@click.argument("input_path")
@click.option("-o", "--output", "--output-dir", "output_dir", default=None, help="输出目录")
@click.option("--ranges", default=None, help="分号分隔的页码段（如 '1-2;3-5'）")
@click.option("--chunk-size", type=int, default=None, help="按固定页数均分（如 5）")
@_json_option
@click.pass_context
def cmd_pdf_split(
    ctx: click.Context,
    input_path: str,
    output_dir: str | None,
    ranges: str | None,
    chunk_size: int | None,
) -> None:
    _run_action(
        ctx,
        "pdf_split",
        lambda: pdf_split(
            input_path,
            output_dir=output_dir,
            ranges=ranges,
            chunk_size=chunk_size,
        ),
        inputs=[input_path],
        audit=True,
    )


@pdf_group.command(name="extract", help="按页码范围提取 PDF 指定页面")
@click.argument("input_path")
@click.option("--pages", required=True, help="页码范围（如 '1-3,5,7-9'）")
@click.option("-o", "--output", default=None, help="输出 PDF 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_extract(
    ctx: click.Context,
    input_path: str,
    pages: str,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "pdf_extract_pages",
        lambda: pdf_extract_pages(input_path, pages=pages, output_path=output, force=force),
        inputs=[input_path],
        audit=True,
    )


@pdf_group.command(name="rotate", help="旋转 PDF 全部或指定页面（角度须为 90 的倍数）")
@click.argument("input_path")
@click.option("--angle", type=int, required=True, help="旋转角度（如 90 / 180 / 270）")
@click.option("--pages", default=None, help="指定页码范围（省略则旋转全部页面）")
@click.option("-o", "--output", default=None, help="输出 PDF 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_rotate(
    ctx: click.Context,
    input_path: str,
    angle: int,
    pages: str | None,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "pdf_rotate",
        lambda: pdf_rotate(
            input_path,
            angle=angle,
            output_path=output,
            pages=pages,
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


@pdf_group.command(name="protect", help="对 PDF 执行 AES-256 加密或密码解密")
@click.argument("input_path")
@click.option(
    "--mode",
    type=click.Choice(["encrypt", "decrypt"], case_sensitive=False),
    default="encrypt",
    show_default=True,
    help="操作模式：encrypt（加密）或 decrypt（解密）",
)
@click.option("--password", default="", help="加密时的打开密码，或解密时的密码")
@click.option("--owner-password", default=None, help="加密时的权限密码（可选，默认同 --password）")
@click.option("--decrypt-password", default="", help="源文件已有密码时用于先解密的密码（可选）")
@click.option("-o", "--output", default=None, help="输出 PDF 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_protect(
    ctx: click.Context,
    input_path: str,
    mode: str,
    password: str,
    owner_password: str | None,
    decrypt_password: str,
    output: str | None,
    force: bool,
) -> None:
    norm_mode = mode.lower()

    def _do() -> ActionResult:
        if norm_mode == "decrypt":
            return pdf_protect(
                input_path,
                output_path=output,
                mode="decrypt",
                decrypt_password=decrypt_password or password,
                force=force,
            )
        return pdf_protect(
            input_path,
            output_path=output,
            mode="encrypt",
            user_password=password,
            owner_password=owner_password,
            decrypt_password=decrypt_password,
            force=force,
        )

    _run_action(ctx, "pdf_protect", _do, inputs=[input_path], audit=True)


@pdf_group.command(name="to-images", help="将 PDF 页面渲染为 PNG / JPG 图片")
@click.argument("input_path")
@click.option("-o", "--output", "--output-dir", "output_dir", default=None, help="输出图片目录")
@click.option("--dpi", type=int, default=150, show_default=True, help="渲染分辨率 (36-600)")
@click.option(
    "--fmt",
    type=click.Choice(["png", "jpg", "jpeg", "webp"], case_sensitive=False),
    default="png",
    show_default=True,
    help="输出图片格式",
)
@click.option("--pages", default=None, help="指定页码范围（省略则导出全部页面）")
@_json_option
@click.pass_context
def cmd_pdf_to_images(
    ctx: click.Context,
    input_path: str,
    output_dir: str | None,
    dpi: int,
    fmt: str,
    pages: str | None,
) -> None:
    _run_action(
        ctx,
        "pdf_to_images",
        lambda: pdf_to_images(
            input_path,
            output_dir=output_dir,
            dpi=dpi,
            fmt=fmt.lower(),
            pages=pages,
        ),
        inputs=[input_path],
        audit=True,
    )


@pdf_group.command(name="convert", help="将 PDF 转换为 Markdown / Word / Excel / TXT")
@click.argument("input_path")
@click.option(
    "--to",
    required=True,
    type=click.Choice(["md", "markdown", "docx", "xlsx", "txt"], case_sensitive=False),
    help="目标格式",
)
@click.option(
    "--mode",
    type=click.Choice(["auto", "fast", "ocr", "mineru", "vlm"], case_sensitive=False),
    default="auto",
    show_default=True,
    help="解析模式",
)
@click.option("--pages", default=None, help="指定页码范围（如 '1-5'）")
@click.option("-o", "--output", default=None, help="输出文件路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pdf_convert(
    ctx: click.Context,
    input_path: str,
    to: str,
    mode: str,
    pages: str | None,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "pdf_convert",
        lambda: pdf_convert(
            input_path,
            to=to.lower(),
            output_path=output,
            mode=mode.lower(),
            pages=pages,
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


# ---------------------------------------------------------------------------
# watermark 命令
# ---------------------------------------------------------------------------


@cli.command(name="watermark", help="检测并安全清理 PDF / DOCX 水印（默认仅预检，传 --apply 才写出）")
@click.argument("input_path")
@click.option("-o", "--output", default=None, help="输出文件路径（仅在 --apply 时生效）")
@click.option(
    "--keywords",
    multiple=True,
    help="水印关键词，支持逗号分隔（如 k1,k2）或重复传参",
)
@click.option(
    "--dry-run/--apply",
    "dry_run",
    default=True,
    show_default=True,
    help="默认 --dry-run 仅检测不修改文件；传入 --apply 才实际移除并写出新文件",
)
@click.option(
    "--min-page-ratio",
    type=float,
    default=0.5,
    show_default=True,
    help="PDF 跨页重复水印识别阈值 (0, 1]",
)
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_watermark(
    ctx: click.Context,
    input_path: str,
    output: str | None,
    keywords: tuple[str, ...],
    dry_run: bool,
    min_page_ratio: float,
    force: bool,
) -> None:
    kw_list = _parse_keywords(keywords)
    _run_action(
        ctx,
        "remove_watermark",
        lambda: remove_watermark(
            input_path,
            output_path=output,
            dry_run=dry_run,
            keywords=kw_list,
            min_page_ratio=min_page_ratio,
            force=force,
        ),
        inputs=[input_path],
        audit=not dry_run,
        text_formatter=_format_watermark_text,
    )


# ---------------------------------------------------------------------------
# docx 命令组
# ---------------------------------------------------------------------------


@cli.group(name="docx", help="Word (.docx) 检视、模板套版、中文排版规范化与 Markdown 互转")
@_json_option
@click.pass_context
def docx_group(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


@docx_group.command(name="inspect", help="检视 Word 文档标题大纲、表格、字体与 {{变量}} 占位符")
@click.argument("input_path")
@click.option("--max-paragraphs", type=int, default=80, show_default=True, help="预览的最大段落数")
@_json_option
@click.pass_context
def cmd_docx_inspect(ctx: click.Context, input_path: str, max_paragraphs: int) -> None:
    _run_action(
        ctx,
        "docx_inspect",
        lambda: docx_inspect(input_path, max_paragraphs=max_paragraphs),
        inputs=[input_path],
        text_formatter=_format_docx_inspect_text,
    )


@docx_group.command(name="fill", help="按 JSON 数据套版填充 Word 模板中的 {{key}} 占位符")
@click.argument("input_path")
@click.option("--data", required=True, help="JSON 对象字符串或 JSON 文件路径（支持 @file.json）")
@click.option("-o", "--output", default=None, help="输出 DOCX 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_docx_fill(
    ctx: click.Context,
    input_path: str,
    data: str,
    output: str | None,
    force: bool,
) -> None:
    def _do() -> ActionResult:
        replacements = _load_json_dict(data, label="data")
        return docx_fill_template(
            input_path,
            replacements=replacements,
            output_path=output,
            force=force,
        )

    _run_action(ctx, "docx_fill_template", _do, inputs=[input_path], audit=True)


@docx_group.command(name="normalize", help="按中文排版预设一键规范化 Word 字体、行距、缩进与表格")
@click.argument("input_path")
@click.option(
    "--preset",
    type=click.Choice(["standard_cn", "official_cn", "academic_cn"], case_sensitive=False),
    default="standard_cn",
    show_default=True,
    help="中文排版预设",
)
@click.option("-o", "--output", default=None, help="输出 DOCX 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_docx_normalize(
    ctx: click.Context,
    input_path: str,
    preset: str,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "docx_normalize_style",
        lambda: docx_normalize_style(
            input_path,
            output_path=output,
            preset=preset.lower(),
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


@docx_group.command(name="to-md", help="将 Word (.docx) 转换为结构化 Markdown")
@click.argument("input_path")
@click.option("-o", "--output", default=None, help="输出 Markdown 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_docx_to_md(
    ctx: click.Context,
    input_path: str,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "docx_to_markdown",
        lambda: docx_to_markdown(input_path, output_path=output, force=force),
        inputs=[input_path],
        audit=True,
    )


@docx_group.command(name="from-md", help="将 Markdown 转换为规范化中文排版的 Word (.docx)")
@click.argument("input_path")
@click.option(
    "--preset",
    type=click.Choice(["standard_cn", "official_cn", "academic_cn"], case_sensitive=False),
    default="standard_cn",
    show_default=True,
    help="中文排版预设",
)
@click.option("-o", "--output", default=None, help="输出 DOCX 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_docx_from_md(
    ctx: click.Context,
    input_path: str,
    preset: str,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "markdown_to_docx",
        lambda: markdown_to_docx(
            input_path,
            output_path=output,
            preset=preset.lower(),
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


# ---------------------------------------------------------------------------
# xlsx 命令组
# ---------------------------------------------------------------------------


@cli.group(name="xlsx", help="Excel (.xlsx) 与 CSV 检视、无损改数、多表合并与互转")
@_json_option
@click.pass_context
def xlsx_group(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


@xlsx_group.command(name="inspect", help="检视 Excel 工作表名称、维度、前 N 行预览与公式统计")
@click.argument("input_path")
@click.option("--sheet", default=None, help="仅检视指定工作表名称（省略则检视全部）")
@click.option("--max-rows", type=int, default=30, show_default=True, help="每个工作表最大预览行数")
@_json_option
@click.pass_context
def cmd_xlsx_inspect(
    ctx: click.Context,
    input_path: str,
    sheet: str | None,
    max_rows: int,
) -> None:
    _run_action(
        ctx,
        "xlsx_inspect",
        lambda: xlsx_inspect(input_path, sheet=sheet, max_rows=max_rows),
        inputs=[input_path],
        text_formatter=_format_xlsx_inspect_text,
    )


@xlsx_group.command(name="update", help="无损修改 Excel 单元格或追加行（完整保留公式与样式）")
@click.argument("input_path")
@click.option("--updates", required=True, help="JSON 列表/对象字符串或 JSON 文件路径")
@click.option("-o", "--output", default=None, help="输出 XLSX 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_xlsx_update(
    ctx: click.Context,
    input_path: str,
    updates: str,
    output: str | None,
    force: bool,
) -> None:
    def _do() -> ActionResult:
        updates_list, append_rows = _load_xlsx_updates(updates)
        return xlsx_update_cells(
            input_path,
            updates=updates_list,
            output_path=output,
            append_rows=append_rows,
            force=force,
        )

    _run_action(ctx, "xlsx_update_cells", _do, inputs=[input_path], audit=True)


@xlsx_group.command(name="merge", help="合并多个 Excel 文件（纵向追加或分工作表汇总）")
@click.argument("inputs", nargs=-1, required=True)
@click.option("-o", "--output", default=None, help="输出合并后的 XLSX 路径")
@click.option(
    "--mode",
    type=click.Choice(["append_rows", "separate_sheets"], case_sensitive=False),
    default="append_rows",
    show_default=True,
    help="合并模式",
)
@click.option("--sheet", "sheet_name", default=None, help="指定源工作表名称（可选）")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_xlsx_merge(
    ctx: click.Context,
    inputs: tuple[str, ...],
    output: str | None,
    mode: str,
    sheet_name: str | None,
    force: bool,
) -> None:
    input_list = list(inputs)
    _run_action(
        ctx,
        "xlsx_merge",
        lambda: xlsx_merge(
            input_list,
            output_path=output,
            mode=mode.lower(),
            sheet_name=sheet_name,
            force=force,
        ),
        inputs=input_list,
        audit=True,
    )


@xlsx_group.command(name="to-csv", help="将 Excel 工作表导出为 UTF-8-SIG CSV 文件")
@click.argument("input_path")
@click.option("-o", "--output", "--output-dir", "output_dir", default=None, help="输出 CSV 目录")
@click.option("--sheet", default=None, help="仅导出指定工作表（省略则导出全部工作表）")
@_json_option
@click.pass_context
def cmd_xlsx_to_csv(
    ctx: click.Context,
    input_path: str,
    output_dir: str | None,
    sheet: str | None,
) -> None:
    _run_action(
        ctx,
        "xlsx_to_csv",
        lambda: xlsx_to_csv(input_path, output_dir=output_dir, sheet=sheet),
        inputs=[input_path],
        audit=True,
    )


@xlsx_group.command(name="from-csv", help="将 CSV（自动识别中文编码）转换为格式化 Excel (.xlsx)")
@click.argument("input_path")
@click.option("-o", "--output", default=None, help="输出 XLSX 路径")
@click.option("--sheet-name", default="Sheet1", show_default=True, help="目标工作表名称")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_xlsx_from_csv(
    ctx: click.Context,
    input_path: str,
    output: str | None,
    sheet_name: str,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "csv_to_xlsx",
        lambda: csv_to_xlsx(
            input_path,
            output_path=output,
            sheet_name=sheet_name,
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


# ---------------------------------------------------------------------------
# pptx 命令组
# ---------------------------------------------------------------------------


@cli.group(name="pptx", help="PowerPoint (.pptx) 检视、模板套版填充与大纲自动生成")
@_json_option
@click.pass_context
def pptx_group(ctx: click.Context) -> None:
    ctx.ensure_object(_CliState)


@pptx_group.command(name="inspect", help="检视 PPT 每页标题、正文、表格、备注与 {{变量}} 占位符")
@click.argument("input_path")
@_json_option
@click.pass_context
def cmd_pptx_inspect(ctx: click.Context, input_path: str) -> None:
    _run_action(
        ctx,
        "pptx_inspect",
        lambda: pptx_inspect(input_path),
        inputs=[input_path],
        text_formatter=_format_pptx_inspect_text,
    )


@pptx_group.command(name="fill", help="按 JSON 数据套版填充 PPT 模板中的 {{key}} 占位符")
@click.argument("input_path")
@click.option("--data", required=True, help="JSON 对象字符串或 JSON 文件路径（支持 @file.json）")
@click.option("-o", "--output", default=None, help="输出 PPTX 路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pptx_fill(
    ctx: click.Context,
    input_path: str,
    data: str,
    output: str | None,
    force: bool,
) -> None:
    def _do() -> ActionResult:
        replacements = _load_json_dict(data, label="data")
        return pptx_fill_template(
            input_path,
            replacements=replacements,
            output_path=output,
            force=force,
        )

    _run_action(ctx, "pptx_fill_template", _do, inputs=[input_path], audit=True)


@pptx_group.command(name="from-outline", help="从 Markdown / JSON 大纲文件自动生成规范化中文 PPT")
@click.argument("input_path")
@click.option("-o", "--output", default=None, help="输出 PPTX 路径")
@click.option("--template", default=None, help="可选自定义 PPTX 模板路径（继承母版与版式）")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_pptx_from_outline(
    ctx: click.Context,
    input_path: str,
    output: str | None,
    template: str | None,
    force: bool,
) -> None:
    inputs = [input_path] + ([template] if template else [])
    _run_action(
        ctx,
        "pptx_from_outline",
        lambda: pptx_from_outline(
            input_path,
            output_path=output,
            template_path=template,
            force=force,
        ),
        inputs=inputs,
        audit=True,
    )


# ---------------------------------------------------------------------------
# 统一跨格式转换 convert
# ---------------------------------------------------------------------------


@cli.command(name="convert", help="统一跨格式文档转换（PDF / Office / Markdown / CSV / TXT / 图片）")
@click.argument("input_path")
@click.option("--to", required=True, help="目标格式（如 pdf / md / docx / xlsx / pptx / csv / txt / images）")
@click.option(
    "--mode",
    type=click.Choice(["auto", "fast", "ocr", "mineru", "vlm"], case_sensitive=False),
    default="auto",
    show_default=True,
    help="PDF 解析模式（当源文件为 PDF 时生效）",
)
@click.option("-o", "--output", default=None, help="输出文件或输出目录路径")
@click.option("--force", is_flag=True, default=False, help="允许覆盖已存在的输出文件")
@_json_option
@click.pass_context
def cmd_convert(
    ctx: click.Context,
    input_path: str,
    to: str,
    mode: str,
    output: str | None,
    force: bool,
) -> None:
    _run_action(
        ctx,
        "office_convert",
        lambda: office_convert(
            input_path,
            to=to,
            output_path=output,
            mode=mode.lower(),
            force=force,
        ),
        inputs=[input_path],
        audit=True,
    )


# ---------------------------------------------------------------------------
# gui / mcp 启动委托命令
# ---------------------------------------------------------------------------


@cli.command(name="gui", help="启动格式文档 gsdoc 本地桌面应用界面")
@click.option("--host", default="127.0.0.1", show_default=True, help="本地监听地址")
@click.option("--port", type=int, default=None, help="监听端口（默认自动分配）")
@click.option("--browser", is_flag=True, default=False, help="直接在系统浏览器中打开")
@click.option("--no-browser", is_flag=True, default=False, help="仅启动本地 HTTP 服务，不打开窗口或浏览器")
@_json_option
@click.pass_context
def cmd_gui(
    ctx: click.Context,
    host: str,
    port: int | None,
    browser: bool,
    no_browser: bool,
) -> None:
    try:
        from gsdoc.gui.launcher import launch_gui

        launch_gui(host=host, port=port, browser_only=browser, no_browser=no_browser)
    except Exception as exc:
        _emit_result(ctx, error_result("gui", exc))


@cli.command(name="mcp", help="以 STDIO 模式启动低 Token MCP 服务器供 AI 客户端接入")
@_json_option
@click.pass_context
def cmd_mcp(ctx: click.Context) -> None:
    try:
        from gsdoc.mcp.server import run_stdio

        run_stdio()
    except Exception as exc:
        click.echo(f"错误 [{type(exc).__name__}]: {exc}", err=True)
        ctx.exit(1)


def app_entry() -> None:
    """pyproject.toml 中 gsdoc 命令的统一入口。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except (AttributeError, ValueError, OSError):
                pass
    cli(prog_name="gsdoc")


if __name__ == "__main__":
    app_entry()
