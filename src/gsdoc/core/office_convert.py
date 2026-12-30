"""Office 文档转 PDF（基于 LibreOffice 隔离配置）与统一跨格式转换路由器。"""

from __future__ import annotations

import contextlib
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from gsdoc.config import detect_engines
from gsdoc.security import PathGuard, resolve_output_dir, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size

LIBREOFFICE_INSTALL_HINT = "winget install TheDocumentFoundation.LibreOffice"

OFFICE_TO_PDF_EXTENSIONS = {
    ".docx",
    ".doc",
    ".xlsx",
    ".xls",
    ".pptx",
    ".ppt",
    ".odt",
    ".ods",
    ".odp",
    ".rtf",
    ".wps",
    ".et",
    ".dps",
}

TARGET_ALIASES: dict[str, str] = {
    "markdown": "md",
    "text": "txt",
    "word": "docx",
    "excel": "xlsx",
    "ppt": "pptx",
    "image": "images",
    "img": "images",
    "png": "images",
    "jpg": "images",
    "jpeg": "images",
    "webp": "images",
}


def _validate_input_file(input_path: str | Path, guard: PathGuard | None) -> tuple[Path, PathGuard]:
    active_guard = guard or PathGuard.unrestricted()
    src = active_guard.check_path(input_path, label="输入文件")
    if not src.exists() or not src.is_file():
        raise GsdocError(f"输入文件不存在: {src}", code="INPUT_NOT_FOUND")
    return src, active_guard


def _require_libreoffice() -> str:
    engines = detect_engines()
    lo_info = engines.get("libreoffice") or {}
    soffice_path = lo_info.get("path")
    if not lo_info.get("available") or not soffice_path:
        raise EngineMissingError(
            f"未检测到 LibreOffice (soffice)，无法将 Office 文档转换为高保真 PDF。"
            f"请先安装 LibreOffice: {LIBREOFFICE_INSTALL_HINT}",
            details={
                "engine": "libreoffice",
                "install_hint": LIBREOFFICE_INSTALL_HINT,
            },
        )
    return str(soffice_path)


def _terminate_process_tree(proc: subprocess.Popen[str]) -> None:
    """在超时或异常时强制终止 LibreOffice 进程及其子进程树。"""
    if sys.platform == "win32":
        try:
            tk_kwargs: dict[str, Any] = {
                "stdout": subprocess.DEVNULL,
                "stderr": subprocess.DEVNULL,
                "timeout": 10,
                "check": False,
            }
            if hasattr(subprocess, "CREATE_NO_WINDOW"):
                tk_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], **tk_kwargs)
            return
        except Exception:
            pass
    with contextlib.suppress(OSError):
        proc.kill()


def _run_libreoffice_to_pdf(src: Path, target_pdf: Path, *, timeout_seconds: int = 180) -> str:
    """调用 soffice --headless 在隔离 UserInstallation 下将 Office 文件转为 PDF。"""
    soffice_path = _require_libreoffice()

    with tempfile.TemporaryDirectory(prefix="gsdoc_lo_", ignore_cleanup_errors=True) as tmp_root:
        tmp_root_path = Path(tmp_root)
        profile_dir = tmp_root_path / "profile"
        out_tmp_dir = tmp_root_path / "out"
        profile_dir.mkdir(parents=True, exist_ok=True)
        out_tmp_dir.mkdir(parents=True, exist_ok=True)

        # 使用隔离的 UserInstallation URI，避免 Windows 并发调用 soffice 时配置文件死锁
        profile_uri = profile_dir.resolve().as_uri()
        cmd = [
            soffice_path,
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation={profile_uri}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_tmp_dir),
            str(src),
        ]

        popen_kwargs: dict[str, Any] = {
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "text": True,
            "encoding": "utf-8",
            "errors": "replace",
        }
        if sys.platform == "win32" and hasattr(subprocess, "CREATE_NO_WINDOW"):
            popen_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW

        try:
            proc = subprocess.Popen(cmd, **popen_kwargs)
        except OSError as exc:
            raise GsdocError(
                f"无法启动 LibreOffice ({soffice_path}): {exc}",
                code="ENGINE_EXEC_ERROR",
                details={"soffice_path": soffice_path},
            ) from exc

        try:
            stdout, stderr = proc.communicate(timeout=timeout_seconds)
        except subprocess.TimeoutExpired as exc:
            _terminate_process_tree(proc)
            with contextlib.suppress(Exception):
                proc.communicate(timeout=5)
            raise GsdocError(
                f"LibreOffice 转换超时（>{timeout_seconds}s）: {src.name}",
                code="CONVERSION_TIMEOUT",
                details={"timeout_seconds": timeout_seconds, "input": str(src)},
            ) from exc

        expected_pdf = out_tmp_dir / f"{src.stem}.pdf"
        if not expected_pdf.exists():
            candidates = sorted(out_tmp_dir.glob("*.pdf"))
            expected_pdf = candidates[0] if candidates else expected_pdf

        if proc.returncode != 0 or not expected_pdf.exists() or expected_pdf.stat().st_size == 0:
            stderr_msg = (stderr or stdout or "").strip()
            raise GsdocError(
                f"LibreOffice 转 PDF 失败 (exit={proc.returncode}): {stderr_msg or '未生成有效输出 PDF'}",
                code="CONVERSION_FAILED",
                details={
                    "returncode": proc.returncode,
                    "stdout": (stdout or "")[-1000:],
                    "stderr": (stderr or "")[-1000:],
                },
            )

        target_pdf.parent.mkdir(parents=True, exist_ok=True)
        try:
            shutil.copy2(str(expected_pdf), str(target_pdf))
        except PermissionError as exc:
            raise GsdocError(
                f"输出 PDF 文件被占用或无写入权限（请关闭正在打开该文件的程序后重试）: {target_pdf}",
                code="OUTPUT_LOCKED",
                details={"output": str(target_pdf), "error": str(exc)},
            ) from exc

    return soffice_path


def office_to_pdf(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    timeout_seconds: int = 180,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """使用 LibreOffice 无头隔离模式将 Word/Excel/PPT 转换为高保真 PDF。"""
    src, active_guard = _validate_input_file(input_path, guard)
    ext = src.suffix.lower()
    if ext not in OFFICE_TO_PDF_EXTENSIONS:
        raise GsdocError(
            f"不支持通过 LibreOffice 转 PDF 的文件类型: {ext or '(无扩展名)'}",
            code="UNSUPPORTED_INPUT",
            details={"extension": ext, "supported": sorted(OFFICE_TO_PDF_EXTENSIONS)},
        )

    out = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=".pdf",
        force=force,
        guard=active_guard,
    )

    soffice_path = _run_libreoffice_to_pdf(src, out, timeout_seconds=timeout_seconds)

    summary = f"Office 转 PDF 完成：{src.name} -> {out.name}（引擎: LibreOffice）"
    return ActionResult(
        ok=True,
        action="office_to_pdf",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "engine": "libreoffice",
            "soffice_path": soffice_path,
            "source_extension": ext,
        },
    )


def _docx_to_txt(
    src: Path,
    output_path: str | Path | None,
    *,
    force: bool,
    guard: PathGuard,
) -> ActionResult:
    try:
        import docx
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 python-docx，无法提取 Word (.docx) 文本。请运行: uv pip install python-docx",
            details={"package": "python-docx", "install_hint": "uv pip install python-docx"},
        ) from exc

    out = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=".txt",
        force=force,
        guard=guard,
    )

    try:
        doc = docx.Document(str(src))
    except Exception as exc:
        raise GsdocError(
            f"无法打开 Word 文档（文件可能已损坏、格式不受支持或受密码加密）: {src.name} ({exc})",
            code="INVALID_DOCUMENT",
            details={"path": str(src), "error": str(exc)},
        ) from exc

    lines: list[str] = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            para = Paragraph(child, doc)
            text = (para.text or "").strip()
            if text:
                lines.append(text)
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            for row in table.rows:
                row_text = "\t".join((c.text or "").strip().replace("\n", " ") for c in row.cells)
                if row_text.strip():
                    lines.append(row_text)

    content = "\n".join(lines) + ("\n" if lines else "")
    out.write_text(content, encoding="utf-8")

    return ActionResult(
        ok=True,
        action="office_convert",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=f"Word 转纯文本完成：{src.name} -> {out.name}（{len(lines)} 行）",
        details={
            "from": ".docx",
            "to": "txt",
            "line_count": len(lines),
            "char_count": len(content),
        },
    )


def _pptx_to_images(
    src: Path,
    output_dir: str | Path | None,
    *,
    fmt: str = "png",
    timeout_seconds: int = 180,
    guard: PathGuard,
) -> ActionResult:
    from gsdoc.core.pdf_ops import _import_fitz, _import_pil_image, pdf_to_images

    # 在启动耗时的 LibreOffice 转换前，先校验 PyMuPDF（以及 webp 所需的 Pillow）已安装
    _import_fitz()
    if fmt == "webp":
        _import_pil_image()

    out_dir = resolve_output_dir(src, output_dir, suffix="_images", guard=guard)
    with tempfile.TemporaryDirectory(prefix="gsdoc_pptx_img_", ignore_cleanup_errors=True) as tmp_dir:
        tmp_pdf = Path(tmp_dir) / f"{src.stem}.pdf"
        soffice_path = _run_libreoffice_to_pdf(src, tmp_pdf, timeout_seconds=timeout_seconds)
        # src 与 out_dir 均已通过 guard 校验，临时 PDF 位于系统临时目录，因此内部调用不触发白名单拦截
        img_res = pdf_to_images(tmp_pdf, output_dir=out_dir, fmt=fmt, guard=None)

    img_res.action = "office_convert"
    img_res.inputs = [str(src)]
    img_res.input_bytes = file_size(src)
    img_res.summary = (
        f"PPT 转图片完成：{src.name} -> 共 {len(img_res.outputs)} 页 {fmt.upper()} 图片（{out_dir.name}）"
    )
    img_res.details = {
        **(img_res.details or {}),
        "from": src.suffix.lower(),
        "to": "images",
        "format": fmt,
        "via": "libreoffice+pdf_to_images",
        "soffice_path": soffice_path,
        "output_dir": str(out_dir),
    }
    return img_res


def _resolve_multifile_output_dir(
    output_dir: str | Path | None,
    output_path: str | Path | None,
    *,
    target: str,
) -> str | Path | None:
    """防止将带文件扩展名的 output_path 误当作多文件目标的输出目录创建（如 foo.csv/）。"""
    if output_dir is not None and str(output_dir).strip() != "":
        return output_dir
    if output_path is not None and str(output_path).strip() != "":
        p = Path(str(output_path))
        if p.suffix and not (p.exists() and p.is_dir()):
            raise GsdocError(
                f"目标格式 '{target}' 可能输出多个文件，请使用 output_dir 指定输出目录，而不是带扩展名的文件路径: {output_path}",
                code="INVALID_OUTPUT_DIR",
                details={"target": target, "output_path": str(output_path)},
            )
        return output_path
    return None


def office_convert(
    input_path: str | Path,
    *,
    to: str,
    output_path: str | Path | None = None,
    output_dir: str | Path | None = None,
    mode: str = "auto",
    timeout_seconds: int = 180,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """统一文档格式转换路由器：覆盖 Office / Markdown / CSV / PDF 双向转换。"""
    src, active_guard = _validate_input_file(input_path, guard)
    src_ext = src.suffix.lower()
    raw_to = (to or "").strip().lower().lstrip(".")
    target = TARGET_ALIASES.get(raw_to, raw_to)
    img_fmt = raw_to if raw_to in ("png", "jpg", "jpeg", "webp") else "png"

    if not target:
        raise GsdocError(
            "必须指定目标格式参数 to（例如 pdf / md / docx / xlsx / pptx / csv / txt / images）。",
            code="MISSING_TARGET",
        )

    # 1. Office -> PDF
    if src_ext in OFFICE_TO_PDF_EXTENSIONS and target == "pdf":
        res = office_to_pdf(
            src,
            output_path=output_path,
            timeout_seconds=timeout_seconds,
            force=force,
            guard=active_guard,
        )
        res.details["from"] = src_ext
        res.details["to"] = "pdf"
        return res

    # 2. PPT / PPTX -> Images
    if src_ext in (".pptx", ".ppt") and target == "images":
        target_dir = _resolve_multifile_output_dir(output_dir, output_path, target=raw_to or "images")
        return _pptx_to_images(
            src,
            output_dir=target_dir,
            fmt=img_fmt,
            timeout_seconds=timeout_seconds,
            guard=active_guard,
        )

    # 3. DOCX -> Markdown / TXT
    if src_ext == ".docx" and target == "md":
        from gsdoc.core.docx_ops import docx_to_markdown

        res = docx_to_markdown(src, output_path=output_path, force=force, guard=active_guard)
        res.details["from"] = src_ext
        res.details["to"] = "md"
        return res

    if src_ext == ".docx" and target == "txt":
        return _docx_to_txt(src, output_path=output_path, force=force, guard=active_guard)

    # 4. Markdown -> DOCX; Markdown / JSON -> PPTX
    if src_ext in (".md", ".markdown") and target == "docx":
        from gsdoc.core.docx_ops import markdown_to_docx

        res = markdown_to_docx(src, output_path=output_path, force=force, guard=active_guard)
        res.details["from"] = src_ext
        res.details["to"] = "docx"
        return res

    if src_ext in (".md", ".markdown", ".json") and target == "pptx":
        from gsdoc.core.pptx_ops import pptx_from_outline

        res = pptx_from_outline(src, output_path=output_path, force=force, guard=active_guard)
        res.details["from"] = src_ext
        res.details["to"] = "pptx"
        return res

    # 5. XLSX <-> CSV
    if src_ext == ".xlsx" and target == "csv":
        from gsdoc.core.xlsx_ops import xlsx_to_csv

        target_dir = _resolve_multifile_output_dir(output_dir, output_path, target="csv")
        res = xlsx_to_csv(src, output_dir=target_dir, guard=active_guard)
        res.details["from"] = src_ext
        res.details["to"] = "csv"
        return res

    if src_ext == ".csv" and target == "xlsx":
        from gsdoc.core.xlsx_ops import csv_to_xlsx

        res = csv_to_xlsx(src, output_path=output_path, force=force, guard=active_guard)
        res.details["from"] = src_ext
        res.details["to"] = "xlsx"
        return res

    # 6. PDF -> Images / Markdown / DOCX / XLSX / TXT
    if src_ext == ".pdf":
        if target == "images":
            from gsdoc.core.pdf_ops import pdf_to_images

            target_dir = _resolve_multifile_output_dir(
                output_dir, output_path, target=raw_to or "images"
            )
            res = pdf_to_images(src, output_dir=target_dir, fmt=img_fmt, guard=active_guard)
            res.details["from"] = src_ext
            res.details["to"] = "images"
            return res

        if target in ("md", "docx", "xlsx", "txt"):
            from gsdoc.core.pdf_convert import pdf_convert

            res = pdf_convert(
                src,
                to=target,
                output_path=output_path,
                mode=mode,
                force=force,
                guard=active_guard,
            )
            res.details["from"] = src_ext
            res.details["to"] = target
            return res

    raise GsdocError(
        f"不支持的格式转换路径: {src_ext or '(无扩展名)'} -> {target}",
        code="UNSUPPORTED_CONVERSION",
        details={"from": src_ext, "to": target},
    )
