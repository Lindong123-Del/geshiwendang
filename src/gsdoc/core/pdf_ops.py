"""gsdoc PDF 核心操作引擎：检测、压缩、合并、拆分、提取、旋转、加解密与转图片。"""

from __future__ import annotations

import contextlib
import io
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from gsdoc.config import find_ghostscript, normalize_win_path
from gsdoc.security import PathGuard, is_same_path, resolve_output_dir, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size, total_size

_MAX_RENDER_DIM_PX = 6000
_MERGE_BATCH_THRESHOLD = 80
_MERGE_BATCH_SIZE = 64


def _import_fitz() -> Any:
    try:
        import fitz  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 PyMuPDF (fitz)，无法执行此操作。请先安装: uv pip install pymupdf",
            details={"engine": "pymupdf", "install_hint": "uv pip install pymupdf"},
        ) from exc
    return fitz


def _import_pikepdf() -> Any:
    try:
        import pikepdf  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 pikepdf，无法执行此操作。请先安装: uv pip install pikepdf",
            details={"engine": "pikepdf", "install_hint": "uv pip install pikepdf"},
        ) from exc
    return pikepdf


def _import_pil_image() -> Any:
    try:
        from PIL import Image  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 Pillow，无法执行图片处理操作。请先安装: uv pip install pillow",
            details={"engine": "pillow", "install_hint": "uv pip install pillow"},
        ) from exc
    return Image


def _check_input_file(input_path: str | Path, guard: PathGuard | None, *, label: str = "输入 PDF") -> Path:
    if guard is not None:
        p = guard.check_path(input_path, label=label)
    else:
        p = normalize_win_path(input_path).resolve(strict=False)
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"{label}不存在: {p}")
    return p


@contextlib.contextmanager
def _atomic_output_path(final_path: Path) -> Any:
    """在目标目录中创建临时文件，块正常结束后以 os.replace 原子替换目标文件。"""
    final_path.parent.mkdir(parents=True, exist_ok=True)
    suffix = final_path.suffix or ".tmp"
    fd, tmp_name = tempfile.mkstemp(prefix=".gsdoc_tmp_", suffix=suffix, dir=final_path.parent)
    os.close(fd)
    tmp_path: Path | None = Path(tmp_name)
    try:
        yield tmp_path
        os.replace(tmp_path, final_path)
        tmp_path = None
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass


def _validate_fitz_pdf(
    doc: Any,
    path: Path,
    *,
    allow_empty: bool = False,
    allow_encrypted: bool = False,
) -> None:
    if not getattr(doc, "is_pdf", True):
        raise GsdocError(f"输入文件不是有效的 PDF 文档: {path.name}", code="INVALID_PDF")
    needs_pass = bool(getattr(doc, "needs_pass", False))
    if not allow_encrypted and needs_pass:
        raise GsdocError(
            f"该 PDF 已加密需要密码，请先使用 pdf_protect 解密: {path.name}",
            code="PDF_ENCRYPTED",
        )
    if not allow_empty and not needs_pass and int(doc.page_count) == 0:
        raise GsdocError(f"输入 PDF 没有任何页面: {path.name}", code="EMPTY_PDF")


@contextlib.contextmanager
def _open_pikepdf(pikepdf: Any, path: Path, *, allow_empty: bool = False) -> Any:
    password_err_cls = getattr(pikepdf, "PasswordError", None)
    pdf_err_cls = getattr(pikepdf, "PdfError", None)
    try:
        pdf = pikepdf.open(str(path))
    except Exception as exc:
        if (password_err_cls is not None and isinstance(exc, password_err_cls)) or (
            type(exc).__name__ == "PasswordError"
        ):
            raise GsdocError(
                f"该 PDF 已加密需要密码，请先使用 pdf_protect 解密: {path.name}",
                code="PDF_ENCRYPTED",
            ) from exc
        if (pdf_err_cls is not None and isinstance(exc, pdf_err_cls)) or (
            type(exc).__name__ == "PdfError"
        ):
            raise GsdocError(
                f"输入文件不是有效的 PDF 文档: {path.name}: {exc}",
                code="INVALID_PDF",
            ) from exc
        raise
    with pdf:
        if not allow_empty and len(pdf.pages) == 0:
            raise GsdocError(f"输入 PDF 没有任何页面: {path.name}", code="EMPTY_PDF")
        yield pdf


def _unique_file_in_dir(
    out_dir: Path,
    stem: str,
    ext: str,
    *,
    guard: PathGuard | None = None,
) -> Path:
    """在目标目录中生成不覆盖已有文件的安全路径。"""
    norm_ext = ext if ext.startswith(".") else f".{ext}"
    candidate = out_dir / f"{stem}{norm_ext}"
    idx = 2
    while candidate.exists() or candidate.is_symlink():
        candidate = out_dir / f"{stem}_{idx}{norm_ext}"
        idx += 1
    if guard is not None:
        candidate = guard.check_path(candidate, label="输出文件")
    return candidate


def _is_ascii_digits(s: str) -> bool:
    return bool(s) and s.isascii() and s.isdigit()


def parse_page_spec(spec: str, total_pages: int) -> list[int]:
    """解析 1-based 页码规范（如 '1-3,5,7-9'）为去重排序后的 0-based 索引列表。"""
    if total_pages <= 0:
        raise ValueError(f"PDF 总页数无效: {total_pages}")
    if not isinstance(spec, str) or not spec.strip():
        raise ValueError("页码范围不能为空")

    raw = spec.strip()
    if raw.lower() in ("all", "*"):
        return list(range(total_pages))

    normalized = (
        raw.replace("，", ",")
        .replace("、", ",")
        .replace(";", ",")
        .replace("；", ",")
        .replace("–", "-")
        .replace("—", "-")
        .replace("~", "-")
        .replace("～", "-")
    )

    indices: set[int] = set()
    tokens = [tok.strip() for tok in normalized.split(",")]
    if any(tok == "" for tok in tokens):
        raise ValueError(f"页码范围格式无效（存在空片段）: '{spec}'")

    for token in tokens:
        if "-" in token:
            parts = [p.strip() for p in token.split("-")]
            if len(parts) != 2 or not _is_ascii_digits(parts[0]):
                raise ValueError(f"页码范围片段无效: '{token}'")
            start = int(parts[0])
            if parts[1].lower() == "end":
                end = total_pages
            elif _is_ascii_digits(parts[1]):
                end = int(parts[1])
            else:
                raise ValueError(f"页码范围片段无效: '{token}'")
            if start < 1 or end > total_pages or start > end:
                raise ValueError(
                    f"页码范围越界或起止倒置: '{token}'（有效范围 1-{total_pages}）"
                )
            indices.update(range(start - 1, end))
        else:
            if token.lower() == "end":
                page_no = total_pages
            elif _is_ascii_digits(token):
                page_no = int(token)
            else:
                raise ValueError(f"无效页码: '{token}'")
            if page_no < 1 or page_no > total_pages:
                raise ValueError(f"页码越界: {page_no}（有效范围 1-{total_pages}）")
            indices.add(page_no - 1)

    if not indices:
        raise ValueError(f"未解析出有效页码: '{spec}'")
    return sorted(indices)


def pdf_inspect(
    input_path: str | Path,
    *,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检查 PDF 的页数、大小、加密状态、元数据、逐页尺寸/字数及是否疑似扫描件。"""
    src = _check_input_file(input_path, guard)
    fitz = _import_fitz()
    in_bytes = file_size(src)

    doc = fitz.open(str(src))
    try:
        _validate_fitz_pdf(doc, src, allow_empty=True, allow_encrypted=True)
        is_encrypted = bool(doc.is_encrypted)
        needs_password = bool(doc.needs_pass)
        metadata = dict(doc.metadata or {}) if not needs_password else {}
        page_count = 0 if needs_password else int(doc.page_count)

        pages_info: list[dict[str, Any]] = []
        total_text_chars = 0
        total_images = 0
        scanned_pages = 0

        if not needs_password:
            for idx in range(page_count):
                page = doc.load_page(idx)
                rect = page.rect
                text = page.get_text("text") or ""
                text_chars = len(text.strip())
                image_count = len(page.get_images(full=False))
                total_text_chars += text_chars
                total_images += image_count
                if text_chars < 20 and image_count > 0:
                    scanned_pages += 1
                pages_info.append(
                    {
                        "page": idx + 1,
                        "width": round(float(rect.width), 2),
                        "height": round(float(rect.height), 2),
                        "rotation": int(page.rotation),
                        "text_chars": text_chars,
                        "image_count": image_count,
                    }
                )
    finally:
        doc.close()

    likely_scanned = False
    if page_count > 0 and not needs_password:
        likely_scanned = (scanned_pages / page_count >= 0.5) or (
            (total_text_chars / page_count) < 15 and total_images > 0
        )

    warnings: list[str] = []
    if needs_password:
        warnings.append("该 PDF 需要密码才能解密查看页面内容。")

    kind_desc = "已加密（需密码）" if needs_password else ("疑似扫描件" if likely_scanned else "电子版 PDF")
    summary = f"PDF 检测完成：共 {page_count} 页，{in_bytes} 字节，类型：{kind_desc}"

    return ActionResult(
        ok=True,
        action="pdf_inspect",
        inputs=[str(src)],
        outputs=[],
        input_bytes=in_bytes,
        output_bytes=0,
        summary=summary,
        details={
            "page_count": page_count,
            "size_bytes": in_bytes,
            "is_encrypted": is_encrypted,
            "needs_password": needs_password,
            "metadata": metadata,
            "pages": pages_info,
            "total_text_chars": total_text_chars,
            "total_images": total_images,
            "scanned_pages": scanned_pages,
            "likely_scanned": likely_scanned,
        },
        warnings=warnings,
    )


def _try_pikepdf_compress(src: Path, dst: Path) -> int | None:
    pikepdf = _import_pikepdf()
    with _open_pikepdf(pikepdf, src) as pdf:
        try:
            pdf.save(
                str(dst),
                object_stream_mode=pikepdf.ObjectStreamMode.generate,
                compress_streams=True,
                recompress_flate=True,
                linearize=False,
            )
        except Exception:
            pdf.save(
                str(dst),
                object_stream_mode=pikepdf.ObjectStreamMode.generate,
                compress_streams=True,
            )
    sz = file_size(dst)
    return sz if sz > 0 else None


def _try_fitz_lossless_compress(src: Path, dst: Path) -> int | None:
    fitz = _import_fitz()
    doc = fitz.open(str(src))
    try:
        _validate_fitz_pdf(doc, src)
        doc.save(str(dst), garbage=4, deflate=True, clean=True)
    finally:
        doc.close()
    sz = file_size(dst)
    return sz if sz > 0 else None


def _recompress_images_pillow(doc: Any, *, dpi: int, quality: int) -> None:
    """使用 Pillow 逐张降采样并重压缩 PDF 内嵌图像流（作为 rewrite_images 的兜底）。"""
    Image = _import_pil_image()

    # Pass 1: 预先扫描所有页面，统计每个共享 xref 的最大渲染尺寸与是否带 SMask
    xref_max_size_in: dict[int, tuple[float, float]] = {}
    xref_first_page: dict[int, int] = {}
    xref_has_smask: set[int] = set()

    for page_idx in range(doc.page_count):
        page = doc.load_page(page_idx)
        for img_info in page.get_images(full=True):
            xref = int(img_info[0])
            smask = int(img_info[1])
            if smask != 0:
                xref_has_smask.add(xref)
                continue
            if xref not in xref_first_page:
                xref_first_page[xref] = page_idx
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            if rects:
                max_w_in = max((r.width / 72.0 for r in rects if r.width > 0), default=0.0)
                max_h_in = max((r.height / 72.0 for r in rects if r.height > 0), default=0.0)
                prev_w, prev_h = xref_max_size_in.get(xref, (0.0, 0.0))
                xref_max_size_in[xref] = (max(prev_w, max_w_in), max(prev_h, max_h_in))

    # Pass 2: 按跨页最大渲染尺寸统一重压缩各 xref
    for xref, page_idx in xref_first_page.items():
        if xref in xref_has_smask:
            continue
        try:
            extracted = doc.extract_image(xref)
        except Exception:
            continue
        if not extracted or not extracted.get("image"):
            continue

        raw_bytes: bytes = extracted["image"]
        orig_w = int(extracted.get("width", 0))
        orig_h = int(extracted.get("height", 0))
        if orig_w < 64 or orig_h < 64:
            continue

        target_w, target_h = orig_w, orig_h
        max_w_in, max_h_in = xref_max_size_in.get(xref, (0.0, 0.0))
        if max_w_in > 0 and max_h_in > 0:
            desired_w = max(64, int(round(max_w_in * dpi)))
            desired_h = max(64, int(round(max_h_in * dpi)))
            scale = min(1.0, desired_w / orig_w, desired_h / orig_h)
            target_w = max(64, int(round(orig_w * scale)))
            target_h = max(64, int(round(orig_h * scale)))
        else:
            max_edge = max(600, int(dpi * 11))
            if max(orig_w, orig_h) > max_edge:
                scale = max_edge / max(orig_w, orig_h)
                target_w = max(64, int(round(orig_w * scale)))
                target_h = max(64, int(round(orig_h * scale)))

        try:
            with Image.open(io.BytesIO(raw_bytes)) as im:
                if im.mode == "1":
                    # 1-bit 黑白二值扫描图用 CCITT/JBIG2 更小且清晰，转为 JPEG 反而模糊且变大
                    continue
                if im.mode == "P":
                    im = im.convert("RGBA") if "transparency" in im.info else im.convert("RGB")
                if im.mode in ("RGBA", "LA"):
                    rgba = im.convert("RGBA")
                    white_bg = Image.new("RGB", rgba.size, (255, 255, 255))
                    white_bg.paste(rgba, mask=rgba.split()[-1])
                    im = white_bg
                elif im.mode not in ("RGB", "L"):
                    im = im.convert("RGB")
                if target_w < orig_w or target_h < orig_h:
                    resample = getattr(Image, "Resampling", Image).LANCZOS
                    im = im.resize((target_w, target_h), resample)
                buf = io.BytesIO()
                im.save(buf, format="JPEG", quality=quality, optimize=True)
                new_bytes = buf.getvalue()
        except Exception:
            continue

        if len(new_bytes) < len(raw_bytes):
            try:
                page = doc.load_page(page_idx)
                page.replace_image(xref, stream=new_bytes)
            except Exception:
                continue


def _try_fitz_image_compress(src: Path, dst: Path, *, dpi: int, quality: int) -> int | None:
    fitz = _import_fitz()
    doc = fitz.open(str(src))
    try:
        _validate_fitz_pdf(doc, src)
        rewrote = False
        if hasattr(doc, "rewrite_images"):
            try:
                doc.rewrite_images(
                    dpi_threshold=dpi + 20,
                    dpi_target=dpi,
                    quality=quality,
                    lossy=True,
                    lossless=True,
                    bitonal=False,
                    color=True,
                    gray=True,
                    set_to_gray=False,
                )
                rewrote = True
            except Exception:
                rewrote = False
        if not rewrote:
            _recompress_images_pillow(doc, dpi=dpi, quality=quality)
        doc.save(str(dst), garbage=4, deflate=True, clean=True)
    finally:
        doc.close()
    sz = file_size(dst)
    return sz if sz > 0 else None


def _try_ghostscript_compress(
    gs_path: str,
    src: Path,
    dst: Path,
    *,
    pdf_settings: str = "/screen",
) -> int | None:
    cmd = [
        gs_path,
        "-sDEVICE=pdfwrite",
        "-dCompatibilityLevel=1.4",
        f"-dPDFSETTINGS={pdf_settings}",
        "-dNOPAUSE",
        "-dQUIET",
        "-dBATCH",
        f"-sOutputFile={dst}",
        str(src),
    ]
    run_kwargs: dict[str, Any] = {
        "capture_output": True,
        "text": True,
        "encoding": "utf-8",
        "errors": "replace",
        "timeout": 300,
        "check": False,
    }
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        run_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    proc = subprocess.run(cmd, **run_kwargs)
    sz = file_size(dst)
    if proc.returncode == 0 and sz > 0:
        return sz
    return None


def pdf_compress(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    level: str = "balanced",
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """多档位 PDF 压缩（lossless / balanced / extreme），确保输出绝不大于原文件。"""
    norm_level = level.strip().lower()
    if norm_level not in ("lossless", "balanced", "extreme"):
        raise ValueError(f"不支持的压缩档位: '{level}'（可选: lossless / balanced / extreme）")

    src = _check_input_file(input_path, guard)
    out_path = resolve_output_path(
        src,
        output_path,
        suffix=f"_compressed_{norm_level}",
        ext=".pdf",
        force=force,
        guard=guard,
    )
    in_bytes = file_size(src)

    candidates: list[tuple[str, Path, int]] = []
    warnings: list[str] = []
    missing_errors: list[EngineMissingError] = []
    gs_used = False

    with tempfile.TemporaryDirectory(prefix="gsdoc_compress_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)

        if norm_level == "lossless":
            pike_out = tmp_dir / "pikepdf.pdf"
            try:
                sz = _try_pikepdf_compress(src, pike_out)
                if sz is not None:
                    candidates.append(("pikepdf_lossless", pike_out, sz))
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception as exc:
                warnings.append(f"pikepdf 无损压缩跳过: {exc}")

            fitz_out = tmp_dir / "fitz.pdf"
            try:
                sz = _try_fitz_lossless_compress(src, fitz_out)
                if sz is not None:
                    candidates.append(("pymupdf_lossless", fitz_out, sz))
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception as exc:
                warnings.append(f"PyMuPDF 无损压缩跳过: {exc}")

        elif norm_level == "balanced":
            fitz_out = tmp_dir / "fitz_balanced.pdf"
            try:
                sz = _try_fitz_image_compress(src, fitz_out, dpi=150, quality=75)
                if sz is not None:
                    candidates.append(("pymupdf_150dpi_q75", fitz_out, sz))
                    pike_lin = tmp_dir / "fitz_balanced_opt.pdf"
                    try:
                        sz_lin = _try_pikepdf_compress(fitz_out, pike_lin)
                        if sz_lin is not None:
                            candidates.append(("pymupdf_150dpi_q75+pikepdf", pike_lin, sz_lin))
                    except Exception:
                        pass
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception as exc:
                warnings.append(f"PyMuPDF 均衡压缩跳过: {exc}")

            pike_out = tmp_dir / "pikepdf_fallback.pdf"
            try:
                sz = _try_pikepdf_compress(src, pike_out)
                if sz is not None:
                    candidates.append(("pikepdf_lossless", pike_out, sz))
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception:
                pass

        elif norm_level == "extreme":
            fitz_out = tmp_dir / "fitz_extreme.pdf"
            try:
                sz = _try_fitz_image_compress(src, fitz_out, dpi=96, quality=55)
                if sz is not None:
                    candidates.append(("pymupdf_96dpi_q55", fitz_out, sz))
                    pike_lin = tmp_dir / "fitz_extreme_opt.pdf"
                    try:
                        sz_lin = _try_pikepdf_compress(fitz_out, pike_lin)
                        if sz_lin is not None:
                            candidates.append(("pymupdf_96dpi_q55+pikepdf", pike_lin, sz_lin))
                    except Exception:
                        pass
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception as exc:
                warnings.append(f"PyMuPDF 极限压缩跳过: {exc}")

            pike_out = tmp_dir / "pikepdf_fallback.pdf"
            try:
                sz = _try_pikepdf_compress(src, pike_out)
                if sz is not None:
                    candidates.append(("pikepdf_lossless", pike_out, sz))
            except EngineMissingError as exc:
                missing_errors.append(exc)
            except GsdocError:
                raise
            except Exception:
                pass

            gs_bin = find_ghostscript()
            if gs_bin:
                gs_out = tmp_dir / "gs_screen.pdf"
                try:
                    sz = _try_ghostscript_compress(gs_bin, src, gs_out, pdf_settings="/screen")
                    if sz is not None:
                        gs_used = True
                        candidates.append(("ghostscript_screen", gs_out, sz))
                except Exception as exc:
                    warnings.append(f"Ghostscript 压缩跳过: {exc}")

        if not candidates:
            if missing_errors:
                raise missing_errors[0]
            raise GsdocError("所有 PDF 压缩策略均未能生成有效结果", code="COMPRESS_FAILED")

        best_strategy, best_path, best_size = min(candidates, key=lambda item: item[2])
        kept_original = False
        with _atomic_output_path(out_path) as tmp_out:
            if best_size >= in_bytes:
                shutil.copy2(src, tmp_out)
                kept_original = True
                chosen_strategy = "keep_original"
                warnings.append("压缩后文件未比原文件更小，原 PDF 已接近最优，已原样保留输出文件。")
            else:
                shutil.copy2(best_path, tmp_out)
                chosen_strategy = best_strategy

        candidate_report = [{"strategy": name, "bytes": sz} for name, _, sz in candidates]

    out_bytes = file_size(out_path)
    saved_bytes = in_bytes - out_bytes
    saved_pct = round((saved_bytes / in_bytes) * 100.0, 2) if in_bytes > 0 else 0.0
    if kept_original:
        summary = f"PDF 压缩（{norm_level}）：原文件已最优，已原样保留（{out_bytes} 字节）"
    else:
        summary = (
            f"PDF 压缩完成（{norm_level}/{chosen_strategy}）："
            f"{in_bytes} -> {out_bytes} 字节（节省 {saved_pct}%）"
        )

    return ActionResult(
        ok=True,
        action="pdf_compress",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=summary,
        details={
            "level": norm_level,
            "strategy": chosen_strategy,
            "kept_original": kept_original,
            "ghostscript_used": gs_used,
            "candidates": candidate_report,
        },
        warnings=warnings,
    )


def pdf_merge(
    input_paths: list[str | Path],
    output_path: str | Path | None = None,
    *,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """使用 pikepdf 将多个 PDF 按顺序合并为单个文件。"""
    if not input_paths or len(input_paths) < 2:
        raise ValueError("合并 PDF 至少需要提供 2 个输入文件")

    checked = [_check_input_file(p, guard, label="输入 PDF") for p in input_paths]
    out_path = resolve_output_path(
        checked[0],
        output_path,
        suffix="_merged",
        ext=".pdf",
        force=force,
        guard=guard,
    )
    for src in checked:
        if is_same_path(out_path, src):
            raise GsdocError(
                f"合并输出路径与输入文件相同，为防止破坏原文件已拒绝写入: {out_path}",
                code="SAME_INPUT_OUTPUT",
                details={"input": str(src), "output": str(out_path)},
            )

    in_bytes = total_size(checked)
    pikepdf = _import_pikepdf()

    sources_info: list[dict[str, Any]] = []
    total_pages = 0

    def _merge_batch(batch_paths: list[Path], dst_file: Path, *, record_sources: bool) -> int:
        batch_pages = 0
        with contextlib.ExitStack() as stack:
            merged = stack.enter_context(pikepdf.Pdf.new())
            for src_item in batch_paths:
                src_pdf = stack.enter_context(_open_pikepdf(pikepdf, src_item))
                cnt = len(src_pdf.pages)
                merged.pages.extend(src_pdf.pages)
                batch_pages += cnt
                if record_sources:
                    sources_info.append({"file": str(src_item), "pages": cnt})
            merged.save(str(dst_file))
        return batch_pages

    if len(checked) <= _MERGE_BATCH_THRESHOLD:
        with _atomic_output_path(out_path) as tmp_out:
            total_pages = _merge_batch(checked, tmp_out, record_sources=True)
    else:
        with tempfile.TemporaryDirectory(prefix="gsdoc_merge_") as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            current_files = list(checked)
            round_idx = 0
            while len(current_files) > _MERGE_BATCH_THRESHOLD:
                next_files: list[Path] = []
                first_pass = round_idx == 0
                for b_idx, start in enumerate(range(0, len(current_files), _MERGE_BATCH_SIZE)):
                    batch = current_files[start : start + _MERGE_BATCH_SIZE]
                    batch_out = tmp_dir / f"r{round_idx}_b{b_idx}.pdf"
                    pages_cnt = _merge_batch(batch, batch_out, record_sources=first_pass)
                    if first_pass:
                        total_pages += pages_cnt
                    next_files.append(batch_out)
                current_files = next_files
                round_idx += 1

            with _atomic_output_path(out_path) as tmp_out:
                _merge_batch(current_files, tmp_out, record_sources=False)

    out_bytes = file_size(out_path)
    return ActionResult(
        ok=True,
        action="pdf_merge",
        inputs=[str(p) for p in checked],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"已合并 {len(checked)} 个 PDF，共 {total_pages} 页 -> {out_path.name}",
        details={
            "file_count": len(checked),
            "total_pages": total_pages,
            "sources": sources_info,
        },
    )


def pdf_split(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    *,
    ranges: str | None = None,
    chunk_size: int | None = None,
    guard: PathGuard | None = None,
) -> ActionResult:
    """拆分 PDF：支持分号分隔页码段（如 '1-2;3-5'）、固定 chunk_size 或逐页拆分。"""
    src = _check_input_file(input_path, guard)
    if ranges and chunk_size is not None:
        raise ValueError("ranges 与 chunk_size 不能同时指定")
    if chunk_size is not None and (isinstance(chunk_size, bool) or not isinstance(chunk_size, int) or chunk_size <= 0):
        raise ValueError(f"chunk_size 必须为正整数，当前值: {chunk_size}")

    out_dir = resolve_output_dir(src, output_dir, suffix="_split", guard=guard)
    pikepdf = _import_pikepdf()

    outputs: list[str] = []
    parts_meta: list[dict[str, Any]] = []

    with _open_pikepdf(pikepdf, src) as src_pdf:
        total_pages = len(src_pdf.pages)

        groups: list[list[int]] = []
        if ranges and ranges.strip():
            segments = [s.strip() for s in ranges.replace("；", ";").split(";") if s.strip()]
            if not segments:
                raise ValueError(f"拆分范围 ranges 无效: '{ranges}'")
            for seg in segments:
                groups.append(parse_page_spec(seg, total_pages))
        elif chunk_size is not None:
            for start in range(0, total_pages, chunk_size):
                groups.append(list(range(start, min(start + chunk_size, total_pages))))
        else:
            groups = [[i] for i in range(total_pages)]

        pad = max(2, len(str(len(groups))))
        for idx, page_indices in enumerate(groups, start=1):
            first_p = page_indices[0] + 1
            last_p = page_indices[-1] + 1
            page_tag = f"p{first_p}" if len(page_indices) == 1 else f"p{first_p}-{last_p}"
            stem = f"{src.stem}_part{idx:0{pad}d}_{page_tag}"
            out_file = _unique_file_in_dir(out_dir, stem, ".pdf", guard=guard)

            with _atomic_output_path(out_file) as tmp_part, pikepdf.Pdf.new() as part_pdf:
                for p_idx in page_indices:
                    part_pdf.pages.append(src_pdf.pages[p_idx])
                part_pdf.save(str(tmp_part))

            outputs.append(str(out_file))
            parts_meta.append(
                {
                    "part": idx,
                    "output": str(out_file),
                    "pages": [p + 1 for p in page_indices],
                    "page_count": len(page_indices),
                    "bytes": file_size(out_file),
                }
            )

    in_bytes = file_size(src)
    out_bytes = total_size(outputs)
    return ActionResult(
        ok=True,
        action="pdf_split",
        inputs=[str(src)],
        outputs=outputs,
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"已将 {src.name}（{total_pages} 页）拆分为 {len(outputs)} 个 PDF 文件",
        details={
            "output_dir": str(out_dir),
            "total_pages": total_pages,
            "part_count": len(outputs),
            "parts": parts_meta,
        },
    )


def pdf_extract_pages(
    input_path: str | Path,
    pages: str,
    output_path: str | Path | None = None,
    *,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """按页码规范提取 PDF 指定页面到新文件。"""
    src = _check_input_file(input_path, guard)
    out_path = resolve_output_path(
        src,
        output_path,
        suffix="_extracted",
        ext=".pdf",
        force=force,
        guard=guard,
    )
    pikepdf = _import_pikepdf()

    with _open_pikepdf(pikepdf, src) as src_pdf:
        total_pages = len(src_pdf.pages)
        indices = parse_page_spec(pages, total_pages)
        with _atomic_output_path(out_path) as tmp_out, pikepdf.Pdf.new() as dst_pdf:
            for idx in indices:
                dst_pdf.pages.append(src_pdf.pages[idx])
            dst_pdf.save(str(tmp_out))

    in_bytes = file_size(src)
    out_bytes = file_size(out_path)
    extracted_1based = [i + 1 for i in indices]
    return ActionResult(
        ok=True,
        action="pdf_extract_pages",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"已从 {src.name} 提取 {len(indices)} 页 -> {out_path.name}",
        details={
            "source_pages": total_pages,
            "extracted_pages": extracted_1based,
            "page_count": len(indices),
        },
    )


def pdf_rotate(
    input_path: str | Path,
    angle: int,
    output_path: str | Path | None = None,
    *,
    pages: str | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 PDF 全部或指定页面旋转指定角度（必须为 90 的整数倍）。"""
    if isinstance(angle, bool) or not isinstance(angle, int) or angle % 90 != 0:
        raise ValueError(f"旋转角度必须为 90 的整数倍（如 90、180、270、-90），当前值: {angle}")

    src = _check_input_file(input_path, guard)
    out_path = resolve_output_path(
        src,
        output_path,
        suffix="_rotated",
        ext=".pdf",
        force=force,
        guard=guard,
    )
    pikepdf = _import_pikepdf()

    with _open_pikepdf(pikepdf, src) as pdf:
        total_pages = len(pdf.pages)
        if pages and pages.strip():
            indices = parse_page_spec(pages, total_pages)
        else:
            indices = list(range(total_pages))

        for idx in indices:
            pdf.pages[idx].rotate(angle, relative=True)
        with _atomic_output_path(out_path) as tmp_out:
            pdf.save(str(tmp_out))

    in_bytes = file_size(src)
    out_bytes = file_size(out_path)
    return ActionResult(
        ok=True,
        action="pdf_rotate",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"已将 {len(indices)}/{total_pages} 页旋转 {angle}° -> {out_path.name}",
        details={
            "angle": angle,
            "total_pages": total_pages,
            "rotated_pages": [i + 1 for i in indices],
        },
    )


def pdf_protect(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    mode: str = "encrypt",
    user_password: str = "",
    owner_password: str | None = None,
    decrypt_password: str = "",
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """对 PDF 执行加密（AES-256）或解密。"""
    norm_mode = mode.strip().lower()
    if norm_mode not in ("encrypt", "decrypt"):
        raise ValueError(f"不支持的保护模式: '{mode}'（可选: encrypt / decrypt）")

    if norm_mode == "encrypt" and not user_password and not owner_password:
        raise ValueError("加密模式必须至少提供 user_password 或 owner_password")

    src = _check_input_file(input_path, guard)
    suffix = "_encrypted" if norm_mode == "encrypt" else "_decrypted"
    out_path = resolve_output_path(
        src,
        output_path,
        suffix=suffix,
        ext=".pdf",
        force=force,
        guard=guard,
    )
    pikepdf = _import_pikepdf()

    password_err_cls = getattr(pikepdf, "PasswordError", None)
    pdf_err_cls = getattr(pikepdf, "PdfError", None)
    try:
        with pikepdf.open(str(src), password=decrypt_password) as pdf:
            page_count = len(pdf.pages)
            with _atomic_output_path(out_path) as tmp_out:
                if norm_mode == "encrypt":
                    owner_pw = owner_password if (owner_password is not None and owner_password != "") else user_password
                    encryption = pikepdf.Encryption(user=user_password, owner=owner_pw, R=6)
                    pdf.save(str(tmp_out), encryption=encryption)
                else:
                    pdf.save(str(tmp_out))
    except Exception as exc:
        if (password_err_cls is not None and isinstance(exc, password_err_cls)) or (
            type(exc).__name__ == "PasswordError"
        ):
            raise GsdocError("PDF 密码错误，无法打开该文件", code="INVALID_PASSWORD") from exc
        if (pdf_err_cls is not None and isinstance(exc, pdf_err_cls)) or (
            type(exc).__name__ == "PdfError"
        ):
            raise GsdocError(
                f"输入文件不是有效的 PDF 文档: {src.name}: {exc}",
                code="INVALID_PDF",
            ) from exc
        raise

    in_bytes = file_size(src)
    out_bytes = file_size(out_path)
    action_cn = "加密" if norm_mode == "encrypt" else "解密"
    return ActionResult(
        ok=True,
        action="pdf_protect",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"PDF {action_cn}完成（共 {page_count} 页）-> {out_path.name}",
        details={
            "mode": norm_mode,
            "encrypted": norm_mode == "encrypt",
            "page_count": page_count,
        },
    )


def pdf_to_images(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    *,
    dpi: int = 150,
    fmt: str = "png",
    pages: str | None = None,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 PDF 全部或指定页面渲染为图片文件（png / jpg / jpeg / webp）。"""
    if isinstance(dpi, bool) or not isinstance(dpi, int) or dpi < 36 or dpi > 600:
        raise ValueError(f"dpi 必须在 36 到 600 之间，当前值: {dpi}")

    norm_fmt = fmt.strip().lower().lstrip(".")
    if norm_fmt not in ("png", "jpg", "jpeg", "webp"):
        raise ValueError(f"不支持的图片格式: '{fmt}'（可选: png / jpg / jpeg / webp）")

    src = _check_input_file(input_path, guard)
    out_dir = resolve_output_dir(src, output_dir, suffix="_images", guard=guard)
    fitz = _import_fitz()

    outputs: list[str] = []
    pages_meta: list[dict[str, Any]] = []
    warnings: list[str] = []

    doc = fitz.open(str(src))
    try:
        _validate_fitz_pdf(doc, src)
        total_pages = int(doc.page_count)
        if pages and pages.strip():
            indices = parse_page_spec(pages, total_pages)
        else:
            indices = list(range(total_pages))

        pad = max(3, len(str(total_pages)))
        pil_image_cls = _import_pil_image() if norm_fmt == "webp" else None

        for idx in indices:
            page = doc.load_page(idx)
            rect = page.rect
            page_dpi = float(dpi)
            est_w = float(rect.width) * page_dpi / 72.0
            est_h = float(rect.height) * page_dpi / 72.0
            max_est = max(est_w, est_h)
            if max_est > _MAX_RENDER_DIM_PX and max_est > 0:
                scale = _MAX_RENDER_DIM_PX / max_est
                page_dpi = max(36.0, page_dpi * scale)
                warnings.append(
                    f"第 {idx + 1} 页尺寸过大（按 {dpi} DPI 约 {int(est_w)}x{int(est_h)} px），"
                    f"已自动降采样至约 {round(page_dpi, 1)} DPI（上限 {_MAX_RENDER_DIM_PX} px）以防内存溢出。"
                )

            pix = page.get_pixmap(dpi=page_dpi, alpha=False)
            out_file = _unique_file_in_dir(
                out_dir,
                f"{src.stem}_p{idx + 1:0{pad}d}",
                f".{norm_fmt}",
                guard=guard,
            )
            with _atomic_output_path(out_file) as tmp_img:
                if norm_fmt == "png":
                    pix.save(str(tmp_img))
                elif norm_fmt in ("jpg", "jpeg"):
                    try:
                        pix.save(str(tmp_img), jpg_quality=90)
                    except TypeError:
                        Image = _import_pil_image()
                        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                        im.save(str(tmp_img), format="JPEG", quality=90, optimize=True)
                elif norm_fmt == "webp" and pil_image_cls is not None:
                    im = pil_image_cls.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    im.save(str(tmp_img), format="WEBP", quality=90)

            outputs.append(str(out_file))
            pages_meta.append(
                {
                    "page": idx + 1,
                    "output": str(out_file),
                    "width": int(pix.width),
                    "height": int(pix.height),
                    "bytes": file_size(out_file),
                }
            )
    finally:
        doc.close()

    in_bytes = file_size(src)
    out_bytes = total_size(outputs)
    return ActionResult(
        ok=True,
        action="pdf_to_images",
        inputs=[str(src)],
        outputs=outputs,
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"已将 {len(outputs)} 页 PDF 渲染为 {norm_fmt.upper()}（{dpi} DPI）",
        details={
            "output_dir": str(out_dir),
            "dpi": dpi,
            "format": norm_fmt,
            "total_pages": total_pages,
            "rendered_pages": [i + 1 for i in indices],
            "images": pages_meta,
        },
        warnings=warnings,
    )
