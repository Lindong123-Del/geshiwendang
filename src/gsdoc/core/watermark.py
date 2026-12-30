"""gsdoc 水印检测与安全清理引擎（支持 PDF 与 DOCX，默认 dry_run 预览）。"""

from __future__ import annotations

import hashlib
import io
import math
import os
import re
import tempfile
import zipfile
from collections import defaultdict
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from gsdoc.config import normalize_win_path
from gsdoc.security import PathGuard, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size

_WATERMARK_ID_MARKERS = ("powerpluswatermarkobject", "wordpicturewatermark")
_XMLNS_DECL_RE = re.compile(r'\s+(xmlns(?::[A-Za-z0-9_.-]+)?)\s*=\s*(["\'])(.*?)\2')
_XML_PROLOG_RE = re.compile(
    rb"^(?:\xef\xbb\xbf)?(?:\s|<\?.*?\?>|<!--.*?-->|<!DOCTYPE[^>]*>)*",
    re.DOTALL,
)
_START_TAG_RE = re.compile(rb"<([A-Za-z_][A-Za-z0-9_.:-]*)([^>]*?)(/?)>", re.DOTALL)


def _match_root_start_tag(xml_bytes: bytes) -> re.Match[bytes] | None:
    """跳过前导 BOM / 声明 / 注释 / PI / DOCTYPE 后匹配根元素的起始标签。"""
    prolog = _XML_PROLOG_RE.match(xml_bytes)
    pos = prolog.end() if prolog else 0
    return _START_TAG_RE.match(xml_bytes, pos)


def _import_fitz() -> Any:
    try:
        import fitz  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 PyMuPDF (fitz)，无法处理 PDF 水印。请先安装: uv pip install pymupdf",
            details={"engine": "pymupdf", "install_hint": "uv pip install pymupdf"},
        ) from exc
    return fitz


def _try_import_lxml_etree() -> Any | None:
    try:
        from lxml import etree  # type: ignore[import-not-found]
    except ImportError:
        return None
    return etree


def _check_input_file(input_path: str | Path, guard: PathGuard | None, *, label: str = "输入文件") -> Path:
    if guard is not None:
        p = guard.check_path(input_path, label=label)
    else:
        p = normalize_win_path(input_path).resolve(strict=False)
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"{label}不存在: {p}")
    return p


def _normalize_keywords(keywords: list[str] | None) -> list[str]:
    if not keywords:
        return []
    return [k.strip().lower() for k in keywords if isinstance(k, str) and k.strip()]


def _rgb_luminance(color_int: int) -> float:
    r = (color_int >> 16) & 0xFF
    g = (color_int >> 8) & 0xFF
    b = color_int & 0xFF
    return 0.299 * r + 0.587 * g + 0.114 * b


def _is_diagonal_direction(direction: Any) -> bool:
    try:
        dx, dy = float(direction[0]), float(direction[1])
    except (TypeError, ValueError, IndexError):
        return False
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return False
    angle = abs(math.degrees(math.atan2(dy, dx))) % 180.0
    return (10.0 <= angle <= 80.0) or (100.0 <= angle <= 170.0)


def _rect_overlap_ratio(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> tuple[float, float]:
    """返回两个矩形的交集面积及交集占 b 面积的比例。"""
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0, 0.0
    inter_area = (ix1 - ix0) * (iy1 - iy0)
    b_area = max((b[2] - b[0]) * (b[3] - b[1]), 1e-6)
    return inter_area, inter_area / b_area


def _overlaps_any_body(
    bbox: tuple[float, float, float, float],
    body_bboxes: list[tuple[float, float, float, float]],
    *,
    min_ratio: float = 0.05,
    min_area: float = 4.0,
) -> bool:
    for bb in body_bboxes:
        inter_area, ratio = _rect_overlap_ratio(bbox, bb)
        if inter_area >= min_area and ratio >= min_ratio:
            return True
    return False


def _match_line_keyword_spans(span_norm_texts: list[str], kw_list: list[str]) -> set[int]:
    """在拼接后的整行文本上匹配关键词（覆盖被拆分/逐字 kerning 的水印），返回命中的 span 索引集合。"""
    if not kw_list or not span_norm_texts:
        return set()

    matched: set[int] = set()

    # 1. 逐 span 直接匹配
    for idx, txt in enumerate(span_norm_texts):
        if any(kw in txt for kw in kw_list):
            matched.add(idx)

    # 2. 整行拼接匹配（同时检查无空格紧凑拼接与单空格拼接）
    for joiner in ("", " "):
        chars: list[str] = []
        owners: list[int] = []
        for idx, txt in enumerate(span_norm_texts):
            if joiner and chars:
                chars.append(joiner)
                owners.append(-1)
            for ch in txt:
                chars.append(ch)
                owners.append(idx)
        joined = "".join(chars)
        for kw in kw_list:
            start = 0
            while True:
                pos = joined.find(kw, start)
                if pos == -1:
                    break
                for j in range(pos, pos + len(kw)):
                    owner = owners[j]
                    if owner >= 0:
                        matched.add(owner)
                start = pos + 1

    return matched


def _extract_safe_char_bboxes(
    raw_dict: dict[str, Any],
    b_idx: int,
    l_idx: int,
    s_idx: int,
    body_bboxes: list[tuple[float, float, float, float]],
) -> list[tuple[float, float, float, float]]:
    """当水印 span 外接框与正文重叠时，从 rawdict 提取逐字紧致框并过滤掉与正文重度重叠的字符框。"""
    try:
        span_raw = raw_dict["blocks"][b_idx]["lines"][l_idx]["spans"][s_idx]
    except (KeyError, IndexError, TypeError):
        return []
    chars = span_raw.get("chars") or []
    safe_rects: list[tuple[float, float, float, float]] = []
    for ch in chars:
        cb = ch.get("bbox")
        if not cb or len(cb) != 4:
            continue
        rect = (float(cb[0]), float(cb[1]), float(cb[2]), float(cb[3]))
        if rect[2] <= rect[0] or rect[3] <= rect[1]:
            continue
        if not _overlaps_any_body(rect, body_bboxes, min_ratio=0.25, min_area=4.0):
            safe_rects.append(rect)
    return safe_rects


def remove_pdf_watermark(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    dry_run: bool = True,
    keywords: list[str] | None = None,
    min_page_ratio: float = 0.5,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检测并可选清理 PDF 中的水印（注释水印、重复/倾斜/大号浅色文字水印、重复图片 XObject）。"""
    if not (0.0 < min_page_ratio <= 1.0):
        raise ValueError(f"min_page_ratio 必须在 (0, 1] 范围内，当前值: {min_page_ratio}")

    src = _check_input_file(input_path, guard, label="输入 PDF")
    fitz = _import_fitz()
    kw_list = _normalize_keywords(keywords)
    in_bytes = file_size(src)

    doc = fitz.open(str(src))
    tmp_out_path: Path | None = None
    out_path: Path | None = None
    removed_annots = 0
    removed_text_spans = 0
    removed_images = 0
    warnings: list[str] = []
    candidates: list[dict[str, Any]] = []
    total_pages = 0

    try:
        if not getattr(doc, "is_pdf", True):
            raise GsdocError(f"输入文件不是有效的 PDF 文档: {src.name}", code="INVALID_PDF")
        if doc.needs_pass:
            raise GsdocError("该 PDF 已加密需要密码，无法检测或清理水印", code="PDF_ENCRYPTED")

        total_pages = int(doc.page_count)
        min_repeat_pages = max(2, math.ceil(total_pages * min_page_ratio)) if total_pages >= 2 else (total_pages + 1)

        annot_targets: dict[int, set[int]] = defaultdict(set)
        image_targets: dict[int, set[int]] = defaultdict(set)

        # Pass 1: Scan annotations, text spans, and image XObjects across all pages
        text_pages: dict[str, set[int]] = defaultdict(set)
        span_records: list[dict[str, Any]] = []

        image_digest_pages: dict[str, set[int]] = defaultdict(set)
        image_digest_occurrences: dict[str, list[tuple[int, int, int, int]]] = defaultdict(list)
        xref_digest_cache: dict[int, str] = {}

        for page_idx in range(total_pages):
            page = doc.load_page(page_idx)
            page_w = float(page.rect.width) if page.rect.width > 0 else 595.0
            page_h = float(page.rect.height) if page.rect.height > 0 else 842.0

            # (a) Watermark / Stamp annotations
            annots = page.annots()
            if annots:
                for annot in annots:
                    annot_type = annot.type
                    type_name = str(annot_type[1]) if isinstance(annot_type, (list, tuple)) and len(annot_type) > 1 else ""
                    info = annot.info or {}
                    content_text = " ".join(
                        str(info.get(k, "") or "") for k in ("content", "title", "subject")
                    ).strip()
                    lower_content = content_text.lower()
                    matched_reasons: list[str] = []

                    if type_name.lower() in ("watermark", "stamp"):
                        matched_reasons.append(f"annotation_type:{type_name}")
                    if kw_list and any(kw in lower_content for kw in kw_list):
                        matched_reasons.append("keyword_match")

                    if matched_reasons:
                        annot_targets[page_idx].add(int(annot.xref))
                        rect = annot.rect
                        candidates.append(
                            {
                                "kind": "annotation",
                                "page": page_idx + 1,
                                "xref": int(annot.xref),
                                "annot_type": type_name,
                                "text": content_text[:120],
                                "bbox": [round(float(v), 2) for v in (rect.x0, rect.y0, rect.x1, rect.y1)],
                                "reasons": matched_reasons,
                            }
                        )

            # (b) Text spans
            text_dict = page.get_text("dict") or {}
            for b_idx, block in enumerate(text_dict.get("blocks", [])):
                if block.get("type") != 0:
                    continue
                for l_idx, line in enumerate(block.get("lines", [])):
                    is_diag = _is_diagonal_direction(line.get("dir"))
                    raw_spans = line.get("spans", [])
                    valid_spans: list[tuple[int, dict[str, Any], str, str, tuple[float, float, float, float]]] = []
                    for s_idx, span in enumerate(raw_spans):
                        raw_text = str(span.get("text") or "").strip()
                        if not raw_text:
                            continue
                        bbox = span.get("bbox")
                        if not bbox or len(bbox) != 4:
                            continue
                        norm_text = " ".join(raw_text.split()).lower()
                        bbox_tuple = (float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3]))
                        valid_spans.append((s_idx, span, raw_text, norm_text, bbox_tuple))

                    if not valid_spans:
                        continue

                    span_norm_list = [item[3] for item in valid_spans]
                    line_norm_text = " ".join(span_norm_list).strip()
                    line_kw_matched = _match_line_keyword_spans(span_norm_list, kw_list)
                    if len(line_norm_text) >= 2:
                        text_pages[line_norm_text].add(page_idx)

                    for local_i, (s_idx, span, raw_text, norm_text, bbox_tuple) in enumerate(valid_spans):
                        font_size = float(span.get("size", 0.0))
                        color_int = int(span.get("color", 0))
                        luma = _rgb_luminance(color_int)
                        alpha_val = span.get("alpha")
                        is_low_opacity = isinstance(alpha_val, (int, float)) and float(alpha_val) < 220.0
                        cx = (bbox_tuple[0] + bbox_tuple[2]) / 2.0
                        cy = (bbox_tuple[1] + bbox_tuple[3]) / 2.0
                        is_centered_overlay = (
                            abs(cx - page_w / 2.0) <= page_w * 0.15
                            and (0.20 * page_h) <= cy <= (0.80 * page_h)
                        )

                        text_pages[norm_text].add(page_idx)
                        span_records.append(
                            {
                                "page_idx": page_idx,
                                "b_idx": b_idx,
                                "l_idx": l_idx,
                                "s_idx": s_idx,
                                "text": raw_text,
                                "norm_text": norm_text,
                                "line_norm_text": line_norm_text,
                                "font_size": font_size,
                                "color_int": color_int,
                                "luma": luma,
                                "is_diagonal": is_diag,
                                "is_low_opacity": is_low_opacity,
                                "is_centered_overlay": is_centered_overlay,
                                "kw_hit": local_i in line_kw_matched,
                                "bbox": bbox_tuple,
                            }
                        )

            # (c) Image XObjects
            seen_xref_on_page: set[int] = set()
            for img in page.get_images(full=True):
                xref = int(img[0])
                if xref in seen_xref_on_page:
                    continue
                seen_xref_on_page.add(xref)
                width = int(img[2])
                height = int(img[3])
                digest = xref_digest_cache.get(xref)
                if digest is None:
                    try:
                        extracted = doc.extract_image(xref)
                        img_bytes = extracted.get("image") if extracted else None
                        digest = hashlib.md5(img_bytes).hexdigest() if img_bytes else f"xref:{xref}"
                    except Exception:
                        digest = f"xref:{xref}"
                    xref_digest_cache[xref] = digest
                image_digest_pages[digest].add(page_idx)
                image_digest_occurrences[digest].append((page_idx, xref, width, height))

        # Evaluate text watermark candidates
        repeated_texts = {
            norm_text
            for norm_text, pages_set in text_pages.items()
            if len(norm_text) >= 2 and len(pages_set) >= min_repeat_pages
        }

        page_body_bboxes: dict[int, list[tuple[float, float, float, float]]] = defaultdict(list)
        page_text_candidates: dict[int, list[tuple[dict[str, Any], dict[str, Any]]]] = defaultdict(list)

        for rec in span_records:
            reasons: list[str] = []
            norm_text = rec["norm_text"]
            is_repeated = (norm_text in repeated_texts) or (rec["line_norm_text"] in repeated_texts)
            is_kw_hit = bool(rec["kw_hit"])
            has_visual_wm_signal = (
                rec["is_diagonal"]
                or rec["luma"] >= 160.0
                or rec["is_low_opacity"]
                or rec["font_size"] >= 20.0
                or rec["is_centered_overlay"]
            )

            if is_kw_hit:
                reasons.append("keyword_match")
            if rec["is_diagonal"]:
                reasons.append("diagonal_text")
            if rec["font_size"] >= 24.0 and rec["luma"] >= 175.0:
                reasons.append("large_light_text")
            if is_repeated and (has_visual_wm_signal or is_kw_hit):
                reasons.append("repeated_text")

            page_idx = rec["page_idx"]
            bbox = rec["bbox"]
            if reasons:
                cand_meta: dict[str, Any] = {
                    "kind": "text",
                    "page": page_idx + 1,
                    "text": rec["text"][:120],
                    "font_size": round(rec["font_size"], 2),
                    "color": f"#{rec['color_int']:06x}",
                    "bbox": [round(v, 2) for v in bbox],
                    "reasons": reasons,
                }
                candidates.append(cand_meta)
                page_text_candidates[page_idx].append((rec, cand_meta))
            else:
                page_body_bboxes[page_idx].append(bbox)

        # Check overlap between candidate text watermark bboxes and normal body text
        for page_idx, page_cands in page_text_candidates.items():
            body_bboxes = page_body_bboxes.get(page_idx, [])
            if not body_bboxes:
                continue
            overlap_cnt = 0
            for rec, cand_meta in page_cands:
                if _overlaps_any_body(rec["bbox"], body_bboxes):
                    rec["overlaps_body"] = True
                    cand_meta["overlaps_body_text"] = True
                    overlap_cnt += 1
            if overlap_cnt > 0:
                warnings.append(
                    f"第 {page_idx + 1} 页检测到 {overlap_cnt} 处文字水印区域与正文存在重叠，"
                    "清理时将收紧至单字符裁剪框并避开重度重叠区域以保护正文，请核对输出效果。"
                )

        # Evaluate repeated XObject image candidates
        for digest, pages_set in image_digest_pages.items():
            if len(pages_set) >= min_repeat_pages:
                occs = image_digest_occurrences[digest]
                xrefs = sorted({x for _, x, _, _ in occs})
                width = occs[0][2]
                height = occs[0][3]
                for p_idx, xref, _, _ in occs:
                    image_targets[p_idx].add(xref)
                candidates.append(
                    {
                        "kind": "image_xobject",
                        "xrefs": xrefs,
                        "pages": sorted(p + 1 for p in pages_set),
                        "page_ratio": round(len(pages_set) / total_pages, 3) if total_pages else 0.0,
                        "width": width,
                        "height": height,
                        "reasons": ["repeated_image_xobject"],
                    }
                )

        if dry_run:
            summary = f"PDF 水印预检（dry_run）：共发现 {len(candidates)} 处疑似水印候选，未修改原文件"
            return ActionResult(
                ok=True,
                action="remove_pdf_watermark",
                inputs=[str(src)],
                outputs=[],
                input_bytes=in_bytes,
                output_bytes=0,
                summary=summary,
                details={
                    "dry_run": True,
                    "total_pages": total_pages,
                    "min_page_ratio": min_page_ratio,
                    "candidate_count": len(candidates),
                    "candidates": candidates,
                },
                warnings=warnings,
            )

        out_path = resolve_output_path(
            src,
            output_path,
            suffix="_nowm",
            ext=".pdf",
            force=force,
            guard=guard,
        )

        redact_image_none = getattr(fitz, "PDF_REDACT_IMAGE_NONE", 0)
        redact_graphics_none = getattr(fitz, "PDF_REDACT_LINE_ART_NONE", 0)

        for page_idx in range(total_pages):
            page = doc.load_page(page_idx)

            # Remove matched annotations
            target_annots = annot_targets.get(page_idx)
            if target_annots:
                annots = list(page.annots() or [])
                for annot in annots:
                    if int(annot.xref) in target_annots:
                        try:
                            page.delete_annot(annot)
                            removed_annots += 1
                        except Exception as exc:
                            warnings.append(f"第 {page_idx + 1} 页水印注释移除失败: {exc}")

            # Apply transparent redactions on matched text bboxes
            page_cands = page_text_candidates.get(page_idx)
            if page_cands:
                body_bboxes = page_body_bboxes.get(page_idx, [])
                raw_dict: dict[str, Any] | None = None
                has_any_redact = False

                for rec, _ in page_cands:
                    if not rec.get("overlaps_body"):
                        page.add_redact_annot(fitz.Rect(*rec["bbox"]), fill=None)
                        removed_text_spans += 1
                        has_any_redact = True
                    else:
                        if raw_dict is None:
                            try:
                                raw_dict = page.get_text("rawdict") or {}
                            except Exception:
                                raw_dict = {}
                        safe_char_rects = _extract_safe_char_bboxes(
                            raw_dict,
                            rec["b_idx"],
                            rec["l_idx"],
                            rec["s_idx"],
                            body_bboxes,
                        )
                        if safe_char_rects:
                            for rect in safe_char_rects:
                                page.add_redact_annot(fitz.Rect(*rect), fill=None)
                            removed_text_spans += 1
                            has_any_redact = True
                        elif not _overlaps_any_body(rec["bbox"], body_bboxes, min_ratio=0.30, min_area=8.0):
                            page.add_redact_annot(fitz.Rect(*rec["bbox"]), fill=None)
                            removed_text_spans += 1
                            has_any_redact = True

                if has_any_redact:
                    try:
                        page.apply_redactions(
                            images=redact_image_none,
                            graphics=redact_graphics_none,
                        )
                    except TypeError:
                        page.apply_redactions()

            # Remove matched repeated XObject images
            target_imgs = image_targets.get(page_idx)
            if target_imgs:
                for xref in target_imgs:
                    try:
                        if hasattr(page, "delete_image"):
                            page.delete_image(xref)
                            removed_images += 1
                    except Exception as exc:
                        warnings.append(f"第 {page_idx + 1} 页重复图片 XObject(xref={xref}) 移除失败: {exc}")

        out_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".gsdoc_wm_", suffix=".pdf", dir=out_path.parent)
        os.close(fd)
        tmp_out_path = Path(tmp_name)
        doc.save(str(tmp_out_path), garbage=4, deflate=True, clean=True)
    finally:
        doc.close()

    if out_path is not None and tmp_out_path is not None:
        try:
            os.replace(tmp_out_path, out_path)
            tmp_out_path = None
        finally:
            if tmp_out_path is not None:
                try:
                    tmp_out_path.unlink(missing_ok=True)
                except OSError:
                    pass

    assert out_path is not None
    out_bytes = file_size(out_path)
    total_removed = removed_annots + removed_text_spans + removed_images
    if not candidates:
        warnings.append("未检测到符合条件的水印候选，输出文件与原文件内容一致。")

    return ActionResult(
        ok=True,
        action="remove_pdf_watermark",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"PDF 水印清理完成：共处理 {total_removed} 处水印元素 -> {out_path.name}",
        details={
            "dry_run": False,
            "total_pages": total_pages,
            "min_page_ratio": min_page_ratio,
            "candidate_count": len(candidates),
            "removed": {
                "annotations": removed_annots,
                "text_spans": removed_text_spans,
                "image_xobjects": removed_images,
            },
            "candidates": candidates,
        },
        warnings=warnings,
    )


def _xml_local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _collect_element_text_and_attrs(elem: Any) -> tuple[str, list[str]]:
    """收集节点及其子节点中的文本与关键水印属性值。"""
    texts: list[str] = []
    attr_hits: list[str] = []
    for node in elem.iter():
        if node.text and node.text.strip():
            texts.append(node.text.strip())
        for attr_k, attr_v in node.attrib.items():
            if not isinstance(attr_v, str):
                continue
            local_k = _xml_local_name(attr_k).lower()
            if local_k in ("string", "id", "alt", "title", "spid", "name", "val"):
                attr_hits.append(attr_v)
    return " ".join(texts).strip(), attr_hits


def _inspect_header_node_watermark(elem: Any, kw_list: list[str]) -> tuple[bool, list[str], str]:
    """判断 header/footer XML 节点是否为水印元素，返回 (是否命中, 原因列表, 水印文本摘要)。"""
    local = _xml_local_name(elem.tag)
    reasons: list[str] = []
    wm_texts: list[str] = []

    if local == "sdt":
        for node in elem.iter():
            if _xml_local_name(node.tag) == "docPartGallery":
                for k, v in node.attrib.items():
                    if _xml_local_name(k) == "val" and str(v).strip().lower() == "watermarks":
                        reasons.append("sdt_watermarks_gallery")
        if not reasons:
            return False, [], ""

    if local in ("pict", "shape", "AlternateContent", "sdt"):
        for node in elem.iter():
            n_local = _xml_local_name(node.tag)
            if n_local == "textpath":
                reasons.append("v_textpath")
                for k, v in node.attrib.items():
                    if _xml_local_name(k) == "string" and str(v).strip():
                        wm_texts.append(str(v).strip())
            if n_local == "shape":
                for k, v in node.attrib.items():
                    low_v = str(v).lower()
                    for marker in _WATERMARK_ID_MARKERS:
                        if marker in low_v:
                            reasons.append(f"shape_marker:{marker}")
                    if _xml_local_name(k) in ("alt", "title") and str(v).strip():
                        wm_texts.append(str(v).strip())

    if kw_list and local in ("pict", "shape", "AlternateContent", "sdt", "drawing"):
        joined_text, attr_vals = _collect_element_text_and_attrs(elem)
        haystack = f"{joined_text} {' '.join(attr_vals)}".lower()
        for kw in kw_list:
            if kw in haystack:
                reasons.append(f"keyword_match:{kw}")
                if joined_text and joined_text not in wm_texts:
                    wm_texts.append(joined_text[:120])

    unique_reasons = list(dict.fromkeys(reasons))
    preview = " | ".join(dict.fromkeys(wm_texts))[:120]
    return bool(unique_reasons), unique_reasons, preview


def _parse_xml_bytes(xml_bytes: bytes, lxml_etree: Any | None) -> tuple[Any, dict[str, str]]:
    """解析 XML，优先 lxml，缺省退回标准库 ElementTree 并保留全部命名空间前缀。"""
    if lxml_etree is not None:
        parser = lxml_etree.XMLParser(remove_blank_text=False, resolve_entities=False)
        root = lxml_etree.fromstring(xml_bytes, parser=parser)
        return root, {}

    # 提取原始根标签中的命名空间声明以防止 ElementTree 丢弃未直接引用的前缀（如 mc:Ignorable）
    ns_map: dict[str, str] = {}
    try:
        for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
            if prefix != "xml":
                ns_map[prefix] = uri
                try:
                    ET.register_namespace(prefix, uri)
                except ValueError:
                    pass
    except ET.ParseError:
        pass

    # 补充解析根起始标签上的所有 xmlns 声明（跳过前导 XML 注释/PI）
    orig_root_xmlns: dict[str, str] = {}
    m = _match_root_start_tag(xml_bytes)
    if m:
        raw_attrs = m.group(2).decode("utf-8", errors="ignore")
        for attr_name, _, uri in _XMLNS_DECL_RE.findall(raw_attrs):
            orig_root_xmlns[attr_name] = uri
            if attr_name.startswith("xmlns:"):
                prefix = attr_name.split(":", 1)[1]
                if prefix != "xml":
                    try:
                        ET.register_namespace(prefix, uri)
                    except ValueError:
                        pass
            elif attr_name == "xmlns":
                try:
                    ET.register_namespace("", uri)
                except ValueError:
                    pass

    root = ET.fromstring(xml_bytes)
    return root, orig_root_xmlns


def _serialize_xml_root(
    root: Any,
    lxml_etree: Any | None,
    orig_root_xmlns: dict[str, str],
) -> bytes:
    """将 XML 根节点序列化为 UTF-8 字节，确保命名空间声明完整保留。"""
    if lxml_etree is not None:
        return lxml_etree.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True,
            standalone=True,
        )

    out_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if orig_root_xmlns:
        m = _match_root_start_tag(out_bytes)
        if m:
            raw_attrs_str = m.group(2).decode("utf-8", errors="ignore")
            existing = {name for name, _, _ in _XMLNS_DECL_RE.findall(raw_attrs_str)}
            missing_parts = [
                f' {attr_name}="{uri.replace(chr(34), "&quot;")}"'
                for attr_name, uri in orig_root_xmlns.items()
                if attr_name not in existing
            ]
            if missing_parts:
                # m.end(2) 位于自闭合斜杠 '/'（group 3）之前，确保 <w:hdr .../> 注入后仍是合法 XML
                insert_pos = m.end(2)
                inject = "".join(missing_parts).encode("utf-8")
                out_bytes = out_bytes[:insert_pos] + inject + out_bytes[insert_pos:]
    return out_bytes


def _is_descendant_of_any(elem: Any, ancestors: set[Any], parent_map: dict[Any, Any]) -> bool:
    cur = parent_map.get(elem)
    while cur is not None:
        if cur in ancestors:
            return True
        cur = parent_map.get(cur)
    return False


def remove_docx_watermark(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    dry_run: bool = True,
    keywords: list[str] | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检测并可选清理 DOCX 中的页眉/页脚水印（w:pict/v:shape/v:textpath/sdt）与页面背景（w:background）。"""
    src = _check_input_file(input_path, guard, label="输入 DOCX")
    if not zipfile.is_zipfile(src):
        raise GsdocError(f"输入文件不是有效的 DOCX(ZIP) 文档: {src}", code="INVALID_DOCX")

    kw_list = _normalize_keywords(keywords)
    lxml_etree = _try_import_lxml_etree()
    xml_backend = "lxml" if lxml_etree is not None else "xml.etree.ElementTree"
    in_bytes = file_size(src)

    xml_err_types: tuple[type[BaseException], ...] = (ET.ParseError, zipfile.BadZipFile)
    if lxml_etree is not None and hasattr(lxml_etree, "XMLSyntaxError"):
        xml_err_types = (*xml_err_types, lxml_etree.XMLSyntaxError)

    candidates: list[dict[str, Any]] = []
    modified_members: dict[str, bytes] = {}

    try:
        with zipfile.ZipFile(src, "r") as zin:
            target_members = [
                name
                for name in zin.namelist()
                if name == "word/document.xml"
                or (
                    (name.startswith("word/header") or name.startswith("word/footer"))
                    and name.endswith(".xml")
                )
            ]

            for member in target_members:
                raw_xml = zin.read(member)
                root, orig_xmlns = _parse_xml_bytes(raw_xml, lxml_etree)
                parent_map: dict[Any, Any] = {child: parent for parent in root.iter() for child in parent}
                matched_nodes: list[tuple[Any, dict[str, Any]]] = []

                if member == "word/document.xml":
                    for elem in root.iter():
                        if _xml_local_name(elem.tag) == "background":
                            matched_nodes.append(
                                (
                                    elem,
                                    {
                                        "member": member,
                                        "kind": "background",
                                        "tag": _xml_local_name(elem.tag),
                                        "watermark_text": "",
                                        "reasons": ["document_background"],
                                    },
                                )
                            )
                else:
                    member_kind = "footer_watermark" if member.startswith("word/footer") else "header_watermark"
                    # 优先检查外层容器（sdt / AlternateContent / pict / drawing / shape）
                    for elem in root.iter():
                        local = _xml_local_name(elem.tag)
                        if local not in ("sdt", "AlternateContent", "pict", "shape", "drawing"):
                            continue
                        is_hit, reasons, preview = _inspect_header_node_watermark(elem, kw_list)
                        if is_hit:
                            matched_nodes.append(
                                (
                                    elem,
                                    {
                                        "member": member,
                                        "kind": member_kind,
                                        "tag": local,
                                        "watermark_text": preview,
                                        "reasons": reasons,
                                    },
                                )
                            )

                # 去重：若父容器已在移除集合中，则跳过其子节点，避免重复记录或重复 remove
                top_nodes_set: set[Any] = {node for node, _ in matched_nodes}
                final_removals: list[tuple[Any, dict[str, Any]]] = []
                for node, meta in matched_nodes:
                    if not _is_descendant_of_any(node, top_nodes_set, parent_map):
                        final_removals.append((node, meta))

                if final_removals:
                    for node, meta in final_removals:
                        candidates.append(meta)
                        if not dry_run:
                            parent = parent_map.get(node)
                            if parent is not None:
                                parent.remove(node)
                    if not dry_run:
                        modified_members[member] = _serialize_xml_root(root, lxml_etree, orig_xmlns)
    except xml_err_types as exc:
        raise GsdocError(
            f"DOCX 文档结构损坏或 XML 语法无效: {src.name}: {exc}",
            code="INVALID_DOCX",
        ) from exc

    if dry_run:
        summary = f"DOCX 水印预检（dry_run）：共发现 {len(candidates)} 处水印元素，未修改原文件"
        return ActionResult(
            ok=True,
            action="remove_docx_watermark",
            inputs=[str(src)],
            outputs=[],
            input_bytes=in_bytes,
            output_bytes=0,
            summary=summary,
            details={
                "dry_run": True,
                "xml_backend": xml_backend,
                "candidate_count": len(candidates),
                "candidates": candidates,
            },
        )

    out_path = resolve_output_path(
        src,
        output_path,
        suffix="_nowm",
        ext=".docx",
        force=force,
        guard=guard,
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".gsdoc_docx_", suffix=".docx", dir=out_path.parent)
    os.close(fd)
    tmp_path: Path | None = Path(tmp_name)
    try:
        with (
            zipfile.ZipFile(src, "r") as zin,
            zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout,
        ):
            for info in zin.infolist():
                clean_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                clean_info.compress_type = info.compress_type
                if info.external_attr:
                    clean_info.external_attr = info.external_attr
                if info.filename in modified_members:
                    zout.writestr(clean_info, modified_members[info.filename])
                else:
                    zout.writestr(clean_info, zin.read(info.filename))
        os.replace(tmp_path, out_path)
        tmp_path = None
    except zipfile.BadZipFile as exc:
        raise GsdocError(f"DOCX 文档压缩包损坏: {src.name}: {exc}", code="INVALID_DOCX") from exc
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass

    out_bytes = file_size(out_path)
    warnings: list[str] = []
    if not candidates:
        warnings.append("未在 DOCX 中检测到匹配的水印元素，输出文件保留了原文档全部内容。")

    return ActionResult(
        ok=True,
        action="remove_docx_watermark",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"DOCX 水印清理完成：共移除 {len(candidates)} 处水印元素 -> {out_path.name}",
        details={
            "dry_run": False,
            "xml_backend": xml_backend,
            "modified_members": sorted(modified_members.keys()),
            "candidate_count": len(candidates),
            "removed_count": len(candidates),
            "candidates": candidates,
        },
        warnings=warnings,
    )


def remove_watermark(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    dry_run: bool = True,
    keywords: list[str] | None = None,
    min_page_ratio: float = 0.5,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """自动识别文件扩展名（.pdf / .docx）并分发至对应的水印检测与清理引擎。"""
    src = _check_input_file(input_path, guard, label="输入文件")
    ext = src.suffix.lower()
    if ext == ".pdf":
        return remove_pdf_watermark(
            src,
            output_path=output_path,
            dry_run=dry_run,
            keywords=keywords,
            min_page_ratio=min_page_ratio,
            force=force,
            guard=guard,
        )
    if ext == ".docx":
        return remove_docx_watermark(
            src,
            output_path=output_path,
            dry_run=dry_run,
            keywords=keywords,
            force=force,
            guard=guard,
        )
    raise ValueError(f"暂不支持该文件格式的水印处理: '{ext}'（仅支持 .pdf 与 .docx）")
