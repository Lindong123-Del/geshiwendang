"""gsdoc PDF 智能格式转换引擎：支持转 Markdown / Word / Excel / TXT 及自动分级 OCR / MinerU / VLM。"""

from __future__ import annotations

import base64
import contextlib
import json
import os
import re
import statistics
import subprocess
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from gsdoc.config import (
    VlmConfig,
    detect_engines,
    get_models_cache_dir,
    load_config,
    normalize_win_path,
)
from gsdoc.core.pdf_ops import parse_page_spec
from gsdoc.security import PathGuard, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size

_SUPPORTED_TARGETS = ("md", "docx", "xlsx", "txt")
_SUPPORTED_MODES = ("auto", "fast", "ocr", "mineru", "vlm")
_MD_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_MD_TABLE_SEP_RE = re.compile(r"^\s*\|?(?:\s*:?-+:?\s*\|)+\s*:?-+:?\s*\|?\s*$")
_MD_PAGE_MARKER_RE = re.compile(r"^<!--\s*Page\s+(\d+)\s*-->$", re.IGNORECASE)
_MD_UL_RE = re.compile(r"^\s*[-*+]\s+(.*)$")
_MD_OL_RE = re.compile(r"^\s*\d+[.)]\s+(.*)$")
_MD_HR_RE = re.compile(r"^\s*([-*_])\1{2,}\s*$")
_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]")
_XML_ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_OCR_MAX_DIM_PX = 4096
_VLM_MAX_DIM_PX = 4096


@dataclass
class _ExtractedTable:
    page: int
    rows: list[list[str]]
    bbox: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)
    page_height: float = 0.0


@dataclass
class _DocElement:
    kind: str  # "heading" | "paragraph" | "table" | "list_item"
    text: str = ""
    level: int = 1
    ordered: bool = False
    rows: list[list[str]] = field(default_factory=list)
    y0: float = 0.0
    x0: float = 0.0
    page: int = 1


def _sanitize_xml_text(text: str) -> str:
    """移除 XML 1.0 非法控制字符，防止生成损坏的 DOCX / XLSX 文件。"""
    if not text:
        return ""
    return _XML_ILLEGAL_CHARS_RE.sub("", text)


@contextlib.contextmanager
def _atomic_output_path(final_path: Path) -> Any:
    """在目标目录中创建临时文件，正常结束后以 os.replace 原子替换目标文件。"""
    final_path.parent.mkdir(parents=True, exist_ok=True)
    suffix = final_path.suffix or ".tmp"
    fd, tmp_name = tempfile.mkstemp(prefix=".gsdoc_conv_", suffix=suffix, dir=final_path.parent)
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


def _import_fitz() -> Any:
    try:
        import fitz  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 PyMuPDF (fitz)，无法解析 PDF。请先安装: uv pip install pymupdf",
            details={"engine": "pymupdf", "install_hint": "uv pip install pymupdf"},
        ) from exc
    return fitz


def _try_import_pdfplumber() -> Any | None:
    try:
        import pdfplumber  # type: ignore[import-not-found]
    except ImportError:
        return None
    return pdfplumber


def _import_docx() -> Any:
    try:
        import docx  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 python-docx，无法生成 .docx 文档。请先安装: uv pip install python-docx",
            details={"engine": "python-docx", "install_hint": "uv pip install python-docx"},
        ) from exc
    return docx


def _import_openpyxl() -> Any:
    try:
        import openpyxl  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 openpyxl，无法生成 .xlsx 表格。请先安装: uv pip install openpyxl",
            details={"engine": "openpyxl", "install_hint": "uv pip install openpyxl"},
        ) from exc
    return openpyxl


def _import_rapidocr() -> Any:
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore[import-not-found]
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 RapidOCR，无法执行本地扫描件 OCR。请先安装: uv pip install rapidocr-onnxruntime",
            details={"engine": "rapidocr", "install_hint": "uv pip install rapidocr-onnxruntime"},
        ) from exc
    return RapidOCR


def _check_input_pdf(input_path: str | Path, guard: PathGuard | None) -> Path:
    if guard is not None:
        p = guard.check_path(input_path, label="输入 PDF")
    else:
        p = normalize_win_path(input_path).resolve(strict=False)
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"输入 PDF 不存在: {p}")
    return p


def _init_rapidocr_engine() -> Any:
    RapidOCR = _import_rapidocr()
    cache_dir = get_models_cache_dir() / "rapidocr"
    cache_dir.mkdir(parents=True, exist_ok=True)
    os.environ.setdefault("RAPIDOCR_HOME", str(cache_dir))
    return RapidOCR()


def _clamped_dpi(page: Any, target_dpi: int, max_dim_px: int) -> float:
    rect = page.rect
    eff_dpi = float(target_dpi)
    est_max = max(float(rect.width), float(rect.height)) * eff_dpi / 72.0
    if est_max > max_dim_px and est_max > 0:
        eff_dpi = max(36.0, eff_dpi * (max_dim_px / est_max))
    return eff_dpi


def _ocr_fitz_page(page: Any, ocr_engine: Any, *, dpi: int = 200) -> list[str]:
    """将单页 PDF 渲染为内存 PNG 字节并使用 RapidOCR 识别，按行从上到下排序输出文本行。"""
    eff_dpi = _clamped_dpi(page, dpi, _OCR_MAX_DIM_PX)
    pix = page.get_pixmap(dpi=eff_dpi, alpha=False)
    png_bytes = pix.tobytes("png")
    result, _ = ocr_engine(png_bytes)

    if not result:
        return []

    items: list[tuple[float, float, str]] = []
    for entry in result:
        if not entry or len(entry) < 2:
            continue
        box, text = entry[0], str(entry[1] or "").strip()
        if not text:
            continue
        try:
            ys = [float(pt[1]) for pt in box]
            xs = [float(pt[0]) for pt in box]
            y_center = sum(ys) / len(ys)
            x_left = min(xs)
        except Exception:
            y_center, x_left = 0.0, 0.0
        items.append((y_center, x_left, text))

    if not items:
        return []

    items.sort(key=lambda t: (t[0], t[1]))
    lines: list[str] = []
    cur_line: list[tuple[float, str]] = []
    cur_y_sum = 0.0
    line_tol = max(12.0, eff_dpi * 0.08)

    for y_c, x_l, txt in items:
        if not cur_line:
            cur_line = [(x_l, txt)]
            cur_y_sum = y_c
        elif abs(y_c - (cur_y_sum / len(cur_line))) <= line_tol:
            cur_line.append((x_l, txt))
            cur_y_sum += y_c
        else:
            cur_line.sort(key=lambda pair: pair[0])
            lines.append(" ".join(t for _, t in cur_line))
            cur_line = [(x_l, txt)]
            cur_y_sum = y_c
    if cur_line:
        cur_line.sort(key=lambda pair: pair[0])
        lines.append(" ".join(t for _, t in cur_line))
    return lines


def _clean_table_rows(raw_rows: list[list[Any]]) -> list[list[str]]:
    cleaned: list[list[str]] = []
    for row in raw_rows or []:
        if not row:
            continue
        cells = ["" if c is None else str(c).strip() for c in row]
        if any(cells):
            cleaned.append(cells)
    if not cleaned:
        return []
    max_cols = max(len(r) for r in cleaned)
    if max_cols <= 1 and len(cleaned) <= 1:
        return []
    return [r + [""] * (max_cols - len(r)) for r in cleaned]


def _extract_tables_for_page(
    plumber_page: Any | None,
    fitz_page: Any,
    page_no: int,
) -> list[_ExtractedTable]:
    """优先用 pdfplumber 提取表格，失败或不可用时退回 PyMuPDF find_tables()。"""
    page_h = float(fitz_page.rect.height)
    tables: list[_ExtractedTable] = []

    if plumber_page is not None:
        try:
            found = plumber_page.find_tables() or []
            for tab in found:
                rows = _clean_table_rows(tab.extract())
                if not rows:
                    continue
                bbox = tuple(float(v) for v in tab.bbox)
                tables.append(
                    _ExtractedTable(page=page_no, rows=rows, bbox=bbox, page_height=page_h)
                )
            if tables:
                return tables
        except Exception:
            pass

    if hasattr(fitz_page, "find_tables"):
        try:
            tab_finder = fitz_page.find_tables()
            tab_list = getattr(tab_finder, "tables", None) or []
            for tab in tab_list:
                rows = _clean_table_rows(tab.extract())
                if not rows:
                    continue
                bbox = tuple(float(v) for v in tab.bbox)
                tables.append(
                    _ExtractedTable(page=page_no, rows=rows, bbox=bbox, page_height=page_h)
                )
        except Exception:
            pass

    return tables


def _point_in_any_bbox(
    cx: float,
    cy: float,
    bboxes: list[tuple[float, float, float, float]],
    tol: float = 2.0,
) -> bool:
    for x0, y0, x1, y1 in bboxes:
        if (x0 - tol) <= cx <= (x1 + tol) and (y0 - tol) <= cy <= (y1 + tol):
            return True
    return False


def _extract_structured_page_elements(
    fitz_page: Any,
    page_tables: list[_ExtractedTable],
    page_no: int,
) -> list[_DocElement]:
    """将单页 PDF 的文本块与表格按阅读顺序（y0 -> x0）组合为结构化元素列表。"""
    table_bboxes = [t.bbox for t in page_tables]
    text_dict = fitz_page.get_text("dict") or {}

    span_sizes: list[float] = []
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                txt = str(span.get("text") or "").strip()
                if txt:
                    span_sizes.append(float(span.get("size", 10.0)))

    body_size = statistics.median(span_sizes) if span_sizes else 10.5
    elements: list[_DocElement] = []

    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        bbox = block.get("bbox")
        if not bbox or len(bbox) != 4:
            continue
        bx0, by0, _, _ = (float(v) for v in bbox)

        line_texts: list[str] = []
        block_max_size = 0.0
        bold_chars = 0
        total_chars = 0
        kept_y0: float | None = None
        kept_x0: float | None = None

        for line in block.get("lines", []):
            line_bbox = line.get("bbox")
            if table_bboxes and line_bbox and len(line_bbox) == 4:
                lx0, ly0, lx1, ly1 = (float(v) for v in line_bbox)
                if _point_in_any_bbox((lx0 + lx1) / 2.0, (ly0 + ly1) / 2.0, table_bboxes):
                    continue

            parts: list[str] = []
            for span in line.get("spans", []):
                st = str(span.get("text") or "")
                if not st.strip():
                    continue
                parts.append(st)
                sz = float(span.get("size", body_size))
                if sz > block_max_size:
                    block_max_size = sz
                flags = int(span.get("flags", 0))
                font_name = str(span.get("font", "")).lower()
                is_bold = (
                    bool(flags & 16)
                    or ("bold" in font_name)
                    or ("hei" in font_name and "yahei" not in font_name)
                )
                n_chars = len(st.strip())
                total_chars += n_chars
                if is_bold:
                    bold_chars += n_chars
            joined_line = "".join(parts).strip()
            if joined_line:
                line_texts.append(joined_line)
                if line_bbox and len(line_bbox) == 4:
                    ly0_val = float(line_bbox[1])
                    lx0_val = float(line_bbox[0])
                    if kept_y0 is None or ly0_val < kept_y0:
                        kept_y0 = ly0_val
                    if kept_x0 is None or lx0_val < kept_x0:
                        kept_x0 = lx0_val

        full_text = "\n".join(line_texts).strip()
        if not full_text:
            continue

        el_y0 = kept_y0 if kept_y0 is not None else by0
        el_x0 = kept_x0 if kept_x0 is not None else bx0
        single_line = len(line_texts) == 1 and len(full_text) <= 120
        mostly_bold = total_chars > 0 and (bold_chars / total_chars >= 0.7)

        if single_line and block_max_size >= body_size * 1.40:
            elements.append(_DocElement(kind="heading", text=full_text, level=1, y0=el_y0, x0=el_x0, page=page_no))
        elif single_line and block_max_size >= body_size * 1.20:
            elements.append(_DocElement(kind="heading", text=full_text, level=2, y0=el_y0, x0=el_x0, page=page_no))
        elif single_line and block_max_size >= body_size * 1.08 and mostly_bold:
            elements.append(_DocElement(kind="heading", text=full_text, level=3, y0=el_y0, x0=el_x0, page=page_no))
        else:
            elements.append(_DocElement(kind="paragraph", text=full_text, y0=el_y0, x0=el_x0, page=page_no))

    for tab in page_tables:
        elements.append(
            _DocElement(
                kind="table",
                rows=tab.rows,
                y0=tab.bbox[1],
                x0=tab.bbox[0],
                page=page_no,
            )
        )

    elements.sort(key=lambda el: (round(el.y0, 1), round(el.x0, 1)))
    return elements


def _format_markdown_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    col_count = max(len(r) for r in rows)

    def _esc(cell: str) -> str:
        return cell.replace("|", "\\|").replace("\r\n", "<br>").replace("\n", "<br>").strip()

    norm_rows = [[_esc(c) for c in (r + [""] * (col_count - len(r)))] for r in rows]
    header = "| " + " | ".join(norm_rows[0]) + " |"
    sep = "| " + " | ".join(["---"] * col_count) + " |"
    body = ["| " + " | ".join(r) + " |" for r in norm_rows[1:]]
    return "\n".join([header, sep, *body])


def _elements_to_markdown(elements: list[_DocElement]) -> str:
    blocks: list[str] = []
    for el in elements:
        if el.kind == "heading":
            lvl = max(1, min(6, el.level))
            blocks.append(f"{'#' * lvl} {el.text}")
        elif el.kind == "table":
            md_tab = _format_markdown_table(el.rows)
            if md_tab:
                blocks.append(md_tab)
        elif el.kind == "list_item":
            prefix = "1. " if el.ordered else "- "
            blocks.append(f"{prefix}{el.text}")
        else:
            if el.text:
                blocks.append(el.text)
    return "\n\n".join(blocks).strip() + ("\n" if blocks else "")


def _strip_inline_md(text: str) -> str:
    """安全剥离行内 Markdown 语法，保护 snake_case 标识符与数学乘号 `a * b * c`。"""
    s = re.sub(r"!\[([^\]]*)\]\([^)]+\)", r"\1", text)
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    s = re.sub(r"\*\*(?=\S)([^\n]+?)(?<=\S)\*\*", r"\1", s)
    s = re.sub(r"(?<!\w)__(?=\S)([^\n]+?)(?<=\S)__(?!\w)", r"\1", s)
    s = re.sub(r"(?<!\*)\*(?=\S)(?!\*)([^\n*]+?)(?<=\S)\*(?!\*)", r"\1", s)
    s = re.sub(r"(?<!\w)_(?=\S)([^\n_]+?)(?<=\S)_(?!\w)", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    return s.replace("<br>", " ").strip()


def _elements_to_txt(elements: list[_DocElement]) -> str:
    blocks: list[str] = []
    for el in elements:
        if el.kind == "table":
            lines = ["\t".join(c.replace("\n", " ").strip() for c in row) for row in el.rows]
            blocks.append("\n".join(lines))
        elif el.kind == "list_item":
            text = el.text.strip()
            if text:
                blocks.append(f"- {text}")
        else:
            cleaned = el.text.strip()
            if cleaned:
                blocks.append(cleaned)
    return "\n\n".join(blocks).strip() + ("\n" if blocks else "")


def _split_md_table_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        bs_count = 0
        pos = len(stripped) - 2
        while pos >= 0 and stripped[pos] == "\\":
            bs_count += 1
            pos -= 1
        if bs_count % 2 == 0:
            stripped = stripped[:-1]
    cells = [c.replace("\\|", "|").replace("<br>", "\n").strip() for c in re.split(r"(?<!\\)\|", stripped)]
    return cells


def _parse_markdown_to_elements(md_text: str) -> list[_DocElement]:
    """将 VLM / MinerU 返回的 Markdown 解析为结构化元素列表，便于直接转 docx / xlsx / txt。"""
    lines = md_text.replace("\r\n", "\n").split("\n")
    elements: list[_DocElement] = []
    para_buf: list[str] = []
    in_code_fence = False
    code_buf: list[str] = []
    current_page = 0

    def _flush_para() -> None:
        if para_buf:
            text = _strip_inline_md("\n".join(para_buf))
            if text:
                elements.append(_DocElement(kind="paragraph", text=text, page=current_page))
            para_buf.clear()

    idx = 0
    n = len(lines)
    while idx < n:
        line = lines[idx]
        stripped = line.strip()

        if stripped.startswith("```"):
            _flush_para()
            if in_code_fence:
                if code_buf:
                    elements.append(_DocElement(kind="paragraph", text="\n".join(code_buf), page=current_page))
                    code_buf.clear()
                in_code_fence = False
            else:
                in_code_fence = True
            idx += 1
            continue

        if in_code_fence:
            code_buf.append(line)
            idx += 1
            continue

        if not stripped or _MD_HR_RE.match(stripped):
            _flush_para()
            idx += 1
            continue

        # HTML page markers like <!-- Page 1 -->
        m_page = _MD_PAGE_MARKER_RE.match(stripped)
        if m_page:
            _flush_para()
            current_page = int(m_page.group(1))
            idx += 1
            continue

        if stripped.startswith("<!--") and stripped.endswith("-->"):
            _flush_para()
            idx += 1
            continue

        m_head = _MD_HEADING_RE.match(stripped)
        if m_head:
            _flush_para()
            lvl = len(m_head.group(1))
            elements.append(
                _DocElement(
                    kind="heading",
                    level=lvl,
                    text=_strip_inline_md(m_head.group(2)),
                    page=current_page,
                )
            )
            idx += 1
            continue

        # GFM Table: current line has '|', next line is separator
        if "|" in stripped and (idx + 1) < n and _MD_TABLE_SEP_RE.match(lines[idx + 1]):
            _flush_para()
            header_cells = _split_md_table_row(line)
            rows: list[list[str]] = [header_cells]
            idx += 2  # skip header + separator
            while idx < n:
                row_line = lines[idx]
                row_stripped = row_line.strip()
                if (
                    not row_stripped
                    or "|" not in row_line
                    or row_stripped.startswith("```")
                    or _MD_HEADING_RE.match(row_stripped)
                    or _MD_HR_RE.match(row_stripped)
                    or (row_stripped.startswith("<!--") and row_stripped.endswith("-->"))
                ):
                    break
                rows.append(_split_md_table_row(row_line))
                idx += 1
            cleaned = _clean_table_rows(rows)
            if cleaned:
                elements.append(_DocElement(kind="table", rows=cleaned, page=current_page))
            continue

        m_ul = _MD_UL_RE.match(line)
        if m_ul:
            _flush_para()
            elements.append(
                _DocElement(
                    kind="list_item",
                    ordered=False,
                    text=_strip_inline_md(m_ul.group(1)),
                    page=current_page,
                )
            )
            idx += 1
            continue

        m_ol = _MD_OL_RE.match(line)
        if m_ol:
            _flush_para()
            elements.append(
                _DocElement(
                    kind="list_item",
                    ordered=True,
                    text=_strip_inline_md(m_ol.group(1)),
                    page=current_page,
                )
            )
            idx += 1
            continue

        para_buf.append(line)
        idx += 1

    _flush_para()
    if code_buf:
        elements.append(_DocElement(kind="paragraph", text="\n".join(code_buf), page=current_page))
    return elements


def _set_docx_cjk_font(
    style_or_run: Any,
    font_name: str = "微软雅黑",
    *,
    oxml_element: Any | None = None,
    qn_fn: Any | None = None,
) -> None:
    if oxml_element is None or qn_fn is None:
        from docx.oxml import OxmlElement  # type: ignore[import-not-found]
        from docx.oxml.ns import qn  # type: ignore[import-not-found]

        oxml_element = OxmlElement
        qn_fn = qn

    style_or_run.font.name = font_name
    rpr = style_or_run._element.get_or_add_rPr()
    rfonts = rpr.find(qn_fn("w:rFonts"))
    if rfonts is None:
        rfonts = oxml_element("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn_fn("w:eastAsia"), font_name)
    rfonts.set(qn_fn("w:ascii"), font_name)
    rfonts.set(qn_fn("w:hAnsi"), font_name)


def _write_docx_from_elements(elements: list[_DocElement], out_path: Path) -> None:
    docx_mod = _import_docx()
    from docx.oxml import OxmlElement  # type: ignore[import-not-found]
    from docx.oxml.ns import qn  # type: ignore[import-not-found]
    from docx.shared import Pt  # type: ignore[import-not-found]

    doc = docx_mod.Document()
    normal_style = doc.styles["Normal"]
    _set_docx_cjk_font(normal_style, "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)
    normal_style.font.size = Pt(10.5)

    for lvl in range(1, 5):
        style_name = f"Heading {lvl}"
        if style_name in doc.styles:
            _set_docx_cjk_font(doc.styles[style_name], "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)

    for el in elements:
        if el.kind == "heading":
            lvl = max(1, min(4, el.level))
            p = doc.add_heading(_sanitize_xml_text(el.text), level=lvl)
            for run in p.runs:
                _set_docx_cjk_font(run, "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)
        elif el.kind == "list_item":
            clean_text = _sanitize_xml_text(el.text)
            style_name = "List Number" if el.ordered else "List Bullet"
            try:
                p = doc.add_paragraph(clean_text, style=style_name)
            except KeyError:
                p = doc.add_paragraph(f"• {clean_text}")
            for run in p.runs:
                _set_docx_cjk_font(run, "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)
        elif el.kind == "table" and el.rows:
            n_rows = len(el.rows)
            n_cols = max(len(r) for r in el.rows)
            table = doc.add_table(rows=n_rows, cols=n_cols)
            try:
                table.style = "Table Grid"
            except KeyError:
                pass
            for r_idx, (row, tr) in enumerate(zip(el.rows, table.rows, strict=False)):
                tr_cells = tr.cells
                for c_idx in range(min(n_cols, len(tr_cells))):
                    cell_text = _sanitize_xml_text(row[c_idx]) if c_idx < len(row) else ""
                    cell = tr_cells[c_idx]
                    cell.text = cell_text
                    for p in cell.paragraphs:
                        for run in p.runs:
                            _set_docx_cjk_font(run, "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)
                            if r_idx == 0:
                                run.bold = True
        else:
            text = _sanitize_xml_text(el.text)
            if text:
                p = doc.add_paragraph(text)
                for run in p.runs:
                    _set_docx_cjk_font(run, "微软雅黑", oxml_element=OxmlElement, qn_fn=qn)

    with _atomic_output_path(out_path) as tmp_out:
        doc.save(str(tmp_out))


def _display_width_cjk(text: str) -> float:
    width = 0.0
    for ch in text:
        width += 2.0 if ord(ch) > 127 else 1.1
    return width


def _stitch_continuous_tables(tables: list[_ExtractedTable]) -> list[tuple[str, list[list[str]]]]:
    """合并跨页连续表格（相邻页且列数相同且表头一致或位于页尾接页首）。"""
    if not tables:
        return []

    stitched: list[dict[str, Any]] = []
    for tab in tables:
        cols = len(tab.rows[0]) if tab.rows else 0
        if stitched:
            prev = stitched[-1]
            same_cols = cols >= 2 and cols == prev["cols"]
            adjacent_page = (
                tab.page > 0
                and prev["last_page"] > 0
                and tab.page == prev["last_page"] + 1
            )
            same_header = same_cols and tab.rows[0] == prev["rows"][0]
            near_boundary = (
                tab.page_height > 0
                and prev["last_page_height"] > 0
                and prev["last_y1"] >= prev["last_page_height"] * 0.65
                and tab.bbox[1] <= tab.page_height * 0.25
            )
            if adjacent_page and same_cols and (same_header or near_boundary):
                append_rows = tab.rows[1:] if same_header else tab.rows
                prev["rows"].extend(append_rows)
                prev["last_page"] = tab.page
                prev["last_y1"] = tab.bbox[3]
                prev["last_page_height"] = tab.page_height
                continue

        stitched.append(
            {
                "first_page": tab.page,
                "last_page": tab.page,
                "cols": cols,
                "rows": [list(r) for r in tab.rows],
                "last_y1": tab.bbox[3],
                "last_page_height": tab.page_height,
            }
        )

    result: list[tuple[str, list[list[str]]]] = []
    used_names: set[str] = set()
    for idx, item in enumerate(stitched, start=1):
        if item["first_page"] <= 0:
            base_name = f"Table_{idx}"
        elif item["first_page"] == item["last_page"]:
            base_name = f"Table_{idx}_P{item['first_page']}"
        else:
            base_name = f"Table_{idx}_P{item['first_page']}-{item['last_page']}"
        raw_name = _INVALID_SHEET_CHARS_RE.sub("_", base_name)[:31]
        sheet_name = raw_name
        suffix = 2
        while sheet_name in used_names:
            suffix_str = f"_{suffix}"
            sheet_name = f"{raw_name[: 31 - len(suffix_str)]}{suffix_str}"
            suffix += 1
        used_names.add(sheet_name)
        result.append((sheet_name, item["rows"]))
    return result


def _set_safe_xlsx_cell(ws: Any, row_idx: int, col_idx: int, raw_val: Any) -> Any:
    """安全写入单元格：清除 XML 非法控制字符，并以纯文本类型写入 '=' 开头的内容防止公式注入/损坏。"""
    cell = ws.cell(row=row_idx, column=col_idx)
    if isinstance(raw_val, str):
        clean_val = _sanitize_xml_text(raw_val)
        cell.value = clean_val
        if clean_val.startswith("="):
            cell.data_type = "s"
    else:
        cell.value = raw_val
    return cell


def _write_xlsx_from_tables(
    tables: list[_ExtractedTable],
    fallback_lines: list[tuple[int, str]],
    out_path: Path,
    warnings: list[str],
) -> int:
    """使用 openpyxl 写入格式化工作簿，支持中文安全列宽与表头样式。"""
    openpyxl = _import_openpyxl()
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # type: ignore[import-not-found]
    from openpyxl.utils import get_column_letter  # type: ignore[import-not-found]

    wb = openpyxl.Workbook()
    default_ws = wb.active

    header_font = Font(name="微软雅黑", size=10, bold=True)
    body_font = Font(name="微软雅黑", size=10)
    header_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    thin_side = Side(border_style="thin", color="D0D7DE")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    stitched = _stitch_continuous_tables(tables)
    if not stitched:
        warnings.append("未在 PDF 中检测到结构化表格，已将页面文本按行写入工作表。")
        ws = default_ws
        ws.title = "文本内容"
        ws.append(["页码", "文本内容"])
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.border = cell_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for r_idx, (p_no, line) in enumerate(fallback_lines, start=2):
            c_page = _set_safe_xlsx_cell(ws, r_idx, 1, p_no)
            c_text = _set_safe_xlsx_cell(ws, r_idx, 2, line)
            for cell in (c_page, c_text):
                cell.font = body_font
                cell.border = cell_border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 60
        ws.freeze_panes = "A2"
        with _atomic_output_path(out_path) as tmp_out:
            wb.save(str(tmp_out))
        return 0

    wb.remove(default_ws)
    for sheet_name, rows in stitched:
        ws = wb.create_sheet(title=sheet_name)
        col_widths: dict[int, float] = {}
        for r_idx, row in enumerate(rows, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = _set_safe_xlsx_cell(ws, r_idx, c_idx, val)
                cell.font = header_font if r_idx == 1 else body_font
                if r_idx == 1:
                    cell.fill = header_fill
                cell.border = cell_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                clean_str = _sanitize_xml_text(str(val))
                max_line_w = max((_display_width_cjk(line) for line in clean_str.split("\n")), default=0.0)
                if max_line_w > col_widths.get(c_idx, 0.0):
                    col_widths[c_idx] = max_line_w

        for c_idx, width in col_widths.items():
            letter = get_column_letter(c_idx)
            ws.column_dimensions[letter].width = max(10.0, min(50.0, round(width + 4.0, 1)))
        ws.freeze_panes = "A2"

    with _atomic_output_path(out_path) as tmp_out:
        wb.save(str(tmp_out))
    return len(stitched)


def _call_vlm_for_page(
    img_bytes: bytes,
    page_no: int,
    *,
    vlm_cfg: VlmConfig | None = None,
    mime_type: str | None = None,
) -> str:
    """使用标准库 urllib.request 调用 OpenAI 兼容 /chat/completions 接口还原页面为 Markdown。"""
    vlm = vlm_cfg if vlm_cfg is not None else load_config().effective_vlm()
    if not vlm.is_configured():
        raise EngineMissingError(
            "未配置 BYOK 视觉大模型（请设置环境变量 GSDOC_VLM_BASE_URL / GSDOC_VLM_MODEL 或在 ~/.gsdoc/config.json 中配置 vlm）",
            details={"engine": "vlm_byok"},
        )

    base = vlm.base_url.strip().rstrip("/")
    endpoint = base if base.endswith("/chat/completions") else f"{base}/chat/completions"
    parsed_url = urllib.parse.urlparse(endpoint)
    if parsed_url.scheme.lower() not in ("http", "https") or not parsed_url.netloc:
        raise GsdocError(
            f"VLM 接口地址必须为有效的 http:// 或 https:// URL: {vlm.base_url}",
            code="VLM_INVALID_URL",
            details={"base_url": vlm.base_url},
        )

    resolved_mime = mime_type
    if not resolved_mime:
        resolved_mime = "image/png" if img_bytes.startswith(b"\x89PNG") else "image/jpeg"
    b64_img = base64.b64encode(img_bytes).decode("ascii")

    payload = {
        "model": vlm.model,
        "temperature": 0.1,
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是高精度中文文档还原专家。请将图片中的 PDF 页面完整还原为结构清晰的 Markdown，"
                    "准确保留标题层级、段落、列表以及标准 Markdown 表格，不要遗漏正文，也不要输出额外解释。"
                ),
            },
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": f"请还原第 {page_no} 页的全部内容为 Markdown："},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{resolved_mime};base64,{b64_img}"},
                    },
                ],
            },
        ],
    }

    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    headers = {"Content-Type": "application/json"}
    if vlm.api_key:
        headers["Authorization"] = f"Bearer {vlm.api_key}"

    retry_statuses = {429, 502, 503, 504}
    max_attempts = 3
    raw_resp = ""
    for attempt in range(max_attempts):
        req = urllib.request.Request(endpoint, data=body, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=vlm.timeout_seconds) as resp:
                raw_resp = resp.read().decode("utf-8", errors="replace")
            break
        except urllib.error.HTTPError as exc:
            if exc.code in retry_statuses and attempt < max_attempts - 1:
                time.sleep(1.0 * (2**attempt))
                continue
            err_body = ""
            try:
                err_body = exc.read().decode("utf-8", errors="replace")[:400]
            except Exception:
                pass
            raise GsdocError(
                f"VLM 接口 HTTP 错误 ({exc.code}): {err_body or exc.reason}",
                code="VLM_HTTP_ERROR",
                details={"status": exc.code, "endpoint": endpoint},
            ) from exc
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            if attempt < max_attempts - 1:
                time.sleep(1.0 * (2**attempt))
                continue
            raise GsdocError(
                f"VLM 接口网络请求失败: {exc}",
                code="VLM_NETWORK_ERROR",
                details={"endpoint": endpoint},
            ) from exc

    try:
        data = json.loads(raw_resp)
        content = data["choices"][0]["message"]["content"]
    except (ValueError, KeyError, IndexError, TypeError) as exc:
        raise GsdocError(
            f"VLM 返回格式无法解析: {raw_resp[:300]}",
            code="VLM_INVALID_RESPONSE",
        ) from exc

    if isinstance(content, list):
        parts = [str(part.get("text", "")) for part in content if isinstance(part, dict) and part.get("type") == "text"]
        text = "\n".join(parts).strip()
    else:
        text = str(content or "").strip()

    # 若模型把整页包在 ```markdown ... ``` 代码块中则自动剥离外层围栏
    fence_match = re.match(r"^```(?:markdown|md)?\s*\n(.*?)\n```\s*$", text, re.DOTALL | re.IGNORECASE)
    if fence_match:
        text = fence_match.group(1).strip()
    return text


def _run_mineru_to_markdown(
    src: Path,
    indices: list[int],
    total_pages: int,
    *,
    mineru_bin: str | None = None,
) -> str:
    """调用本地 MinerU CLI 提取 Markdown。"""
    if not mineru_bin:
        mineru_info = detect_engines().get("mineru", {})
        if not mineru_info.get("available") or not mineru_info.get("path"):
            raise EngineMissingError(
                "未检测到本地 MinerU CLI，无法使用 mode='mineru'。请先安装: uv pip install mineru",
                details={"engine": "mineru", "install_hint": "uv pip install mineru"},
            )
        mineru_bin = str(mineru_info["path"])

    with tempfile.TemporaryDirectory(prefix="gsdoc_mineru_") as tmp_str:
        tmp_dir = Path(tmp_str)
        work_pdf = src
        if len(indices) < total_pages:
            fitz = _import_fitz()
            subset_pdf = tmp_dir / f"{src.stem}_subset.pdf"
            src_doc = fitz.open(str(src))
            sub_doc = fitz.open()
            try:
                for idx in indices:
                    sub_doc.insert_pdf(src_doc, from_page=idx, to_page=idx)
                sub_doc.save(str(subset_pdf))
            finally:
                sub_doc.close()
                src_doc.close()
            work_pdf = subset_pdf

        out_dir = tmp_dir / "mineru_out"
        out_dir.mkdir(parents=True, exist_ok=True)
        cmd = [mineru_bin, "-p", str(work_pdf), "-o", str(out_dir)]
        run_kwargs: dict[str, Any] = {
            "capture_output": True,
            "text": True,
            "encoding": "utf-8",
            "errors": "replace",
            "timeout": 600,
            "check": False,
        }
        if hasattr(subprocess, "CREATE_NO_WINDOW"):
            run_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        proc = subprocess.run(cmd, **run_kwargs)
        if proc.returncode != 0:
            err_msg = (proc.stderr or proc.stdout or "").strip()[:400]
            raise GsdocError(
                f"MinerU 执行失败 (exit={proc.returncode}): {err_msg}",
                code="MINERU_FAILED",
            )

        md_files = sorted(out_dir.rglob("*.md"))
        if not md_files:
            raise GsdocError("MinerU 执行完成，但未在输出目录中找到 Markdown 文件", code="MINERU_NO_OUTPUT")
        target_stems = {work_pdf.stem.lower(), src.stem.lower()}
        exact_matches = [p for p in md_files if p.stem.lower() in target_stems]
        if exact_matches:
            chosen_md = max(exact_matches, key=file_size)
        else:
            chosen_md = max(md_files, key=file_size)
        return chosen_md.read_text(encoding="utf-8", errors="replace")


def _write_from_markdown(
    md_text: str,
    target: str,
    out_path: Path,
    warnings: list[str],
) -> dict[str, Any]:
    """将 Markdown 内容写出为 md / txt / docx / xlsx。"""
    if target == "md":
        with _atomic_output_path(out_path) as tmp_out:
            tmp_out.write_text(md_text.rstrip() + "\n", encoding="utf-8")
        return {"format": "md"}

    elements = _parse_markdown_to_elements(md_text)
    if target == "txt":
        txt_out = _elements_to_txt(elements)
        with _atomic_output_path(out_path) as tmp_out:
            tmp_out.write_text(txt_out, encoding="utf-8")
        return {"format": "txt"}

    if target == "docx":
        _write_docx_from_elements(elements, out_path)
        return {"format": "docx", "element_count": len(elements)}

    if target == "xlsx":
        md_tables = [
            _ExtractedTable(page=el.page, rows=el.rows)
            for el in elements
            if el.kind == "table"
        ]
        fallback_lines: list[tuple[int, str]] = []
        for el in elements:
            p_no = el.page if el.page > 0 else 1
            if el.kind == "table":
                for row in el.rows:
                    line = "\t".join(c.replace("\n", " ").strip() for c in row).strip()
                    if line:
                        fallback_lines.append((p_no, line))
            else:
                for line in el.text.splitlines():
                    s_line = line.strip()
                    if s_line:
                        fallback_lines.append((p_no, s_line))
        sheet_count = _write_xlsx_from_tables(md_tables, fallback_lines, out_path, warnings)
        return {"format": "xlsx", "table_sheets": sheet_count}

    raise ValueError(f"不支持的目标格式: '{target}'")


def pdf_convert(
    input_path: str | Path,
    *,
    to: str = "md",
    output_path: str | Path | None = None,
    mode: str = "auto",
    pages: str | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 PDF 转换为 md / docx / xlsx / txt，支持 auto / fast / ocr / mineru / vlm 模式。"""
    norm_to = to.strip().lower().lstrip(".")
    if norm_to == "markdown":
        norm_to = "md"
    if norm_to not in _SUPPORTED_TARGETS:
        raise ValueError(f"不支持的转换目标格式: '{to}'（可选: {', '.join(_SUPPORTED_TARGETS)}）")

    norm_mode = mode.strip().lower()
    if norm_mode not in _SUPPORTED_MODES:
        raise ValueError(f"不支持的转换模式: '{mode}'（可选: {', '.join(_SUPPORTED_MODES)}）")

    src = _check_input_pdf(input_path, guard)
    out_path = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=f".{norm_to}",
        force=force,
        guard=guard,
    )
    in_bytes = file_size(src)
    warnings: list[str] = []

    # 预先校验 VLM / MinerU 配置，避免做无用功
    vlm_cfg: VlmConfig | None = None
    mineru_bin: str | None = None
    if norm_mode == "vlm":
        vlm_cfg = load_config().effective_vlm()
        if not vlm_cfg.is_configured():
            raise EngineMissingError(
                "未配置 BYOK 视觉大模型（请设置 GSDOC_VLM_BASE_URL / GSDOC_VLM_MODEL 或在 ~/.gsdoc/config.json 中配置 vlm）",
                details={"engine": "vlm_byok"},
            )
    elif norm_mode == "mineru":
        mineru_info = detect_engines().get("mineru", {})
        if not mineru_info.get("available") or not mineru_info.get("path"):
            raise EngineMissingError(
                "未检测到本地 MinerU CLI，无法使用 mode='mineru'。请先安装: uv pip install mineru",
                details={"engine": "mineru", "install_hint": "uv pip install mineru"},
            )
        mineru_bin = str(mineru_info["path"])

    fitz = _import_fitz()
    doc = fitz.open(str(src))
    plumber_opened = False
    try:
        if not getattr(doc, "is_pdf", True):
            raise GsdocError(f"输入文件不是有效的 PDF 文档: {src.name}", code="INVALID_PDF")
        if doc.needs_pass:
            raise GsdocError("该 PDF 已加密需要密码，请先使用 pdf_protect 解密后再转换", code="PDF_ENCRYPTED")
        total_pages = int(doc.page_count)
        if total_pages == 0:
            raise GsdocError(f"输入 PDF 没有任何页面: {src.name}", code="EMPTY_PDF")
        indices = parse_page_spec(pages, total_pages) if (pages and pages.strip()) else list(range(total_pages))

        # Branch A: MinerU 模式
        if norm_mode == "mineru":
            doc.close()
            md_text = _run_mineru_to_markdown(src, indices, total_pages, mineru_bin=mineru_bin)
            write_meta = _write_from_markdown(md_text, norm_to, out_path, warnings)
            out_bytes = file_size(out_path)
            return ActionResult(
                ok=True,
                action="pdf_convert",
                inputs=[str(src)],
                outputs=[str(out_path)],
                input_bytes=in_bytes,
                output_bytes=out_bytes,
                summary=f"PDF 转换完成（mineru -> {norm_to}，共 {len(indices)} 页）-> {out_path.name}",
                details={
                    "to": norm_to,
                    "mode": norm_mode,
                    "engine_used": "mineru",
                    "total_pages": total_pages,
                    "converted_pages": [i + 1 for i in indices],
                    **write_meta,
                },
                warnings=warnings,
            )

        # Branch B: BYOK VLM 模式
        if norm_mode == "vlm":
            assert vlm_cfg is not None
            page_markdowns: list[str] = []
            for idx in indices:
                page = doc.load_page(idx)
                vlm_dpi = _clamped_dpi(page, 150, _VLM_MAX_DIM_PX)
                pix = page.get_pixmap(dpi=vlm_dpi, alpha=False)
                try:
                    img_bytes = pix.tobytes("jpeg", jpg_quality=85)
                    mime_type = "image/jpeg"
                except TypeError:
                    img_bytes = pix.tobytes("png")
                    mime_type = "image/png"
                md_page = _call_vlm_for_page(
                    img_bytes,
                    idx + 1,
                    vlm_cfg=vlm_cfg,
                    mime_type=mime_type,
                )
                if len(indices) > 1:
                    page_markdowns.append(f"<!-- Page {idx + 1} -->\n{md_page}")
                else:
                    page_markdowns.append(md_page)
            combined_md = "\n\n---\n\n".join(page_markdowns)
            write_meta = _write_from_markdown(combined_md, norm_to, out_path, warnings)
            out_bytes = file_size(out_path)
            return ActionResult(
                ok=True,
                action="pdf_convert",
                inputs=[str(src)],
                outputs=[str(out_path)],
                input_bytes=in_bytes,
                output_bytes=out_bytes,
                summary=f"PDF 转换完成（vlm -> {norm_to}，共 {len(indices)} 页）-> {out_path.name}",
                details={
                    "to": norm_to,
                    "mode": norm_mode,
                    "engine_used": "vlm_byok",
                    "vlm_model": vlm_cfg.model,
                    "total_pages": total_pages,
                    "converted_pages": [i + 1 for i in indices],
                    **write_meta,
                },
                warnings=warnings,
            )

        # Branch C: auto / fast / ocr 模式
        ocr_engine: Any | None = None
        ocr_checked_missing = False
        if norm_mode == "ocr":
            ocr_engine = _init_rapidocr_engine()

        plumber_mod = None if norm_mode == "ocr" else _try_import_pdfplumber()
        plumber_pdf: Any | None = None
        if plumber_mod is not None:
            try:
                plumber_pdf = plumber_mod.open(str(src))
                plumber_opened = True
            except Exception as exc:
                warnings.append(f"pdfplumber 打开失败，已自动退回 PyMuPDF 表格提取: {exc}")
                plumber_pdf = None

        try:
            all_elements: list[_DocElement] = []
            all_tables: list[_ExtractedTable] = []
            fallback_lines: list[tuple[int, str]] = []
            ocr_pages: list[int] = []
            scanned_without_ocr_pages: list[int] = []

            for idx in indices:
                page_no = idx + 1
                fitz_page = doc.load_page(idx)
                plumber_page = plumber_pdf.pages[idx] if (plumber_pdf is not None and idx < len(plumber_pdf.pages)) else None

                raw_text = fitz_page.get_text("text") or ""
                img_count = len(fitz_page.get_images(full=False))
                looks_scanned = len(raw_text.strip()) < 20 and img_count > 0

                use_ocr_here = False
                if norm_mode == "ocr":
                    use_ocr_here = True
                elif norm_mode == "auto" and looks_scanned:
                    if ocr_engine is None and not ocr_checked_missing:
                        try:
                            ocr_engine = _init_rapidocr_engine()
                        except EngineMissingError:
                            ocr_checked_missing = True
                    if ocr_engine is not None:
                        use_ocr_here = True
                    else:
                        scanned_without_ocr_pages.append(page_no)

                if use_ocr_here and ocr_engine is not None:
                    ocr_lines = _ocr_fitz_page(fitz_page, ocr_engine)
                    ocr_pages.append(page_no)
                    for line in ocr_lines:
                        all_elements.append(_DocElement(kind="paragraph", text=line, page=page_no))
                        fallback_lines.append((page_no, line))
                else:
                    page_tables = _extract_tables_for_page(plumber_page, fitz_page, page_no)
                    all_tables.extend(page_tables)
                    page_els = _extract_structured_page_elements(fitz_page, page_tables, page_no)
                    all_elements.extend(page_els)
                    for line in raw_text.splitlines():
                        s_line = line.strip()
                        if s_line:
                            fallback_lines.append((page_no, s_line))
        finally:
            if plumber_pdf is not None:
                plumber_pdf.close()
    finally:
        if not doc.is_closed:
            doc.close()

    if scanned_without_ocr_pages:
        pages_preview = ", ".join(str(p) for p in scanned_without_ocr_pages[:10])
        suffix_more = "..." if len(scanned_without_ocr_pages) > 10 else ""
        warnings.append(
            f"检测到第 {pages_preview}{suffix_more} 页疑似扫描件（文字极少且含图片），"
            "当前未安装 RapidOCR，建议改用 --mode ocr（需安装 rapidocr-onnxruntime）或 --mode vlm。"
        )

    extra_details: dict[str, Any] = {}
    if norm_to == "md":
        md_content = _elements_to_markdown(all_elements)
        with _atomic_output_path(out_path) as tmp_out:
            tmp_out.write_text(md_content, encoding="utf-8")
    elif norm_to == "txt":
        txt_content = _elements_to_txt(all_elements)
        with _atomic_output_path(out_path) as tmp_out:
            tmp_out.write_text(txt_content, encoding="utf-8")
    elif norm_to == "docx":
        _write_docx_from_elements(all_elements, out_path)
        extra_details["element_count"] = len(all_elements)
    elif norm_to == "xlsx":
        sheet_count = _write_xlsx_from_tables(all_tables, fallback_lines, out_path, warnings)
        extra_details["table_count"] = len(all_tables)
        extra_details["table_sheets"] = sheet_count

    engine_used = "rapidocr" if (norm_mode == "ocr" or ocr_pages) else (
        "pdfplumber+pymupdf" if plumber_opened else "pymupdf"
    )
    out_bytes = file_size(out_path)
    return ActionResult(
        ok=True,
        action="pdf_convert",
        inputs=[str(src)],
        outputs=[str(out_path)],
        input_bytes=in_bytes,
        output_bytes=out_bytes,
        summary=f"PDF 转换完成（{norm_mode}/{engine_used} -> {norm_to}，共 {len(indices)} 页）-> {out_path.name}",
        details={
            "to": norm_to,
            "mode": norm_mode,
            "engine_used": engine_used,
            "total_pages": total_pages,
            "converted_pages": [i + 1 for i in indices],
            "ocr_pages": ocr_pages,
            "scanned_pages_without_ocr": scanned_without_ocr_pages,
            **extra_details,
        },
        warnings=warnings,
    )
