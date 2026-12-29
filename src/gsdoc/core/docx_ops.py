"""Word (.docx) 文档检视、模板套版、中文排版规范化与 Markdown 互转引擎。"""

from __future__ import annotations

import copy
import re
from collections import Counter
from pathlib import Path
from typing import Any

from gsdoc.security import PathGuard, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
HEADING_STYLE_RE = re.compile(r"^(?:heading|标题)\s*(\d+)$", re.IGNORECASE)
INLINE_MD_RE = re.compile(
    r"(\*\*[^*\n]+?\*\*|__[^_\n]+?__|`[^`\n]+?`|\*[^*\n]+?\*|_[^_\n]+?_|\[[^\]]+?\]\([^)]+?\))"
)

DOCX_STYLE_PRESETS: dict[str, dict[str, Any]] = {
    "standard_cn": {
        "label": "通用中文报告",
        "body_font_cn": "微软雅黑",
        "body_font_latin": "微软雅黑",
        "body_size_pt": 12.0,
        "line_spacing": 1.5,
        "line_spacing_rule": "multiple",
        "first_line_indent_chars": 0.0,
        "space_before_pt": 0.0,
        "space_after_pt": 6.0,
        "align": "left",
        "table_font_size_pt": 10.5,
        "title": {
            "font_cn": "微软雅黑",
            "font_latin": "微软雅黑",
            "size_pt": 22.0,
            "bold": True,
            "space_before_pt": 0.0,
            "space_after_pt": 12.0,
            "align": "center",
            "first_line_indent_chars": 0.0,
        },
        "headings": {
            1: {
                "font_cn": "微软雅黑",
                "font_latin": "微软雅黑",
                "size_pt": 18.0,
                "bold": True,
                "space_before_pt": 14.0,
                "space_after_pt": 8.0,
                "align": "left",
                "first_line_indent_chars": 0.0,
            },
            2: {
                "font_cn": "微软雅黑",
                "font_latin": "微软雅黑",
                "size_pt": 15.0,
                "bold": True,
                "space_before_pt": 12.0,
                "space_after_pt": 6.0,
                "align": "left",
                "first_line_indent_chars": 0.0,
            },
            3: {
                "font_cn": "微软雅黑",
                "font_latin": "微软雅黑",
                "size_pt": 13.0,
                "bold": True,
                "space_before_pt": 10.0,
                "space_after_pt": 4.0,
                "align": "left",
                "first_line_indent_chars": 0.0,
            },
        },
    },
    "official_cn": {
        "label": "公文规范 (GB/T 9704)",
        "body_font_cn": "仿宋_GB2312",
        "body_font_latin": "Times New Roman",
        "body_size_pt": 16.0,
        "line_spacing": 28.0,
        "line_spacing_rule": "exact",
        "first_line_indent_chars": 2.0,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "align": "justify",
        "table_font_size_pt": 12.0,
        "title": {
            "font_cn": "方正小标宋简体",
            "font_latin": "Times New Roman",
            "size_pt": 22.0,
            "bold": True,
            "space_before_pt": 0.0,
            "space_after_pt": 14.0,
            "align": "center",
            "first_line_indent_chars": 0.0,
        },
        "headings": {
            1: {
                "font_cn": "黑体",
                "font_latin": "Times New Roman",
                "size_pt": 16.0,
                "bold": False,
                "space_before_pt": 0.0,
                "space_after_pt": 0.0,
                "align": "left",
                "first_line_indent_chars": 2.0,
            },
            2: {
                "font_cn": "楷体_GB2312",
                "font_latin": "Times New Roman",
                "size_pt": 16.0,
                "bold": False,
                "space_before_pt": 0.0,
                "space_after_pt": 0.0,
                "align": "left",
                "first_line_indent_chars": 2.0,
            },
            3: {
                "font_cn": "仿宋_GB2312",
                "font_latin": "Times New Roman",
                "size_pt": 16.0,
                "bold": True,
                "space_before_pt": 0.0,
                "space_after_pt": 0.0,
                "align": "left",
                "first_line_indent_chars": 2.0,
            },
        },
    },
    "academic_cn": {
        "label": "学术论文",
        "body_font_cn": "宋体",
        "body_font_latin": "Times New Roman",
        "body_size_pt": 12.0,
        "line_spacing": 1.25,
        "line_spacing_rule": "multiple",
        "first_line_indent_chars": 2.0,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "align": "justify",
        "table_font_size_pt": 10.5,
        "title": {
            "font_cn": "黑体",
            "font_latin": "Times New Roman",
            "size_pt": 18.0,
            "bold": True,
            "space_before_pt": 0.0,
            "space_after_pt": 12.0,
            "align": "center",
            "first_line_indent_chars": 0.0,
        },
        "headings": {
            1: {
                "font_cn": "黑体",
                "font_latin": "Times New Roman",
                "size_pt": 16.0,
                "bold": True,
                "space_before_pt": 12.0,
                "space_after_pt": 6.0,
                "align": "center",
                "first_line_indent_chars": 0.0,
            },
            2: {
                "font_cn": "黑体",
                "font_latin": "Times New Roman",
                "size_pt": 14.0,
                "bold": True,
                "space_before_pt": 10.0,
                "space_after_pt": 4.0,
                "align": "left",
                "first_line_indent_chars": 0.0,
            },
            3: {
                "font_cn": "黑体",
                "font_latin": "Times New Roman",
                "size_pt": 12.0,
                "bold": True,
                "space_before_pt": 6.0,
                "space_after_pt": 2.0,
                "align": "left",
                "first_line_indent_chars": 0.0,
            },
        },
    },
}


def _import_docx() -> tuple[Any, Any, Any, Any, Any, Any, Any]:
    try:
        import docx
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 python-docx，无法处理 Word (.docx) 文档。请运行: uv pip install python-docx",
            details={"package": "python-docx", "install_hint": "uv pip install python-docx"},
        ) from exc
    return docx, WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, OxmlElement, qn, Pt, RGBColor


def _validate_input_file(input_path: str | Path, guard: PathGuard | None) -> tuple[Path, PathGuard]:
    active_guard = guard or PathGuard.unrestricted()
    src = active_guard.check_path(input_path, label="输入文件")
    if not src.exists() or not src.is_file():
        raise GsdocError(f"输入文件不存在: {src}", code="INPUT_NOT_FOUND")
    return src, active_guard


def _read_text_auto(path: Path) -> tuple[str, str]:
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig"
    for enc in ("utf-8", "gb18030", "big5"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace"), "utf-8-replace"


def _normalize_replacements(replacements: dict[str, Any]) -> dict[str, str]:
    normalized: dict[str, str] = {}
    for raw_key, raw_val in replacements.items():
        key = str(raw_key).strip()
        if key.startswith("{{") and key.endswith("}}"):
            key = key[2:-2].strip()
        if key:
            normalized[key] = "" if raw_val is None else str(raw_val)
    return normalized


def _detect_heading_level(paragraph: Any) -> int | None:
    style_name = (paragraph.style.name if paragraph.style and paragraph.style.name else "").strip()
    if not style_name:
        return None
    if style_name.lower() in ("title", "标题"):
        return 0
    m = HEADING_STYLE_RE.match(style_name)
    if m:
        return int(m.group(1))
    return None


def _iter_table_paragraphs(table: Any, seen_p: set[int]) -> list[Any]:
    result: list[Any] = []
    seen_tc: set[int] = set()
    for row in table.rows:
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tc:
                continue
            seen_tc.add(tc_id)
            for para in cell.paragraphs:
                p_id = id(para._p)
                if p_id not in seen_p:
                    seen_p.add(p_id)
                    result.append(para)
            for nested in cell.tables:
                result.extend(_iter_table_paragraphs(nested, seen_p))
    return result


def _iter_document_paragraphs_by_location(doc: Any) -> list[tuple[str, Any]]:
    """遍历正文、表格、页眉、页脚中所有段落（自动去重合并单元格与链接页眉）。"""
    seen_p: set[int] = set()
    items: list[tuple[str, Any]] = []

    for para in doc.paragraphs:
        p_id = id(para._p)
        if p_id not in seen_p:
            seen_p.add(p_id)
            items.append(("body", para))

    for table in doc.tables:
        for para in _iter_table_paragraphs(table, seen_p):
            items.append(("tables", para))

    for section in doc.sections:
        for loc, hf in (
            ("headers", section.header),
            ("headers", section.first_page_header),
            ("headers", section.even_page_header),
            ("footers", section.footer),
            ("footers", section.first_page_footer),
            ("footers", section.even_page_footer),
        ):
            if hf is None:
                continue
            for para in hf.paragraphs:
                p_id = id(para._p)
                if p_id not in seen_p:
                    seen_p.add(p_id)
                    items.append((loc, para))
            for table in hf.tables:
                for para in _iter_table_paragraphs(table, seen_p):
                    items.append((loc, para))

    return items


def _replace_placeholders_in_paragraph(
    paragraph: Any,
    replacements: dict[str, str],
) -> dict[str, int]:
    """在保留原有 run 格式的前提下替换段落中跨 run 拆分的 {{key}} 占位符。"""
    replaced: dict[str, int] = {}
    runs = list(paragraph.runs)
    if not runs:
        text = paragraph.text or ""
        if "{{" not in text:
            return replaced
        matches = [m for m in PLACEHOLDER_RE.finditer(text) if m.group(1).strip() in replacements]
        if not matches:
            return replaced

        def _sub(match: re.Match[str]) -> str:
            k = match.group(1).strip()
            if k in replacements:
                replaced[k] = replaced.get(k, 0) + 1
                return replacements[k]
            return match.group(0)

        paragraph.text = PLACEHOLDER_RE.sub(_sub, text)
        return replaced

    run_texts = [r.text or "" for r in runs]
    full_text = "".join(run_texts)
    if "{{" not in full_text:
        return replaced

    matches = [m for m in PLACEHOLDER_RE.finditer(full_text) if m.group(1).strip() in replacements]
    if not matches:
        return replaced

    run_spans: list[tuple[int, int]] = []
    pos = 0
    for txt in run_texts:
        end = pos + len(txt)
        run_spans.append((pos, end))
        pos = end

    # 从右向左替换，确保所有左侧字符索引保持严格不变
    for match in reversed(matches):
        key = match.group(1).strip()
        val = replacements[key]
        m_start, m_end = match.span()

        first_idx = -1
        last_idx = -1
        for idx, (r_start, r_end) in enumerate(run_spans):
            if first_idx == -1 and r_start <= m_start < r_end:
                first_idx = idx
            if r_start <= m_end - 1 < r_end:
                last_idx = idx
                break

        if first_idx == -1 or last_idx == -1:
            continue

        first_offset = m_start - run_spans[first_idx][0]
        last_offset = m_end - run_spans[last_idx][0]

        if first_idx == last_idx:
            cur = runs[first_idx].text or ""
            runs[first_idx].text = cur[:first_offset] + val + cur[last_offset:]
        else:
            first_cur = runs[first_idx].text or ""
            last_cur = runs[last_idx].text or ""
            runs[first_idx].text = first_cur[:first_offset] + val
            for mid_idx in range(first_idx + 1, last_idx):
                runs[mid_idx].text = ""
            runs[last_idx].text = last_cur[last_offset:]

        replaced[key] = replaced.get(key, 0) + 1

    return replaced


def _set_xml_rfonts(rPr: Any, *, east_asia: str, latin: str, OxmlElement: Any, qn: Any) -> None:
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:cs"), latin)
    rFonts.set(qn("w:eastAsia"), east_asia)


def _set_run_font(
    run: Any,
    *,
    east_asia: str,
    latin: str | None = None,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_rgb: tuple[int, int, int] | None = None,
) -> None:
    _, _, _, OxmlElement, qn, Pt, RGBColor = _import_docx()
    latin_font = latin or east_asia
    run.font.name = latin_font
    rPr = run._element.get_or_add_rPr()
    _set_xml_rfonts(rPr, east_asia=east_asia, latin=latin_font, OxmlElement=OxmlElement, qn=qn)
    if size_pt is not None:
        run.font.size = Pt(float(size_pt))
    if bold is not None:
        run.bold = bool(bold)
    if italic is not None:
        run.italic = bool(italic)
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)


def _set_style_font(
    style: Any,
    *,
    east_asia: str,
    latin: str | None = None,
    size_pt: float | None = None,
    bold: bool | None = None,
) -> None:
    _, _, _, OxmlElement, qn, Pt, _ = _import_docx()
    latin_font = latin or east_asia
    style.font.name = latin_font
    rPr = style._element.get_or_add_rPr()
    _set_xml_rfonts(rPr, east_asia=east_asia, latin=latin_font, OxmlElement=OxmlElement, qn=qn)
    if size_pt is not None:
        style.font.size = Pt(float(size_pt))
    if bold is not None:
        style.font.bold = bool(bold)


def _apply_paragraph_format(
    paragraph: Any,
    *,
    line_spacing: float,
    line_spacing_rule: str,
    first_line_indent_chars: float,
    font_size_pt: float,
    space_before_pt: float,
    space_after_pt: float,
    align: str | None = None,
) -> None:
    _, WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, OxmlElement, qn, Pt, _ = _import_docx()
    pf = paragraph.paragraph_format
    pf.space_before = Pt(float(space_before_pt))
    pf.space_after = Pt(float(space_after_pt))

    if line_spacing_rule == "exact":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(float(line_spacing))
    elif line_spacing_rule == "at_least":
        pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        pf.line_spacing = Pt(float(line_spacing))
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = float(line_spacing)

    if align:
        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }
        if align.lower() in align_map:
            paragraph.alignment = align_map[align.lower()]

    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if first_line_indent_chars and first_line_indent_chars > 0:
        pf.first_line_indent = Pt(float(first_line_indent_chars) * float(font_size_pt))
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            pPr.append(ind)
        ind.set(qn("w:firstLineChars"), str(int(round(float(first_line_indent_chars) * 100))))
    else:
        pf.first_line_indent = Pt(0)
        if ind is not None:
            for attr in (qn("w:firstLineChars"), qn("w:firstLine")):
                if attr in ind.attrib:
                    del ind.attrib[attr]


def _style_docx_table(
    table: Any,
    *,
    font_cn: str,
    font_latin: str,
    font_size_pt: float = 10.5,
) -> None:
    _, WD_ALIGN_PARAGRAPH, _, OxmlElement, qn, _, _ = _import_docx()
    tblPr = table._tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        table._tbl.insert(0, tblPr)

    existing_borders = tblPr.find(qn("w:tblBorders"))
    if existing_borders is not None:
        tblPr.remove(existing_borders)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "BFBFBF")
        borders.append(el)
    tblPr.append(borders)

    existing_mar = tblPr.find(qn("w:tblCellMar"))
    if existing_mar is not None:
        tblPr.remove(existing_mar)
    cell_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "60"), ("bottom", "60"), ("left", "100"), ("right", "100")):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), val)
        el.set(qn("w:type"), "dxa")
        cell_mar.append(el)
    tblPr.append(cell_mar)

    seen_tc: set[int] = set()
    for row_idx, row in enumerate(table.rows):
        is_header = row_idx == 0
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tc:
                continue
            seen_tc.add(tc_id)
            if is_header:
                tcPr = cell._tc.get_or_add_tcPr()
                old_shd = tcPr.find(qn("w:shd"))
                if old_shd is not None:
                    tcPr.remove(old_shd)
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), "EDF2F7")
                tcPr.append(shd)
            for para in cell.paragraphs:
                para.paragraph_format.first_line_indent = None
                para.paragraph_format.space_before = None
                para.paragraph_format.space_after = None
                if is_header:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    _set_run_font(
                        run,
                        east_asia=font_cn,
                        latin=font_latin,
                        size_pt=font_size_pt,
                        bold=True if is_header else None,
                    )


def _resolve_style_spec(preset: str, custom_style: dict[str, Any] | None) -> dict[str, Any]:
    if preset not in DOCX_STYLE_PRESETS:
        raise GsdocError(
            f"不支持的排版预设: {preset}。可选预设: {', '.join(DOCX_STYLE_PRESETS)}",
            code="INVALID_PRESET",
            details={"preset": preset, "available": list(DOCX_STYLE_PRESETS.keys())},
        )
    spec = copy.deepcopy(DOCX_STYLE_PRESETS[preset])
    if custom_style:
        for k, v in custom_style.items():
            if k == "headings" and isinstance(v, dict):
                for h_level, h_cfg in v.items():
                    lvl = int(h_level)
                    base_h = spec["headings"].get(lvl, copy.deepcopy(spec["headings"][3]))
                    if isinstance(h_cfg, dict):
                        base_h.update(h_cfg)
                    spec["headings"][lvl] = base_h
            elif k == "title" and isinstance(v, dict):
                spec["title"].update(v)
            else:
                spec[k] = v
    return spec


def _paragraph_has_non_text_content(paragraph: Any) -> bool:
    p = paragraph._p
    for tag in ("drawing", "pict", "br", "object", "fldChar", "instrText"):
        if p.xpath(f".//*[local-name()='{tag}']"):
            return True
    return False


def docx_inspect(
    input_path: str | Path,
    *,
    max_paragraphs: int = 80,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检视 Word (.docx) 文档结构、标题大纲、表格预览、模板占位符与样式字体汇总。"""
    docx, _, _, _, qn, _, _ = _import_docx()
    src, _ = _validate_input_file(input_path, guard)

    doc = docx.Document(str(src))
    cp = doc.core_properties
    metadata = {
        "title": cp.title or "",
        "author": cp.author or "",
        "subject": cp.subject or "",
        "keywords": cp.keywords or "",
        "last_modified_by": cp.last_modified_by or "",
        "created": cp.created.isoformat() if cp.created else None,
        "modified": cp.modified.isoformat() if cp.modified else None,
    }

    headings: list[dict[str, Any]] = []
    paragraph_previews: list[dict[str, Any]] = []
    style_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    east_asia_font_counter: Counter[str] = Counter()
    total_chars = 0
    non_empty_paragraphs = 0

    for idx, para in enumerate(doc.paragraphs):
        style_name = para.style.name if para.style and para.style.name else "Normal"
        style_counter[style_name] += 1
        text = (para.text or "").strip()
        if text:
            non_empty_paragraphs += 1
            total_chars += len(text)
            level = _detect_heading_level(para)
            if level is not None:
                headings.append({"index": idx, "level": level, "style": style_name, "text": text})
            if len(paragraph_previews) < max_paragraphs:
                paragraph_previews.append({"index": idx, "style": style_name, "text": text[:300]})
        for run in para.runs:
            if run.font and run.font.name:
                font_counter[run.font.name] += 1
            rPr = run._element.find(qn("w:rPr"))
            if rPr is not None:
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is not None:
                    ea = rFonts.get(qn("w:eastAsia"))
                    if ea:
                        east_asia_font_counter[ea] += 1

    table_previews: list[dict[str, Any]] = []
    for t_idx, table in enumerate(doc.tables):
        row_count = len(table.rows)
        col_count = len(table.columns) if table.rows else 0
        if t_idx < 10:
            preview_rows: list[list[str]] = []
            for row in table.rows[:5]:
                preview_rows.append([(cell.text or "").strip().replace("\n", " ")[:80] for cell in row.cells[:10]])
            table_previews.append(
                {
                    "index": t_idx,
                    "rows": row_count,
                    "cols": col_count,
                    "preview": preview_rows,
                }
            )

    placeholder_counter: Counter[str] = Counter()
    for _, para in _iter_document_paragraphs_by_location(doc):
        txt = para.text or ""
        if "{{" in txt:
            for match in PLACEHOLDER_RE.finditer(txt):
                placeholder_counter[match.group(1).strip()] += 1

    placeholders = sorted(placeholder_counter.keys())
    in_size = file_size(src)
    summary = (
        f"Word 文档检视完成：{len(doc.paragraphs)} 段（非空 {non_empty_paragraphs} 段），"
        f"{len(headings)} 个标题，{len(doc.tables)} 个表格，发现 {len(placeholders)} 个模板变量"
    )
    return ActionResult(
        ok=True,
        action="docx_inspect",
        inputs=[str(src)],
        input_bytes=in_size,
        summary=summary,
        details={
            "metadata": metadata,
            "paragraph_count": len(doc.paragraphs),
            "non_empty_paragraph_count": non_empty_paragraphs,
            "total_chars": total_chars,
            "heading_count": len(headings),
            "headings": headings,
            "paragraphs_preview": paragraph_previews,
            "table_count": len(doc.tables),
            "tables_preview": table_previews,
            "placeholders": placeholders,
            "placeholder_counts": dict(placeholder_counter),
            "styles_summary": dict(style_counter.most_common(20)),
            "fonts_summary": {
                "latin": dict(font_counter.most_common(15)),
                "east_asia": dict(east_asia_font_counter.most_common(15)),
            },
        },
    )


def docx_fill_template(
    input_path: str | Path,
    replacements: dict[str, str],
    output_path: str | Path | None = None,
    *,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """套版填充 Word (.docx) 中的 {{key}} 变量，完整支持跨 run 拆分与页眉/页脚/表格。"""
    docx, _, _, _, _, _, _ = _import_docx()
    src, active_guard = _validate_input_file(input_path, guard)
    out = resolve_output_path(
        src,
        output_path,
        suffix="_filled",
        ext=".docx",
        force=force,
        guard=active_guard,
    )

    norm_map = _normalize_replacements(replacements)
    doc = docx.Document(str(src))

    replaced_by_key: Counter[str] = Counter()
    locations_count: Counter[str] = Counter()

    all_paras = _iter_document_paragraphs_by_location(doc)
    for loc, para in all_paras:
        per_para = _replace_placeholders_in_paragraph(para, norm_map)
        if per_para:
            for k, cnt in per_para.items():
                replaced_by_key[k] += cnt
                locations_count[loc] += cnt

    remaining_counter: Counter[str] = Counter()
    for _, para in all_paras:
        txt = para.text or ""
        if "{{" in txt:
            for match in PLACEHOLDER_RE.finditer(txt):
                remaining_counter[match.group(1).strip()] += 1

    doc.save(str(out))

    remaining = sorted(remaining_counter.keys())
    unused_keys = sorted(k for k in norm_map if k not in replaced_by_key)
    replaced_total = sum(replaced_by_key.values())

    warnings: list[str] = []
    if remaining:
        warnings.append(f"仍有未替换占位符: {', '.join(remaining)}")
    if unused_keys:
        warnings.append(f"以下传入变量未在模板中出现: {', '.join(unused_keys)}")

    summary = f"Word 模板填充完成：共替换 {replaced_total} 处占位符，剩余未替换变量 {len(remaining)} 个"
    return ActionResult(
        ok=True,
        action="docx_fill_template",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "replaced_total": replaced_total,
            "replaced_by_key": dict(replaced_by_key),
            "locations": dict(locations_count),
            "remaining_placeholders": remaining,
            "remaining_counts": dict(remaining_counter),
            "unused_keys": unused_keys,
        },
        warnings=warnings,
    )


def docx_normalize_style(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    preset: str = "standard_cn",
    custom_style: dict[str, Any] | None = None,
    clean_blank_lines: bool = True,
    style_tables: bool = True,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """按中文排版规范（通用报告 / 公文 / 学术论文）一键统一 Word 文档字体、行距、缩进与表格样式。"""
    docx, _, _, _, _, _, _ = _import_docx()
    src, active_guard = _validate_input_file(input_path, guard)
    spec = _resolve_style_spec(preset, custom_style)

    if custom_style and "clean_blank_lines" in custom_style:
        clean_blank_lines = bool(custom_style["clean_blank_lines"])
    if custom_style and "style_tables" in custom_style:
        style_tables = bool(custom_style["style_tables"])

    out = resolve_output_path(
        src,
        output_path,
        suffix=f"_{preset}",
        ext=".docx",
        force=force,
        guard=active_guard,
    )

    doc = docx.Document(str(src))

    body_cn = str(spec["body_font_cn"])
    body_latin = str(spec.get("body_font_latin") or body_cn)
    body_size = float(spec["body_size_pt"])
    line_spacing = float(spec["line_spacing"])
    line_rule = str(spec.get("line_spacing_rule", "multiple"))
    indent_chars = float(spec.get("first_line_indent_chars", 0.0))
    space_before = float(spec.get("space_before_pt", 0.0))
    space_after = float(spec.get("space_after_pt", 0.0))
    body_align = spec.get("align")

    # 1. 更新文档基础样式定义（Normal / Heading 1-3）
    try:
        normal_style = doc.styles["Normal"]
        _set_style_font(normal_style, east_asia=body_cn, latin=body_latin, size_pt=body_size)
    except KeyError:
        pass

    for lvl in (1, 2, 3):
        h_spec = spec["headings"].get(lvl)
        if not h_spec:
            continue
        for style_key in (f"Heading {lvl}", f"标题 {lvl}"):
            try:
                st = doc.styles[style_key]
                _set_style_font(
                    st,
                    east_asia=str(h_spec["font_cn"]),
                    latin=str(h_spec.get("font_latin") or h_spec["font_cn"]),
                    size_pt=float(h_spec["size_pt"]),
                    bold=bool(h_spec.get("bold", True)),
                )
            except KeyError:
                continue

    # 2. 清理多余空行（保护含图片/分页符的段落）
    removed_blank_lines = 0
    if clean_blank_lines:
        for para in list(doc.paragraphs):
            is_empty = not (para.text or "").strip()
            if is_empty and not _paragraph_has_non_text_content(para):
                p_el = para._element
                parent = p_el.getparent()
                if parent is not None:
                    parent.remove(p_el)
                    removed_blank_lines += 1

    # 3. 逐段应用字体、东亚字形 w:eastAsia、行距与首行缩进
    styled_paragraphs = 0
    styled_headings = 0
    for para in doc.paragraphs:
        if not (para.text or "").strip():
            continue
        h_level = _detect_heading_level(para)
        if h_level is not None:
            styled_headings += 1
            if h_level == 0:
                h_cfg = spec.get("title", spec["headings"][1])
            else:
                h_cfg = spec["headings"].get(h_level, spec["headings"][3])
            h_cn = str(h_cfg["font_cn"])
            h_latin = str(h_cfg.get("font_latin") or h_cn)
            h_size = float(h_cfg["size_pt"])
            h_bold = bool(h_cfg.get("bold", True))
            _apply_paragraph_format(
                para,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=float(h_cfg.get("first_line_indent_chars", 0.0)),
                font_size_pt=h_size,
                space_before_pt=float(h_cfg.get("space_before_pt", 0.0)),
                space_after_pt=float(h_cfg.get("space_after_pt", 0.0)),
                align=h_cfg.get("align"),
            )
            for run in para.runs:
                _set_run_font(
                    run,
                    east_asia=h_cn,
                    latin=h_latin,
                    size_pt=h_size,
                    bold=h_bold,
                )
        else:
            styled_paragraphs += 1
            _apply_paragraph_format(
                para,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=indent_chars,
                font_size_pt=body_size,
                space_before_pt=space_before,
                space_after_pt=space_after,
                align=body_align,
            )
            for run in para.runs:
                _set_run_font(
                    run,
                    east_asia=body_cn,
                    latin=body_latin,
                    size_pt=body_size,
                )

    # 4. 规范化表格样式
    styled_tables_count = 0
    if style_tables:
        tbl_size = float(spec.get("table_font_size_pt", 10.5))
        for table in doc.tables:
            _style_docx_table(table, font_cn=body_cn, font_latin=body_latin, font_size_pt=tbl_size)
            styled_tables_count += 1

    doc.save(str(out))

    summary = (
        f"Word 中文排版规范化完成（预设: {preset} / {spec.get('label', preset)}）："
        f"正文 {styled_paragraphs} 段，标题 {styled_headings} 个，表格 {styled_tables_count} 个，"
        f"清理空行 {removed_blank_lines} 行"
    )
    return ActionResult(
        ok=True,
        action="docx_normalize_style",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "preset": preset,
            "preset_label": spec.get("label", preset),
            "body_font_cn": body_cn,
            "body_font_latin": body_latin,
            "body_size_pt": body_size,
            "styled_paragraphs": styled_paragraphs,
            "styled_headings": styled_headings,
            "styled_tables": styled_tables_count,
            "removed_blank_lines": removed_blank_lines,
        },
    )


def _format_runs_to_markdown(paragraph: Any) -> str:
    parts: list[str] = []
    for run in paragraph.runs:
        text = run.text or ""
        if not text:
            continue
        if not text.strip():
            parts.append(text)
            continue
        leading = text[: len(text) - len(text.lstrip())]
        trailing = text[len(text.rstrip()) :]
        core = text.strip()
        if run.bold and run.italic:
            core = f"***{core}***"
        elif run.bold:
            core = f"**{core}**"
        elif run.italic:
            core = f"*{core}*"
        parts.append(f"{leading}{core}{trailing}")
    joined = "".join(parts).strip()
    return joined if joined else (paragraph.text or "").strip()


def _detect_list_kind(paragraph: Any, qn: Any) -> tuple[str | None, int]:
    style_name = (paragraph.style.name if paragraph.style and paragraph.style.name else "").lower()
    ilvl = 0
    pPr = paragraph._p.find(qn("w:pPr"))
    numPr = pPr.find(qn("w:numPr")) if pPr is not None else None
    if numPr is not None:
        ilvl_el = numPr.find(qn("w:ilvl"))
        if ilvl_el is not None:
            try:
                ilvl = int(ilvl_el.get(qn("w:val"), "0"))
            except ValueError:
                ilvl = 0
    if "list bullet" in style_name or "项目符号" in style_name:
        return "bullet", ilvl
    if "list number" in style_name or "编号" in style_name:
        return "number", ilvl
    if numPr is not None:
        return "bullet", ilvl
    return None, 0


def _table_to_markdown(table: Any) -> str:
    rows: list[list[str]] = []
    for row in table.rows:
        cells = [
            (cell.text or "").strip().replace("|", "\\|").replace("\r\n", "<br>").replace("\n", "<br>")
            for cell in row.cells
        ]
        rows.append(cells)
    if not rows:
        return ""
    max_cols = max(len(r) for r in rows)
    if max_cols == 0:
        return ""
    padded = [r + [""] * (max_cols - len(r)) for r in rows]
    lines = [
        "| " + " | ".join(padded[0]) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    for data_row in padded[1:]:
        lines.append("| " + " | ".join(data_row) + " |")
    return "\n".join(lines)


def docx_to_markdown(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 Word (.docx) 转换为结构化 Markdown（按文档顺序保留标题、列表、粗斜体与表格）。"""
    docx, _, _, _, qn, _, _ = _import_docx()
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    src, active_guard = _validate_input_file(input_path, guard)
    out = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=".md",
        force=force,
        guard=active_guard,
    )

    doc = docx.Document(str(src))
    blocks: list[str] = []
    heading_count = 0
    paragraph_count = 0
    table_count = 0
    list_item_count = 0
    in_list = False

    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag
        if tag == qn("w:p"):
            para = Paragraph(child, doc)
            raw_text = (para.text or "").strip()
            if not raw_text:
                in_list = False
                continue
            h_level = _detect_heading_level(para)
            if h_level is not None:
                in_list = False
                md_level = 1 if h_level == 0 else min(max(h_level, 1), 6)
                blocks.append(f"{'#' * md_level} {raw_text}")
                heading_count += 1
                continue

            list_kind, ilvl = _detect_list_kind(para, qn)
            formatted = _format_runs_to_markdown(para)
            if list_kind is not None:
                indent = "  " * max(ilvl, 0)
                prefix = "1. " if list_kind == "number" else "- "
                line = f"{indent}{prefix}{formatted}"
                if in_list and blocks:
                    blocks[-1] = blocks[-1] + "\n" + line
                else:
                    blocks.append(line)
                in_list = True
                list_item_count += 1
            else:
                in_list = False
                blocks.append(formatted)
                paragraph_count += 1
        elif tag == qn("w:tbl"):
            in_list = False
            table = Table(child, doc)
            md_tbl = _table_to_markdown(table)
            if md_tbl:
                blocks.append(md_tbl)
                table_count += 1

    md_content = "\n\n".join(blocks).strip() + ("\n" if blocks else "")
    out.write_text(md_content, encoding="utf-8")

    summary = (
        f"Word 转 Markdown 完成：{heading_count} 个标题，{paragraph_count} 段正文，"
        f"{list_item_count} 条列表项，{table_count} 个表格"
    )
    return ActionResult(
        ok=True,
        action="docx_to_markdown",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "heading_count": heading_count,
            "paragraph_count": paragraph_count,
            "list_item_count": list_item_count,
            "table_count": table_count,
            "char_count": len(md_content),
            "preview": md_content[:500],
        },
    )


def _add_inline_markdown_runs(
    paragraph: Any,
    text: str,
    *,
    font_cn: str,
    font_latin: str,
    size_pt: float,
) -> None:
    pos = 0
    for match in INLINE_MD_RE.finditer(text):
        if match.start() > pos:
            r = paragraph.add_run(text[pos : match.start()])
            _set_run_font(r, east_asia=font_cn, latin=font_latin, size_pt=size_pt)
        token = match.group(0)
        if (token.startswith("**") and token.endswith("**")) or (
            token.startswith("__") and token.endswith("__")
        ):
            r = paragraph.add_run(token[2:-2])
            _set_run_font(r, east_asia=font_cn, latin=font_latin, size_pt=size_pt, bold=True)
        elif token.startswith("`") and token.endswith("`"):
            r = paragraph.add_run(token[1:-1])
            _set_run_font(r, east_asia=font_cn, latin="Consolas", size_pt=max(size_pt - 1.0, 9.0))
        elif (token.startswith("*") and token.endswith("*")) or (
            token.startswith("_") and token.endswith("_")
        ):
            r = paragraph.add_run(token[1:-1])
            _set_run_font(r, east_asia=font_cn, latin=font_latin, size_pt=size_pt, italic=True)
        elif token.startswith("[") and "](" in token and token.endswith(")"):
            label, url = token[1:-1].split("](", 1)
            r = paragraph.add_run(f"{label} ({url})" if url else label)
            _set_run_font(
                r,
                east_asia=font_cn,
                latin=font_latin,
                size_pt=size_pt,
                color_rgb=(37, 99, 235),
            )
        pos = match.end()

    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        _set_run_font(r, east_asia=font_cn, latin=font_latin, size_pt=size_pt)


def _parse_pipe_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [cell.strip().replace("<br>", "\n") for cell in stripped.split("|")]


def _is_md_table_separator(line: str) -> bool:
    stripped = line.strip()
    if "|" not in stripped:
        return False
    cells = _parse_pipe_row(stripped)
    return bool(cells) and all(bool(re.match(r"^:?-{2,}:?$", c)) for c in cells)


def _shade_paragraph(paragraph: Any, fill_hex: str) -> None:
    _, _, _, OxmlElement, qn, _, _ = _import_docx()
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    pPr.append(shd)


def markdown_to_docx(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    preset: str = "standard_cn",
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 Markdown 文档解析并生成中文排版规范的 Word (.docx) 文件。"""
    docx, _, _, _, _, Pt, _ = _import_docx()
    src, active_guard = _validate_input_file(input_path, guard)
    spec = _resolve_style_spec(preset, None)
    out = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=".docx",
        force=force,
        guard=active_guard,
    )

    md_text, detected_encoding = _read_text_auto(src)
    lines = md_text.splitlines()

    doc = docx.Document()
    body_cn = str(spec["body_font_cn"])
    body_latin = str(spec.get("body_font_latin") or body_cn)
    body_size = float(spec["body_size_pt"])
    line_spacing = float(spec["line_spacing"])
    line_rule = str(spec.get("line_spacing_rule", "multiple"))
    indent_chars = float(spec.get("first_line_indent_chars", 0.0))
    space_before = float(spec.get("space_before_pt", 0.0))
    space_after = float(spec.get("space_after_pt", 6.0))
    body_align = spec.get("align")

    try:
        _set_style_font(doc.styles["Normal"], east_asia=body_cn, latin=body_latin, size_pt=body_size)
    except KeyError:
        pass

    heading_count = 0
    paragraph_count = 0
    list_count = 0
    table_count = 0
    code_block_count = 0

    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # 围栏代码块
        if stripped.startswith("```"):
            code_lines: list[str] = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.left_indent = Pt(12)
            _shade_paragraph(p, "F5F7FA")
            r = p.add_run("\n".join(code_lines))
            _set_run_font(r, east_asia=body_cn, latin="Consolas", size_pt=9.5, color_rgb=(30, 41, 59))
            code_block_count += 1
            continue

        # 分隔线
        if re.match(r"^(?:-{3,}|\*{3,}|_{3,})$", stripped):
            i += 1
            continue

        # ATX 标题
        h_match = re.match(r"^(#{1,6})\s+(.+?)\s*#*$", stripped)
        if h_match:
            level = len(h_match.group(1))
            title_text = h_match.group(2).strip()
            p = doc.add_heading("", level=min(level, 6))
            h_cfg = spec["headings"].get(min(level, 3), spec["headings"][3])
            h_cn = str(h_cfg["font_cn"])
            h_latin = str(h_cfg.get("font_latin") or h_cn)
            h_size = float(h_cfg["size_pt"])
            h_bold = bool(h_cfg.get("bold", True))
            _apply_paragraph_format(
                p,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=float(h_cfg.get("first_line_indent_chars", 0.0)),
                font_size_pt=h_size,
                space_before_pt=float(h_cfg.get("space_before_pt", 10.0)),
                space_after_pt=float(h_cfg.get("space_after_pt", 4.0)),
                align=h_cfg.get("align"),
            )
            r = p.add_run(title_text)
            _set_run_font(r, east_asia=h_cn, latin=h_latin, size_pt=h_size, bold=h_bold)
            heading_count += 1
            i += 1
            continue

        # Markdown 管道表格
        if "|" in stripped and i + 1 < n and _is_md_table_separator(lines[i + 1]):
            header_cells = _parse_pipe_row(lines[i])
            i += 2
            data_rows: list[list[str]] = []
            while i < n and lines[i].strip() and "|" in lines[i]:
                data_rows.append(_parse_pipe_row(lines[i]))
                i += 1
            all_rows = [header_cells] + data_rows
            col_count = max(len(r) for r in all_rows)
            table = doc.add_table(rows=len(all_rows), cols=col_count)
            for r_idx, row_vals in enumerate(all_rows):
                for c_idx in range(col_count):
                    val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                    cell_p = table.cell(r_idx, c_idx).paragraphs[0]
                    cell_p.text = ""
                    run = cell_p.add_run(val)
                    _set_run_font(
                        run,
                        east_asia=body_cn,
                        latin=body_latin,
                        size_pt=float(spec.get("table_font_size_pt", 10.5)),
                        bold=(r_idx == 0),
                    )
            _style_docx_table(
                table,
                font_cn=body_cn,
                font_latin=body_latin,
                font_size_pt=float(spec.get("table_font_size_pt", 10.5)),
            )
            table_count += 1
            continue

        # 无序列表
        ul_match = re.match(r"^(\s*)[-*+]\s+(.+)$", line)
        if ul_match:
            indent_spaces = len(ul_match.group(1).replace("\t", "  "))
            item_text = ul_match.group(2).strip()
            p = doc.add_paragraph(style="List Bullet")
            if indent_spaces >= 2:
                p.paragraph_format.left_indent = Pt(18 * (indent_spaces // 2 + 1))
            _apply_paragraph_format(
                p,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=0.0,
                font_size_pt=body_size,
                space_before_pt=0.0,
                space_after_pt=3.0,
            )
            _add_inline_markdown_runs(
                p, item_text, font_cn=body_cn, font_latin=body_latin, size_pt=body_size
            )
            list_count += 1
            i += 1
            continue

        # 有序列表
        ol_match = re.match(r"^(\s*)\d+[.)]\s+(.+)$", line)
        if ol_match:
            indent_spaces = len(ol_match.group(1).replace("\t", "  "))
            item_text = ol_match.group(2).strip()
            p = doc.add_paragraph(style="List Number")
            if indent_spaces >= 2:
                p.paragraph_format.left_indent = Pt(18 * (indent_spaces // 2 + 1))
            _apply_paragraph_format(
                p,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=0.0,
                font_size_pt=body_size,
                space_before_pt=0.0,
                space_after_pt=3.0,
            )
            _add_inline_markdown_runs(
                p, item_text, font_cn=body_cn, font_latin=body_latin, size_pt=body_size
            )
            list_count += 1
            i += 1
            continue

        # 引用块
        if stripped.startswith(">"):
            quote_lines: list[str] = []
            while i < n and lines[i].strip().startswith(">"):
                quote_lines.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(18)
            _shade_paragraph(p, "F8FAFC")
            _apply_paragraph_format(
                p,
                line_spacing=line_spacing,
                line_spacing_rule=line_rule,
                first_line_indent_chars=0.0,
                font_size_pt=body_size,
                space_before_pt=3.0,
                space_after_pt=6.0,
            )
            r = p.add_run("\n".join(quote_lines))
            _set_run_font(
                r,
                east_asia=body_cn,
                latin=body_latin,
                size_pt=body_size,
                italic=True,
                color_rgb=(71, 85, 105),
            )
            paragraph_count += 1
            continue

        # 普通段落（合并相邻非结构行）
        para_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i]
            nxt_s = nxt.strip()
            if (
                not nxt_s
                or nxt_s.startswith(("#", "```", ">"))
                or re.match(r"^(?:-{3,}|\*{3,}|_{3,})$", nxt_s)
                or re.match(r"^\s*[-*+]\s+", nxt)
                or re.match(r"^\s*\d+[.)]\s+", nxt)
                or ("|" in nxt_s and i + 1 < n and _is_md_table_separator(lines[i + 1]))
            ):
                break
            para_lines.append(nxt_s)
            i += 1

        p = doc.add_paragraph()
        _apply_paragraph_format(
            p,
            line_spacing=line_spacing,
            line_spacing_rule=line_rule,
            first_line_indent_chars=indent_chars,
            font_size_pt=body_size,
            space_before_pt=space_before,
            space_after_pt=space_after,
            align=body_align,
        )
        _add_inline_markdown_runs(
            p,
            " ".join(para_lines),
            font_cn=body_cn,
            font_latin=body_latin,
            size_pt=body_size,
        )
        paragraph_count += 1

    doc.save(str(out))

    summary = (
        f"Markdown 转 Word 完成（预设: {preset}）：{heading_count} 个标题，{paragraph_count} 段正文，"
        f"{list_count} 条列表，{table_count} 个表格，{code_block_count} 个代码块"
    )
    return ActionResult(
        ok=True,
        action="markdown_to_docx",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "preset": preset,
            "detected_encoding": detected_encoding,
            "heading_count": heading_count,
            "paragraph_count": paragraph_count,
            "list_item_count": list_count,
            "table_count": table_count,
            "code_block_count": code_block_count,
        },
    )
