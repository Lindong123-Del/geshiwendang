"""PowerPoint (.pptx) 演示文稿检视、模板套版填充与大纲自动生成引擎。"""

from __future__ import annotations

import json
import re
from collections import Counter
from pathlib import Path
from typing import Any

from gsdoc.security import PathGuard, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
DEFAULT_CN_FONT = "微软雅黑"


def _import_pptx() -> tuple[Any, Any, Any, Any, Any, Any, Any]:
    try:
        import pptx
        from lxml import etree
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        from pptx.enum.text import PP_ALIGN
        from pptx.oxml.ns import qn
        from pptx.util import Inches, Pt
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 python-pptx，无法处理 PowerPoint (.pptx) 文档。请运行: uv pip install python-pptx",
            details={"package": "python-pptx", "install_hint": "uv pip install python-pptx"},
        ) from exc
    return pptx, RGBColor, MSO_SHAPE_TYPE, PP_ALIGN, (Inches, Pt), qn, etree


def _validate_input_file(input_path: str | Path, guard: PathGuard | None, *, label: str = "输入文件") -> tuple[Path, PathGuard]:
    active_guard = guard or PathGuard.unrestricted()
    src = active_guard.check_path(input_path, label=label)
    if not src.exists() or not src.is_file():
        raise GsdocError(f"{label}不存在: {src}", code="INPUT_NOT_FOUND")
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


def _iter_shapes_recursive(shapes: Any, MSO_SHAPE_TYPE: Any) -> list[Any]:
    result: list[Any] = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            result.extend(_iter_shapes_recursive(shape.shapes, MSO_SHAPE_TYPE))
        else:
            result.append(shape)
    return result


def _replace_placeholders_in_paragraph(
    paragraph: Any,
    replacements: dict[str, str],
) -> dict[str, int]:
    """在保留 run 字体与样式的前提下，替换跨 run 拆分的 {{key}} 变量。"""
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


def _replace_placeholders_in_text_frame(
    text_frame: Any,
    replacements: dict[str, str],
) -> dict[str, int]:
    totals: dict[str, int] = {}
    for para in text_frame.paragraphs:
        per = _replace_placeholders_in_paragraph(para, replacements)
        for k, cnt in per.items():
            totals[k] = totals.get(k, 0) + cnt
    return totals


def _collect_placeholders_from_text_frame(text_frame: Any, counter: Counter[str]) -> None:
    for para in text_frame.paragraphs:
        txt = para.text or ""
        if "{{" in txt:
            for match in PLACEHOLDER_RE.finditer(txt):
                counter[match.group(1).strip()] += 1


def _set_pptx_run_font(
    run: Any,
    *,
    east_asia: str = DEFAULT_CN_FONT,
    latin: str | None = None,
    size_pt: float | None = None,
    bold: bool | None = None,
    color_rgb: tuple[int, int, int] | None = None,
) -> None:
    _, RGBColor, _, _, (_, Pt), qn, etree = _import_pptx()
    latin_font = latin or east_asia
    run.font.name = latin_font
    if size_pt is not None:
        run.font.size = Pt(float(size_pt))
    if bold is not None:
        run.font.bold = bool(bold)
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)

    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", east_asia)


def pptx_inspect(
    input_path: str | Path,
    *,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检视 PowerPoint (.pptx) 每页标题、正文文本、表格内容、演讲者备注及 {{变量}} 占位符。"""
    pptx, _, MSO_SHAPE_TYPE, _, _, _, _ = _import_pptx()
    src, _ = _validate_input_file(input_path, guard)

    prs = pptx.Presentation(str(src))
    width_in = round(prs.slide_width / 914400, 2) if prs.slide_width else 0.0
    height_in = round(prs.slide_height / 914400, 2) if prs.slide_height else 0.0

    deck_placeholders: Counter[str] = Counter()
    slides_info: list[dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        slide_placeholders: Counter[str] = Counter()
        title_shape = slide.shapes.title
        title_text = (title_shape.text or "").strip() if title_shape is not None else ""
        title_shape_id = title_shape.shape_id if title_shape is not None else None

        body_texts: list[str] = []
        tables: list[list[list[str]]] = []

        for shape in _iter_shapes_recursive(slide.shapes, MSO_SHAPE_TYPE):
            if shape.has_text_frame:
                _collect_placeholders_from_text_frame(shape.text_frame, slide_placeholders)
                text = (shape.text_frame.text or "").strip()
                if text and shape.shape_id != title_shape_id:
                    body_texts.append(text)
            if shape.has_table:
                tbl_rows: list[list[str]] = []
                for row in shape.table.rows:
                    row_cells: list[str] = []
                    for cell in row.cells:
                        _collect_placeholders_from_text_frame(cell.text_frame, slide_placeholders)
                        row_cells.append((cell.text or "").strip())
                    tbl_rows.append(row_cells)
                tables.append(tbl_rows)

        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            _collect_placeholders_from_text_frame(slide.notes_slide.notes_text_frame, slide_placeholders)
            notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()

        deck_placeholders.update(slide_placeholders)
        layout_name = slide.slide_layout.name if slide.slide_layout else ""
        slides_info.append(
            {
                "index": idx,
                "layout": layout_name,
                "title": title_text,
                "body_texts": body_texts,
                "tables": tables,
                "notes": notes_text,
                "placeholders": sorted(slide_placeholders.keys()),
            }
        )

    all_placeholders = sorted(deck_placeholders.keys())
    summary = (
        f"PPT 检视完成：共 {len(slides_info)} 页幻灯片（{width_in}x{height_in} in），"
        f"发现 {len(all_placeholders)} 个模板变量"
    )
    return ActionResult(
        ok=True,
        action="pptx_inspect",
        inputs=[str(src)],
        input_bytes=file_size(src),
        summary=summary,
        details={
            "slide_count": len(slides_info),
            "slide_width_inches": width_in,
            "slide_height_inches": height_in,
            "placeholders": all_placeholders,
            "placeholder_counts": dict(deck_placeholders),
            "slides": slides_info,
        },
    )


def pptx_fill_template(
    input_path: str | Path,
    replacements: dict[str, str],
    output_path: str | Path | None = None,
    *,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """套版填充 PowerPoint (.pptx) 中文本框、组合形状、表格与备注里的 {{key}} 变量。"""
    pptx, _, MSO_SHAPE_TYPE, _, _, _, _ = _import_pptx()
    src, active_guard = _validate_input_file(input_path, guard)
    out = resolve_output_path(
        src,
        output_path,
        suffix="_filled",
        ext=".pptx",
        force=force,
        guard=active_guard,
    )

    norm_map = _normalize_replacements(replacements)
    prs = pptx.Presentation(str(src))

    replaced_by_key: Counter[str] = Counter()
    locations_count: Counter[str] = Counter()
    remaining_counter: Counter[str] = Counter()

    for slide in prs.slides:
        for shape in _iter_shapes_recursive(slide.shapes, MSO_SHAPE_TYPE):
            if shape.has_text_frame:
                per = _replace_placeholders_in_text_frame(shape.text_frame, norm_map)
                for k, cnt in per.items():
                    replaced_by_key[k] += cnt
                    locations_count["shapes"] += cnt
                _collect_placeholders_from_text_frame(shape.text_frame, remaining_counter)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        per = _replace_placeholders_in_text_frame(cell.text_frame, norm_map)
                        for k, cnt in per.items():
                            replaced_by_key[k] += cnt
                            locations_count["tables"] += cnt
                        _collect_placeholders_from_text_frame(cell.text_frame, remaining_counter)

        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            per = _replace_placeholders_in_text_frame(slide.notes_slide.notes_text_frame, norm_map)
            for k, cnt in per.items():
                replaced_by_key[k] += cnt
                locations_count["notes"] += cnt
            _collect_placeholders_from_text_frame(slide.notes_slide.notes_text_frame, remaining_counter)

    prs.save(str(out))

    remaining = sorted(remaining_counter.keys())
    unused_keys = sorted(k for k in norm_map if k not in replaced_by_key)
    replaced_total = sum(replaced_by_key.values())

    warnings: list[str] = []
    if remaining:
        warnings.append(f"仍有未替换占位符: {', '.join(remaining)}")
    if unused_keys:
        warnings.append(f"以下传入变量未在模板中出现: {', '.join(unused_keys)}")

    summary = f"PPT 模板填充完成：共替换 {replaced_total} 处占位符，剩余未替换变量 {len(remaining)} 个"
    return ActionResult(
        ok=True,
        action="pptx_fill_template",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "slide_count": len(prs.slides),
            "replaced_total": replaced_total,
            "replaced_by_key": dict(replaced_by_key),
            "locations": dict(locations_count),
            "remaining_placeholders": remaining,
            "remaining_counts": dict(remaining_counter),
            "unused_keys": unused_keys,
        },
        warnings=warnings,
    )


def _parse_pipe_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [c.strip() for c in stripped.split("|")]


def _is_table_sep(line: str) -> bool:
    stripped = line.strip()
    if "|" not in stripped:
        return False
    cells = _parse_pipe_row(stripped)
    return bool(cells) and all(bool(re.match(r"^:?-{2,}:?$", c)) for c in cells)


def _parse_outline_spec(raw_text: str, *, prefer_json: bool = False) -> tuple[str, list[dict[str, Any]]]:
    stripped = raw_text.strip()
    if not stripped:
        raise GsdocError("大纲内容为空，无法生成 PPT。", code="EMPTY_OUTLINE")

    # 1. JSON 规格解析
    if prefer_json or stripped.startswith(("{", "[")):
        try:
            payload = json.loads(stripped)
            slides: list[dict[str, Any]] = []
            if isinstance(payload, dict):
                if payload.get("title"):
                    slides.append(
                        {
                            "kind": "cover",
                            "title": str(payload.get("title", "")),
                            "subtitle": str(payload.get("subtitle", "")),
                            "bullets": [],
                            "notes": str(payload.get("notes", "")),
                            "table": None,
                        }
                    )
                for item in payload.get("slides") or []:
                    if not isinstance(item, dict):
                        continue
                    kind = "cover" if item.get("layout") in ("cover", "title") else "content"
                    raw_bullets = item.get("bullets") or item.get("points") or []
                    bullets = [
                        (b if isinstance(b, dict) else {"text": str(b), "level": 0})
                        for b in raw_bullets
                    ]
                    slides.append(
                        {
                            "kind": kind,
                            "title": str(item.get("title", "")),
                            "subtitle": str(item.get("subtitle", "")),
                            "bullets": bullets,
                            "notes": str(item.get("notes", "")),
                            "table": item.get("table"),
                        }
                    )
            elif isinstance(payload, list):
                for idx, item in enumerate(payload):
                    if not isinstance(item, dict):
                        continue
                    kind = "cover" if (item.get("layout") in ("cover", "title") or (idx == 0 and not item.get("bullets") and not item.get("table"))) else "content"
                    raw_bullets = item.get("bullets") or item.get("points") or []
                    bullets = [
                        (b if isinstance(b, dict) else {"text": str(b), "level": 0})
                        for b in raw_bullets
                    ]
                    slides.append(
                        {
                            "kind": kind,
                            "title": str(item.get("title", "")),
                            "subtitle": str(item.get("subtitle", "")),
                            "bullets": bullets,
                            "notes": str(item.get("notes", "")),
                            "table": item.get("table"),
                        }
                    )
            if slides:
                return "json", slides
        except json.JSONDecodeError as exc:
            if prefer_json:
                raise GsdocError(f"JSON 大纲解析失败: {exc}", code="INVALID_JSON") from exc

    # 2. Markdown 大纲解析（# 封面页，## 内容页，- 要点，> 备注，| 表格）
    slides = []
    current: dict[str, Any] | None = None
    lines = raw_text.splitlines()
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        s = line.strip()
        if not s:
            i += 1
            continue

        if re.match(r"^-{3,}$", s):
            i += 1
            continue

        m_h1 = re.match(r"^#\s+(.+?)\s*#*$", s)
        if m_h1:
            current = {
                "kind": "cover",
                "title": m_h1.group(1).strip(),
                "subtitle": "",
                "bullets": [],
                "notes": "",
                "table": None,
            }
            slides.append(current)
            i += 1
            continue

        m_h2 = re.match(r"^##\s+(.+?)\s*#*$", s)
        if m_h2:
            current = {
                "kind": "content",
                "title": m_h2.group(1).strip(),
                "subtitle": "",
                "bullets": [],
                "notes": "",
                "table": None,
            }
            slides.append(current)
            i += 1
            continue

        if current is None:
            current = {
                "kind": "content",
                "title": s.lstrip("#").strip(),
                "subtitle": "",
                "bullets": [],
                "notes": "",
                "table": None,
            }
            slides.append(current)
            i += 1
            continue

        # 演讲者备注
        if s.startswith(">"):
            note_line = re.sub(r"^>\s?", "", s)
            current["notes"] = (current["notes"] + "\n" + note_line).strip() if current["notes"] else note_line
            i += 1
            continue

        # 三级标题作为加粗子要点
        m_h3 = re.match(r"^###+\s+(.+?)\s*#*$", s)
        if m_h3:
            current["bullets"].append({"text": m_h3.group(1).strip(), "level": 0, "bold": True})
            i += 1
            continue

        # Markdown 表格
        if "|" in s and i + 1 < n and _is_table_sep(lines[i + 1]):
            header = _parse_pipe_row(lines[i])
            i += 2
            tbl_rows = [header]
            while i < n and lines[i].strip() and "|" in lines[i]:
                tbl_rows.append(_parse_pipe_row(lines[i]))
                i += 1
            current["table"] = tbl_rows
            continue

        # 列表项
        m_bullet = re.match(r"^(\s*)(?:[-*+]|\d+[.)])\s+(.+)$", line)
        if m_bullet:
            spaces = len(m_bullet.group(1).replace("\t", "  "))
            level = 1 if spaces >= 2 else 0
            current["bullets"].append({"text": m_bullet.group(2).strip(), "level": level})
            i += 1
            continue

        # 普通文本：在封面页作为副标题，在内容页作为要点
        if current["kind"] == "cover":
            current["subtitle"] = (current["subtitle"] + "\n" + s).strip() if current["subtitle"] else s
        else:
            current["bullets"].append({"text": s, "level": 0})
        i += 1

    if not slides:
        raise GsdocError("未能从大纲中解析出任何幻灯片页面。", code="EMPTY_OUTLINE")
    return "markdown", slides


def _clear_presentation_slides(prs: Any, qn: Any) -> None:
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = getattr(sldId, "rId", None) or sldId.get(qn("r:id"))
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def _pick_layout(prs: Any, kind: str) -> Any:
    layouts = list(prs.slide_layouts)
    if not layouts:
        raise GsdocError("PPT 模板不包含任何母版版式。", code="INVALID_TEMPLATE")
    if kind == "cover":
        for ly in layouts:
            name = (ly.name or "").lower()
            if "title slide" in name or "标题幻灯片" in name or "cover" in name:
                return ly
        return layouts[0]
    for ly in layouts:
        name = (ly.name or "").lower()
        if "title and content" in name or "标题和内容" in name or "content" in name:
            return ly
    return layouts[1] if len(layouts) > 1 else layouts[0]


def _find_body_placeholder(slide: Any, title_shape: Any) -> Any | None:
    title_id = title_shape.shape_id if title_shape is not None else None
    for ph in slide.placeholders:
        if ph.shape_id == title_id:
            continue
        if ph.has_text_frame:
            return ph
    return None


def pptx_from_outline(
    outline_source: str | Path,
    output_path: str | Path | None = None,
    *,
    template_path: str | Path | None = None,
    is_raw_text: bool = False,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """从 Markdown 或 JSON 大纲生成规范化中文 PPT（可选继承 template_path 的母版与版式）。"""
    pptx, RGBColor, _, PP_ALIGN, (Inches, Pt), qn, _ = _import_pptx()
    active_guard = guard or PathGuard.unrestricted()

    inputs: list[str] = []
    in_bytes = 0
    prefer_json = False

    if is_raw_text:
        raw_text = str(outline_source)
        anchor = Path(template_path).parent / "outline.md" if template_path else Path.cwd() / "presentation.md"
        out = resolve_output_path(
            anchor,
            output_path,
            suffix="",
            ext=".pptx",
            force=force,
            guard=active_guard,
        )
    else:
        src, active_guard = _validate_input_file(outline_source, active_guard, label="大纲文件")
        raw_text, _ = _read_text_auto(src)
        prefer_json = src.suffix.lower() == ".json"
        inputs.append(str(src))
        in_bytes += file_size(src)
        out = resolve_output_path(
            src,
            output_path,
            suffix="",
            ext=".pptx",
            force=force,
            guard=active_guard,
        )

    used_template = False
    if template_path is not None and str(template_path).strip():
        tpl_path, active_guard = _validate_input_file(template_path, active_guard, label="PPT 模板文件")
        prs = pptx.Presentation(str(tpl_path))
        _clear_presentation_slides(prs, qn)
        used_template = True
        inputs.append(str(tpl_path))
        in_bytes += file_size(tpl_path)
    else:
        prs = pptx.Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    source_format, slide_specs = _parse_outline_spec(raw_text, prefer_json=prefer_json)

    for spec in slide_specs:
        kind = spec.get("kind", "content")
        layout = _pick_layout(prs, kind)
        slide = prs.slides.add_slide(layout)

        title_text = str(spec.get("title") or "").strip()
        subtitle_text = str(spec.get("subtitle") or "").strip()
        bullets: list[dict[str, Any]] = spec.get("bullets") or []
        table_data: list[list[str]] | None = spec.get("table")
        notes_text = str(spec.get("notes") or "").strip()

        title_shape = slide.shapes.title
        if title_text:
            if title_shape is not None and title_shape.has_text_frame:
                tf = title_shape.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = title_text
                if not used_template:
                    _set_pptx_run_font(
                        run,
                        east_asia=DEFAULT_CN_FONT,
                        size_pt=40.0 if kind == "cover" else 28.0,
                        bold=True,
                        color_rgb=(30, 41, 59),
                    )
                else:
                    _set_pptx_run_font(run, east_asia=DEFAULT_CN_FONT)
            else:
                tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(11.7), Inches(1.0))
                p = tb.text_frame.paragraphs[0]
                run = p.add_run()
                run.text = title_text
                _set_pptx_run_font(
                    run,
                    east_asia=DEFAULT_CN_FONT,
                    size_pt=36.0 if kind == "cover" else 26.0,
                    bold=True,
                    color_rgb=(30, 41, 59),
                )

        if kind == "cover":
            if subtitle_text:
                sub_ph = _find_body_placeholder(slide, title_shape)
                if sub_ph is not None:
                    tf = sub_ph.text_frame
                    tf.clear()
                    for idx, line in enumerate(subtitle_text.splitlines()):
                        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                        run = p.add_run()
                        run.text = line
                        if not used_template:
                            _set_pptx_run_font(
                                run,
                                east_asia=DEFAULT_CN_FONT,
                                size_pt=20.0,
                                color_rgb=(71, 85, 105),
                            )
                        else:
                            _set_pptx_run_font(run, east_asia=DEFAULT_CN_FONT)
                else:
                    tb = slide.shapes.add_textbox(Inches(1.0), Inches(4.2), Inches(11.3), Inches(1.5))
                    tf = tb.text_frame
                    tf.word_wrap = True
                    p = tf.paragraphs[0]
                    p.alignment = PP_ALIGN.CENTER
                    run = p.add_run()
                    run.text = subtitle_text
                    _set_pptx_run_font(
                        run,
                        east_asia=DEFAULT_CN_FONT,
                        size_pt=20.0,
                        color_rgb=(71, 85, 105),
                    )
        else:
            if bullets:
                body_ph = _find_body_placeholder(slide, title_shape)
                if body_ph is not None:
                    tf = body_ph.text_frame
                    tf.clear()
                else:
                    tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(11.7), Inches(4.8))
                    tf = tb.text_frame
                tf.word_wrap = True
                for b_idx, item in enumerate(bullets):
                    p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
                    lvl = int(item.get("level", 0))
                    p.level = max(0, min(lvl, 4))
                    p.space_after = Pt(8)
                    run = p.add_run()
                    run.text = str(item.get("text", ""))
                    if not used_template:
                        _set_pptx_run_font(
                            run,
                            east_asia=DEFAULT_CN_FONT,
                            size_pt=18.0 if lvl == 0 else 15.0,
                            bold=bool(item.get("bold", False)),
                            color_rgb=(51, 65, 85),
                        )
                    else:
                        _set_pptx_run_font(
                            run,
                            east_asia=DEFAULT_CN_FONT,
                            bold=True if item.get("bold") else None,
                        )

            if table_data and len(table_data) > 0:
                rows_n = len(table_data)
                cols_n = max(len(r) for r in table_data)
                if cols_n > 0:
                    top_in = 4.2 if bullets else 1.8
                    height_in = min(0.55 * rows_n, 4.8 if not bullets else 2.8)
                    tbl_shape = slide.shapes.add_table(
                        rows_n, cols_n, Inches(0.8), Inches(top_in), Inches(11.7), Inches(height_in)
                    )
                    tbl = tbl_shape.table
                    for r_idx, row_vals in enumerate(table_data):
                        for c_idx in range(cols_n):
                            cell = tbl.cell(r_idx, c_idx)
                            val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
                            cell.text = ""
                            p = cell.text_frame.paragraphs[0]
                            run = p.add_run()
                            run.text = val
                            _set_pptx_run_font(
                                run,
                                east_asia=DEFAULT_CN_FONT,
                                size_pt=14.0 if r_idx == 0 else 13.0,
                                bold=(r_idx == 0),
                                color_rgb=(30, 41, 59),
                            )
                            if r_idx == 0:
                                cell.fill.solid()
                                cell.fill.fore_color.rgb = RGBColor(237, 242, 247)

        if notes_text:
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = notes_text

    prs.save(str(out))

    summary = (
        f"PPT 生成完成（来源格式: {source_format}）：共 {len(slide_specs)} 页"
        + ("，已继承自定义模板版式" if used_template else "，采用默认 16:9 现代中文排版")
    )
    return ActionResult(
        ok=True,
        action="pptx_from_outline",
        inputs=inputs,
        outputs=[str(out)],
        input_bytes=in_bytes,
        output_bytes=file_size(out),
        summary=summary,
        details={
            "slide_count": len(slide_specs),
            "source_format": source_format,
            "used_template": used_template,
            "is_raw_text": is_raw_text,
        },
    )
