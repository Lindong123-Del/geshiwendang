"""PDF 引擎单元测试（常驻运行）与真实中文 PDF 端到端测试（CI 全量运行）。"""

from __future__ import annotations

import io
import sys
from pathlib import Path

import pytest
from PIL import Image

from gsdoc.core.pdf_convert import pdf_convert
from gsdoc.core.pdf_ops import (
    parse_page_spec,
    pdf_compress,
    pdf_extract_pages,
    pdf_inspect,
    pdf_merge,
    pdf_protect,
    pdf_rotate,
    pdf_split,
    pdf_to_images,
)
from gsdoc.types import EngineMissingError, GsdocError
from tests.conftest import HAS_DOCX, HAS_FITZ, HAS_OPENPYXL, HAS_PIKEPDF

# ---------------------------------------------------------------------------
# 常驻单元测试（无需 PyMuPDF / pikepdf，本地与 CI 均 100% 运行）
# ---------------------------------------------------------------------------


def test_parse_page_spec_valid_and_chinese_punctuation() -> None:
    assert parse_page_spec("1", 5) == [0]
    assert parse_page_spec("1-3,5,7-9", 10) == [0, 1, 2, 4, 6, 7, 8]
    # 支持中文逗号、顿号、波浪号与破折号
    assert parse_page_spec("1~3，5、7—9", 10) == [0, 1, 2, 4, 6, 7, 8]
    assert parse_page_spec("2–4", 5) == [1, 2, 3]
    assert parse_page_spec("all", 4) == [0, 1, 2, 3]
    assert parse_page_spec("*", 3) == [0, 1, 2]
    assert parse_page_spec("3-end", 5) == [2, 3, 4]
    # 自动去重并升序排列
    assert parse_page_spec("5, 2-3, 2, 5", 6) == [1, 2, 4]


@pytest.mark.parametrize(
    ("spec", "total"),
    [
        ("", 5),
        ("   ", 5),
        ("1", 0),
        ("0", 5),
        ("6", 5),
        ("4-2", 5),
        ("1-6", 5),
        ("1,", 5),
        ("1-2-3", 5),
        ("abc", 5),
    ],
)
def test_parse_page_spec_invalid_raises(spec: str, total: int) -> None:
    with pytest.raises(ValueError):
        parse_page_spec(spec, total)


def test_engine_missing_error_behavior(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    dummy_pdf = tmp_path / "样本文档.pdf"
    dummy_pdf.write_bytes(b"%PDF-1.4\n%%EOF\n")
    dummy_pdf2 = tmp_path / "样本文档2.pdf"
    dummy_pdf2.write_bytes(b"%PDF-1.4\n%%EOF\n")

    # 模拟缺失 fitz 时 pdf_inspect 抛出 EngineMissingError
    monkeypatch.setitem(sys.modules, "fitz", None)
    with pytest.raises(EngineMissingError) as exc_fitz:
        pdf_inspect(dummy_pdf)
    assert exc_fitz.value.code == "ENGINE_MISSING"
    assert exc_fitz.value.details.get("engine") == "pymupdf"

    # 模拟缺失 pikepdf 时 pdf_merge 抛出 EngineMissingError
    monkeypatch.setitem(sys.modules, "pikepdf", None)
    with pytest.raises(EngineMissingError) as exc_pike:
        pdf_merge([dummy_pdf, dummy_pdf2])
    assert exc_pike.value.code == "ENGINE_MISSING"
    assert exc_pike.value.details.get("engine") == "pikepdf"

    # 未配置 VLM 时 pdf_convert(mode="vlm") 提前抛出 EngineMissingError
    with pytest.raises(EngineMissingError) as exc_vlm:
        pdf_convert(dummy_pdf, to="md", mode="vlm")
    assert exc_vlm.value.code == "ENGINE_MISSING"
    assert exc_vlm.value.details.get("engine") == "vlm_byok"

    # 模拟 MinerU 未安装时 pdf_convert(mode="mineru") 抛出 EngineMissingError
    monkeypatch.setattr(
        sys.modules["gsdoc.core.pdf_convert"],
        "detect_engines",
        lambda: {"mineru": {"available": False, "path": None}},
    )
    with pytest.raises(EngineMissingError) as exc_mineru:
        pdf_convert(dummy_pdf, to="md", mode="mineru")
    assert exc_mineru.value.code == "ENGINE_MISSING"
    assert exc_mineru.value.details.get("engine") == "mineru"


# ---------------------------------------------------------------------------
# 真实中文 PDF 夹具与全链路端到端测试（需 PyMuPDF / pikepdf，CI 100% 运行）
# ---------------------------------------------------------------------------


def _make_high_res_png_bytes(width: int = 1000, height: int = 750) -> bytes:
    """使用 Pillow 生成高分辨率纹理 PNG，供 PDF 多档位压缩测试。"""
    im = Image.effect_noise((width, height), 40.0).convert("RGB")
    buf = io.BytesIO()
    im.save(buf, format="PNG", compress_level=1)
    return buf.getvalue()


def _create_rich_chinese_pdf(target: Path, *, include_image: bool = True, deflate: bool = False) -> Path:
    import fitz  # type: ignore[import-not-found]

    doc = fitz.open()

    # 第 1 页：中文标题 + 正文 + 规整边框中文表格 + 可选高分辨率插图
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((72, 72), "2026年度运营分析报告", fontsize=20, fontname="china-s")
    p1.insert_text(
        (72, 110),
        "本报告汇总各业务部门季度预算执行情况，用于测试中文文本与表格提取。",
        fontsize=11,
        fontname="china-s",
    )

    # 绘制 4 行 x 3 列带清晰网格线的中文表格
    table_rows = [
        ["业务部门", "季度预算", "实际支出"],
        ["研发中心", "120万元", "108万元"],
        ["市场拓展部", "80万元", "76万元"],
        ["客户运营部", "60万元", "58万元"],
    ]
    x_cols = [72.0, 220.0, 360.0, 500.0]
    y_rows = [140.0, 175.0, 210.0, 245.0, 280.0]
    for y in y_rows:
        p1.draw_line((x_cols[0], y), (x_cols[-1], y), color=(0, 0, 0), width=1.0)
    for x in x_cols:
        p1.draw_line((x, y_rows[0]), (x, y_rows[-1]), color=(0, 0, 0), width=1.0)

    for r_idx, row in enumerate(table_rows):
        for c_idx, cell_text in enumerate(row):
            p1.insert_text(
                (x_cols[c_idx] + 10, y_rows[r_idx] + 22),
                cell_text,
                fontsize=11,
                fontname="china-s",
            )

    if include_image:
        png_bytes = _make_high_res_png_bytes(1000, 750)
        # 将 1000x750 高分辨率图片放入 4in x 3in 区域（250 DPI），压缩时会被明显降采样重编码
        p1.insert_image(fitz.Rect(72, 330, 360, 546), stream=png_bytes)

    # 第 2 页：章节标题与段落
    p2 = doc.new_page(width=595, height=842)
    p2.insert_text((72, 72), "第二章 区域市场洞察", fontsize=16, fontname="china-s")
    p2.insert_text(
        (72, 115),
        "华东与华南地区客户续约率达到百分之九十四，政企大客户交付周期明显缩短。",
        fontsize=11,
        fontname="china-s",
    )

    # 第 3 页：结论页
    p3 = doc.new_page(width=595, height=842)
    p3.insert_text((72, 72), "第三章 行动计划与总结", fontsize=16, fontname="china-s")
    p3.insert_text(
        (72, 115),
        "下一阶段将持续优化本地文档自动化工具链，实现零乱码中文处理。",
        fontsize=11,
        fontname="china-s",
    )

    doc.save(str(target), deflate=deflate)
    doc.close()
    return target


def _create_short_chinese_pdf(target: Path, label: str) -> Path:
    import fitz  # type: ignore[import-not-found]

    doc = fitz.open()
    for i in range(1, 3):
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 90), f"{label} - 第 {i} 页内容", fontsize=13, fontname="china-s")
    doc.save(str(target))
    doc.close()
    return target


@pytest.mark.skipif(not HAS_FITZ, reason="需要 PyMuPDF (fitz)")
def test_pdf_inspect_and_to_images_e2e(tmp_path: Path) -> None:
    src = _create_rich_chinese_pdf(tmp_path / "运营分析.pdf", include_image=True)

    info = pdf_inspect(src)
    assert info.ok is True
    assert info.details["page_count"] == 3
    assert info.details["is_encrypted"] is False
    assert info.details["needs_password"] is False
    assert info.details["likely_scanned"] is False
    assert info.details["total_text_chars"] > 60
    assert info.details["total_images"] >= 1

    img_res = pdf_to_images(src, output_dir=tmp_path / "rendered_pngs", dpi=100, fmt="png", pages="1-2")
    assert img_res.ok is True
    assert len(img_res.outputs) == 2
    assert img_res.details["rendered_pages"] == [1, 2]
    for out_str in img_res.outputs:
        img_path = Path(out_str)
        assert img_path.is_file()
        assert img_path.stat().st_size > 1000
        with Image.open(img_path) as im:
            assert im.format == "PNG"
            assert im.width > 500 and im.height > 700


@pytest.mark.skipif(not (HAS_FITZ and HAS_PIKEPDF), reason="需要 PyMuPDF 与 pikepdf")
def test_pdf_compress_all_levels_e2e(tmp_path: Path) -> None:
    import fitz  # type: ignore[import-not-found]

    src = _create_rich_chinese_pdf(tmp_path / "高清图文报告.pdf", include_image=True, deflate=False)
    orig_size = src.stat().st_size
    assert orig_size > 100_000

    # lossless: 输出绝不大于原文件且可读
    res_lossless = pdf_compress(src, level="lossless")
    assert res_lossless.ok is True
    assert res_lossless.output_bytes <= orig_size
    out_l = Path(res_lossless.outputs[0])
    doc_l = fitz.open(str(out_l))
    assert doc_l.page_count == 3
    doc_l.close()

    # balanced: 图片降采样 + JPEG 重编码，体积显著缩小
    res_balanced = pdf_compress(src, level="balanced")
    assert res_balanced.ok is True
    assert res_balanced.output_bytes < orig_size
    out_b = Path(res_balanced.outputs[0])
    doc_b = fitz.open(str(out_b))
    assert doc_b.page_count == 3
    assert "研发中心" in doc_b.load_page(0).get_text("text")
    doc_b.close()

    # extreme: 体积进一步显著缩小且可读
    res_extreme = pdf_compress(src, level="extreme")
    assert res_extreme.ok is True
    assert res_extreme.output_bytes < orig_size
    out_e = Path(res_extreme.outputs[0])
    doc_e = fitz.open(str(out_e))
    assert doc_e.page_count == 3
    doc_e.close()


@pytest.mark.skipif(not (HAS_FITZ and HAS_PIKEPDF), reason="需要 PyMuPDF 与 pikepdf")
def test_pdf_merge_split_extract_rotate_protect_e2e(tmp_path: Path) -> None:
    import fitz  # type: ignore[import-not-found]

    pdf_a = _create_rich_chinese_pdf(tmp_path / "报告A.pdf", include_image=False)
    pdf_b = _create_short_chinese_pdf(tmp_path / "附件B.pdf", "附录文件")

    # 1. merge (3 + 2 = 5 页)
    merged = pdf_merge([pdf_a, pdf_b], output_path=tmp_path / "合并总稿.pdf")
    assert merged.ok is True
    assert merged.details["total_pages"] == 5
    merged_path = Path(merged.outputs[0])
    assert merged_path.is_file()

    # 2. split (ranges)
    split_ranges = pdf_split(merged_path, output_dir=tmp_path / "split_ranges", ranges="1-2;3-5")
    assert split_ranges.ok is True
    assert len(split_ranges.outputs) == 2
    assert [p["page_count"] for p in split_ranges.details["parts"]] == [2, 3]

    # 3. split (chunk_size)
    split_chunk = pdf_split(merged_path, output_dir=tmp_path / "split_chunk", chunk_size=2)
    assert split_chunk.ok is True
    assert [p["page_count"] for p in split_chunk.details["parts"]] == [2, 2, 1]

    # 4. extract_pages
    extracted = pdf_extract_pages(merged_path, pages="1,4", output_path=tmp_path / "提取页.pdf")
    assert extracted.ok is True
    assert extracted.details["extracted_pages"] == [1, 4]
    doc_ext = fitz.open(extracted.outputs[0])
    try:
        assert doc_ext.page_count == 2
        assert "运营分析报告" in doc_ext.load_page(0).get_text("text")
        assert "附录文件" in doc_ext.load_page(1).get_text("text")
    finally:
        doc_ext.close()

    # 5. rotate (仅旋转第 2 页 90°)
    rotated = pdf_rotate(pdf_a, angle=90, pages="2", output_path=tmp_path / "旋转后.pdf")
    assert rotated.ok is True
    assert rotated.details["rotated_pages"] == [2]
    doc_rot = fitz.open(rotated.outputs[0])
    try:
        assert doc_rot.load_page(0).rotation == 0
        assert doc_rot.load_page(1).rotation == 90
        assert doc_rot.load_page(2).rotation == 0
    finally:
        doc_rot.close()

    # 6. protect: encrypt -> inspect -> wrong password -> decrypt
    encrypted = pdf_protect(
        pdf_a,
        output_path=tmp_path / "加密版.pdf",
        mode="encrypt",
        user_password="Gsdoc#2026",
    )
    assert encrypted.ok is True
    enc_path = Path(encrypted.outputs[0])

    enc_inspect = pdf_inspect(enc_path)
    assert enc_inspect.ok is True
    assert enc_inspect.details["is_encrypted"] is True
    assert enc_inspect.details["needs_password"] is True

    with pytest.raises(GsdocError) as bad_pw:
        pdf_protect(enc_path, mode="decrypt", decrypt_password="wrong-password")
    assert bad_pw.value.code == "INVALID_PASSWORD"

    decrypted = pdf_protect(
        enc_path,
        output_path=tmp_path / "解密版.pdf",
        mode="decrypt",
        decrypt_password="Gsdoc#2026",
    )
    assert decrypted.ok is True
    dec_inspect = pdf_inspect(decrypted.outputs[0])
    assert dec_inspect.details["needs_password"] is False
    assert dec_inspect.details["page_count"] == 3


@pytest.mark.skipif(
    not (HAS_FITZ and HAS_DOCX and HAS_OPENPYXL),
    reason="需要 PyMuPDF、python-docx 与 openpyxl 执行 pdf_convert 全格式测试",
)
def test_pdf_convert_md_docx_xlsx_txt_chinese_no_mojibake(tmp_path: Path) -> None:
    import docx  # type: ignore[import-not-found]
    import openpyxl  # type: ignore[import-not-found]

    src = _create_rich_chinese_pdf(tmp_path / "财务表格报告.pdf", include_image=False)

    # 1. PDF -> Markdown
    res_md = pdf_convert(src, to="md", mode="fast")
    assert res_md.ok is True
    md_text = Path(res_md.outputs[0]).read_text(encoding="utf-8")
    assert "2026年度运营分析报告" in md_text
    assert "研发中心" in md_text
    assert "108万元" in md_text
    assert "区域市场洞察" in md_text

    # 2. PDF -> TXT
    res_txt = pdf_convert(src, to="txt", mode="fast")
    assert res_txt.ok is True
    txt_text = Path(res_txt.outputs[0]).read_text(encoding="utf-8")
    assert "研发中心" in txt_text
    assert "客户运营部" in txt_text
    assert "零乱码中文处理" in txt_text

    # 3. PDF -> DOCX
    res_docx = pdf_convert(src, to="docx", mode="fast")
    assert res_docx.ok is True
    out_docx = Path(res_docx.outputs[0])
    d = docx.Document(str(out_docx))
    all_docx_text = "\n".join(p.text for p in d.paragraphs)
    for tbl in d.tables:
        for row in tbl.rows:
            all_docx_text += "\n" + "\t".join(c.text for c in row.cells)
    assert "2026年度运营分析报告" in all_docx_text
    assert "研发中心" in all_docx_text
    assert "120万元" in all_docx_text

    # 4. PDF -> XLSX（校验中文表格单元格零乱码）
    res_xlsx = pdf_convert(src, to="xlsx", mode="fast")
    assert res_xlsx.ok is True
    out_xlsx = Path(res_xlsx.outputs[0])
    wb = openpyxl.load_workbook(str(out_xlsx), data_only=True)
    try:
        all_cells: list[str] = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for val in row:
                    if val is not None:
                        all_cells.append(str(val))
        joined = " | ".join(all_cells)
        assert "业务部门" in joined
        assert "季度预算" in joined
        assert "实际支出" in joined
        assert "研发中心" in joined
        assert "108万元" in joined
        assert "客户运营部" in joined
    finally:
        wb.close()
