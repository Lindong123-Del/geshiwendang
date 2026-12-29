"""水印检测与清理端到端测试（DOCX 全量常驻运行；PDF 引擎测试按需在 CI 全量执行）。"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest
from PIL import Image

from gsdoc.core.watermark import remove_docx_watermark, remove_pdf_watermark, remove_watermark
from gsdoc.security import PathGuard
from gsdoc.types import GsdocError, SecurityError
from tests.conftest import HAS_FITZ, build_watermarked_docx


def _read_docx_member_text(docx_path: Path, member: str) -> str:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return zf.read(member).decode("utf-8")


# ---------------------------------------------------------------------------
# DOCX 水印测试（纯 stdlib ZIP/XML，本地与 CI 均 100% 运行）
# ---------------------------------------------------------------------------


def test_docx_watermark_dry_run_preview_and_apply_preserves_chinese_body(tmp_path: Path) -> None:
    src = build_watermarked_docx(
        tmp_path / "合同草案.docx",
        body_paragraphs=[
            "技术开发与服务合同",
            "甲方：星河科技有限公司",
            "乙方：蓝海智能数据有限公司",
            "合同总价款为人民币 368,000 元整，所有中文内容必须完好保留。",
        ],
        watermark_text="内部机密 严禁外传",
        header_normal_text="星河科技·正式合同页眉",
        include_background=True,
    )
    orig_bytes = src.read_bytes()

    # Step 1: 默认 dry_run=True 预检
    preview = remove_watermark(src)
    assert preview.ok is True
    assert preview.action == "remove_docx_watermark"
    assert preview.outputs == []
    assert preview.details["dry_run"] is True
    assert preview.details["candidate_count"] == 2

    kinds = {c["kind"] for c in preview.details["candidates"]}
    assert kinds == {"header_watermark", "background"}

    hdr_cand = next(c for c in preview.details["candidates"] if c["kind"] == "header_watermark")
    assert "内部机密 严禁外传" in hdr_cand["watermark_text"]
    assert "v_textpath" in hdr_cand["reasons"]
    assert "shape_marker:powerpluswatermarkobject" in hdr_cand["reasons"]

    # 原文件绝未被修改
    assert src.read_bytes() == orig_bytes

    # Step 2: dry_run=False 实际清理
    cleaned = remove_watermark(src, dry_run=False)
    assert cleaned.ok is True
    assert cleaned.details["dry_run"] is False
    assert cleaned.details["removed_count"] == 2
    assert len(cleaned.outputs) == 1

    out_path = Path(cleaned.outputs[0])
    assert out_path.is_file()
    assert out_path != src
    assert out_path.name == "合同草案_nowm.docx"

    # 验证输出仍是合法 ZIP/XML 且水印和背景均已彻底移除
    doc_xml = _read_docx_member_text(out_path, "word/document.xml")
    hdr_xml = _read_docx_member_text(out_path, "word/header1.xml")

    ET.fromstring(doc_xml.encode("utf-8"))
    ET.fromstring(hdr_xml.encode("utf-8"))

    assert "PowerPlusWaterMarkObject" not in hdr_xml
    assert "内部机密 严禁外传" not in hdr_xml
    assert "background" not in doc_xml.lower()

    # 中文正文与正常页眉完好无损
    assert "技术开发与服务合同" in doc_xml
    assert "甲方：星河科技有限公司" in doc_xml
    assert "乙方：蓝海智能数据有限公司" in doc_xml
    assert "368,000" in doc_xml
    assert "星河科技·正式合同页眉" in hdr_xml

    # 原始文件仍与执行前字节完全一致
    assert src.read_bytes() == orig_bytes

    # 再次对清理后的文件预检，应当 0 候选
    recheck = remove_docx_watermark(out_path, dry_run=True)
    assert recheck.ok is True
    assert recheck.details["candidate_count"] == 0


def test_docx_watermark_sdt_gallery_and_keywords(tmp_path: Path) -> None:
    src = build_watermarked_docx(
        tmp_path / "受控规范.docx",
        watermark_text="草稿版本",
        include_background=False,
        include_sdt_watermark=True,
    )
    preview = remove_docx_watermark(src, dry_run=True, keywords=["草稿"])
    assert preview.ok is True
    assert preview.details["candidate_count"] == 2

    all_reasons = [r for c in preview.details["candidates"] for r in c["reasons"]]
    assert "sdt_watermarks_gallery" in all_reasons
    assert any(r.startswith("keyword_match:") for r in all_reasons)

    res = remove_docx_watermark(src, dry_run=False, keywords=["草稿"])
    out_path = Path(res.outputs[0])
    hdr_xml = _read_docx_member_text(out_path, "word/header1.xml")
    assert "受控副本水印" not in hdr_xml
    assert "草稿版本" not in hdr_xml


def test_docx_watermark_invalid_file_and_guard(tmp_path: Path) -> None:
    bad_docx = tmp_path / "伪造.docx"
    bad_docx.write_text("not a zip", encoding="utf-8")
    with pytest.raises(GsdocError) as exc_info:
        remove_docx_watermark(bad_docx, dry_run=True)
    assert exc_info.value.code == "INVALID_DOCX"

    txt_file = tmp_path / "note.txt"
    txt_file.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError, match="仅支持"):
        remove_watermark(txt_file)

    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = build_watermarked_docx(tmp_path / "outside.docx")
    guard = PathGuard([allowed], enforce=True)
    with pytest.raises(SecurityError):
        remove_watermark(outside, dry_run=True, guard=guard)


# ---------------------------------------------------------------------------
# PDF 水印测试（需 PyMuPDF，在 CI 中 100% 端到端执行）
# ---------------------------------------------------------------------------


def _build_watermarked_pdf(target: Path) -> Path:
    import fitz  # type: ignore[import-not-found]

    # 生成一个会在每页重复出现的小型印章/Logo 水印图片
    img = Image.new("RGB", (120, 60), color=(210, 220, 235))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    wm_img_bytes = buf.getvalue()

    doc = fitz.open()
    for page_no in range(1, 4):
        page = doc.new_page(width=595, height=842)
        # 顶部安全区写入中文正文（避免与底部斜向水印 bbox 重叠）
        page.insert_text(
            (72, 90),
            f"第 {page_no} 页：年度财务审计正式报告正文",
            fontsize=13,
            fontname="china-s",
            color=(0.05, 0.05, 0.05),
        )
        page.insert_text(
            (72, 130),
            f"核心数据核对编号 CN-2026-00{page_no}，正文须在去水印后完整保留。",
            fontsize=11,
            fontname="china-s",
            color=(0.1, 0.1, 0.1),
        )
        # 下半区放置 45° 斜向大号浅色中文水印（跨 3 页重复）
        pivot = fitz.Point(180, 560)
        page.insert_text(
            pivot,
            "内部机密 仅供审阅",
            fontsize=34,
            fontname="china-s",
            color=(0.82, 0.82, 0.82),
            morph=(pivot, fitz.Matrix(45)),
        )
        # 底部重复图片 XObject 水印
        page.insert_image(fitz.Rect(420, 740, 540, 800), stream=wm_img_bytes)
        # 附加 Stamp 注释水印
        annot = page.add_stamp_annot(fitz.Rect(72, 740, 220, 790), stamp=0)
        annot.set_info(content="DRAFT-WATERMARK")
        annot.update()

    doc.save(str(target))
    doc.close()
    return target


@pytest.mark.skipif(not HAS_FITZ, reason="需要 PyMuPDF (fitz) 执行真实 PDF 水印测试")
def test_pdf_watermark_preview_and_apply_e2e(tmp_path: Path) -> None:
    import fitz  # type: ignore[import-not-found]

    src = _build_watermarked_pdf(tmp_path / "审计报告_含水印.pdf")
    orig_bytes = src.read_bytes()

    # Step 1: 预检（dry_run=True）
    preview = remove_watermark(src, dry_run=True, keywords=["内部机密", "DRAFT-WATERMARK"])
    assert preview.ok is True
    assert preview.action == "remove_pdf_watermark"
    assert preview.outputs == []
    assert preview.details["dry_run"] is True
    assert preview.details["total_pages"] == 3
    assert preview.details["candidate_count"] >= 4

    kinds = {c["kind"] for c in preview.details["candidates"]}
    assert "text" in kinds
    assert "annotation" in kinds
    assert "image_xobject" in kinds
    assert src.read_bytes() == orig_bytes

    # Step 2: 实际清理（dry_run=False）
    cleaned = remove_pdf_watermark(
        src,
        dry_run=False,
        keywords=["内部机密", "DRAFT-WATERMARK"],
    )
    assert cleaned.ok is True
    assert cleaned.details["dry_run"] is False
    assert len(cleaned.outputs) == 1
    out_path = Path(cleaned.outputs[0])
    assert out_path.is_file()
    assert out_path.name == "审计报告_含水印_nowm.pdf"
    assert cleaned.details["removed"]["annotations"] == 3
    assert cleaned.details["removed"]["text_spans"] >= 3
    assert cleaned.details["removed"]["image_xobjects"] >= 3

    # 验证清理后 PDF 可正常读取，水印文本与注释已清除，中文正文完整保留
    doc = fitz.open(str(out_path))
    try:
        assert doc.page_count == 3
        for idx in range(3):
            page = doc.load_page(idx)
            text = page.get_text("text")
            assert f"第 {idx + 1} 页：年度财务审计正式报告正文" in text
            assert f"CN-2026-00{idx + 1}" in text
            assert "内部机密" not in text
            assert list(page.annots() or []) == []
    finally:
        doc.close()

    # 原文件毫发无损
    assert src.read_bytes() == orig_bytes
