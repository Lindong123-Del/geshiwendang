"""Word / Excel / PowerPoint 与统一跨格式转换端到端测试（常驻单元测试 + CI 全量真实 Office E2E）。"""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

from gsdoc.core.docx_ops import (
    DOCX_STYLE_PRESETS,
    docx_fill_template,
    docx_inspect,
    docx_normalize_style,
    docx_to_markdown,
    markdown_to_docx,
)
from gsdoc.core.office_convert import office_convert, office_to_pdf
from gsdoc.core.pptx_ops import pptx_fill_template, pptx_from_outline, pptx_inspect
from gsdoc.core.xlsx_ops import (
    csv_to_xlsx,
    xlsx_inspect,
    xlsx_merge,
    xlsx_to_csv,
    xlsx_update_cells,
)
from gsdoc.types import EngineMissingError, GsdocError
from tests.conftest import HAS_DOCX, HAS_OPENPYXL, HAS_PPTX

# ---------------------------------------------------------------------------
# 常驻单元测试（无需 Office 第三方库，本地与 CI 均 100% 运行）
# ---------------------------------------------------------------------------


def test_docx_style_presets_chinese_definitions() -> None:
    assert set(DOCX_STYLE_PRESETS.keys()) == {"standard_cn", "official_cn", "academic_cn"}
    assert DOCX_STYLE_PRESETS["standard_cn"]["body_font_cn"] == "微软雅黑"
    assert DOCX_STYLE_PRESETS["official_cn"]["body_font_cn"] == "仿宋_GB2312"
    assert DOCX_STYLE_PRESETS["official_cn"]["first_line_indent_chars"] == 2.0
    assert DOCX_STYLE_PRESETS["academic_cn"]["body_font_cn"] == "宋体"


def test_office_missing_engines_and_unsupported_conversion(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    txt_file = tmp_path / "说明.txt"
    txt_file.write_text("测试内容", encoding="utf-8")

    with pytest.raises(GsdocError) as exc_unsup:
        office_convert(txt_file, to="xyz")
    assert exc_unsup.value.code == "UNSUPPORTED_CONVERSION"

    fake_docx = tmp_path / "测试文档.docx"
    fake_docx.write_bytes(b"PK\x03\x04")

    # 模拟 LibreOffice 未安装 -> office_to_pdf 抛出 EngineMissingError
    monkeypatch.setattr(
        sys.modules["gsdoc.core.office_convert"],
        "detect_engines",
        lambda: {"libreoffice": {"available": False, "path": None}},
    )
    with pytest.raises(EngineMissingError) as exc_lo:
        office_to_pdf(fake_docx)
    assert exc_lo.value.code == "ENGINE_MISSING"
    assert exc_lo.value.details.get("engine") == "libreoffice"

    # 模拟 python-docx / openpyxl / python-pptx 缺失时抛出标准 EngineMissingError
    monkeypatch.setitem(sys.modules, "docx", None)
    with pytest.raises(EngineMissingError) as exc_docx:
        docx_inspect(fake_docx)
    assert exc_docx.value.code == "ENGINE_MISSING"

    fake_xlsx = tmp_path / "测试表格.xlsx"
    fake_xlsx.write_bytes(b"PK\x03\x04")
    monkeypatch.setitem(sys.modules, "openpyxl", None)
    with pytest.raises(EngineMissingError) as exc_xlsx:
        xlsx_inspect(fake_xlsx)
    assert exc_xlsx.value.code == "ENGINE_MISSING"

    fake_pptx = tmp_path / "测试演示.pptx"
    fake_pptx.write_bytes(b"PK\x03\x04")
    monkeypatch.setitem(sys.modules, "pptx", None)
    with pytest.raises(EngineMissingError) as exc_pptx:
        pptx_inspect(fake_pptx)
    assert exc_pptx.value.code == "ENGINE_MISSING"


# ---------------------------------------------------------------------------
# Word (.docx) 真实中文端到端测试（CI 100% 运行）
# ---------------------------------------------------------------------------


def _create_chinese_template_docx(target: Path) -> Path:
    import docx  # type: ignore[import-not-found]
    from docx.shared import Pt  # type: ignore[import-not-found]

    doc = docx.Document()
    doc.core_properties.title = "星河项目合作协议"
    doc.core_properties.author = "法务部"

    # 页眉占位符
    header_p = doc.sections[0].header.paragraphs[0]
    header_p.text = "协议编号：{{合同编号}}"

    doc.add_heading("项目合作协议", level=1)
    doc.add_heading("一、签约双方", level=2)

    # 故意将 {{客户名称}} 拆分到 3 个独立 run 中，验证跨 run 套版填充能力
    p_split = doc.add_paragraph()
    r1 = p_split.add_run("甲方：{{")
    r1.bold = True
    r1.font.name = "Arial"
    r1.font.size = Pt(14)
    r2 = p_split.add_run("客户名称")
    r2.font.name = "Comic Sans MS"
    r3 = p_split.add_run("}}（以下简称甲方）")
    r3.font.name = "Courier New"

    # 故意插入多余空行以测试 clean_blank_lines
    doc.add_paragraph("")
    doc.add_paragraph("   ")

    p_body = doc.add_paragraph("本协议旨在明确双方在智能办公文档处理项目中的权利与义务。")
    p_body.runs[0].font.name = "Arial"

    # 含中文与占位符的表格
    table = doc.add_table(rows=2, cols=3)
    table.cell(0, 0).text = "交付阶段"
    table.cell(0, 1).text = "交付物"
    table.cell(0, 2).text = "签约日期"
    table.cell(1, 0).text = "第一阶段"
    table.cell(1, 1).text = "中文排版规范与工具箱"
    table.cell(1, 2).text = "{{签约日期}}"

    doc.save(str(target))
    return target


@pytest.mark.skipif(not HAS_DOCX, reason="需要 python-docx")
def test_docx_inspect_fill_normalize_and_markdown_e2e(tmp_path: Path) -> None:
    import docx  # type: ignore[import-not-found]
    from docx.oxml.ns import qn  # type: ignore[import-not-found]

    src = _create_chinese_template_docx(tmp_path / "合作协议模板.docx")
    orig_bytes = src.read_bytes()

    # 1. docx_inspect
    insp = docx_inspect(src)
    assert insp.ok is True
    assert insp.details["heading_count"] == 2
    assert insp.details["table_count"] == 1
    assert set(insp.details["placeholders"]) == {"客户名称", "签约日期", "合同编号"}

    # 2. docx_fill_template（验证跨 run 拆分 + 表格 + 页眉全量替换）
    filled = docx_fill_template(
        src,
        replacements={
            "客户名称": "北京星河智能科技有限公司",
            "签约日期": "2026年12月29日",
            "合同编号": "HT-2026-088",
        },
    )
    assert filled.ok is True
    assert filled.details["replaced_total"] == 3
    assert filled.details["remaining_placeholders"] == []
    filled_path = Path(filled.outputs[0])
    assert filled_path.is_file()

    d_filled = docx.Document(str(filled_path))
    body_text = "\n".join(p.text for p in d_filled.paragraphs)
    assert "甲方：北京星河智能科技有限公司（以下简称甲方）" in body_text
    assert "{{" not in body_text
    assert d_filled.tables[0].cell(1, 2).text == "2026年12月29日"
    assert "HT-2026-088" in d_filled.sections[0].header.paragraphs[0].text
    # 首 run 粗体格式保留
    target_para = next(p for p in d_filled.paragraphs if "北京星河智能科技有限公司" in p.text)
    assert target_para.runs[0].bold is True
    assert src.read_bytes() == orig_bytes

    # 3. docx_normalize_style: 全 3 套中文预设验证
    for preset, expected_cn_font in (
        ("standard_cn", "微软雅黑"),
        ("official_cn", "仿宋_GB2312"),
        ("academic_cn", "宋体"),
    ):
        norm = docx_normalize_style(filled_path, preset=preset)
        assert norm.ok is True
        assert norm.details["preset"] == preset
        assert norm.details["removed_blank_lines"] >= 2
        assert norm.details["styled_tables"] == 1
        d_norm = docx.Document(norm.outputs[0])
        body_p = next(p for p in d_norm.paragraphs if "权利与义务" in p.text)
        rPr = body_p.runs[0]._element.find(qn("w:rPr"))
        assert rPr is not None
        rFonts = rPr.find(qn("w:rFonts"))
        assert rFonts is not None
        assert rFonts.get(qn("w:eastAsia")) == expected_cn_font

    # 4. docx_to_markdown
    to_md = docx_to_markdown(filled_path)
    assert to_md.ok is True
    md_path = Path(to_md.outputs[0])
    md_content = md_path.read_text(encoding="utf-8")
    assert "# 项目合作协议" in md_content
    assert "## 一、签约双方" in md_content
    assert "北京星河智能科技有限公司" in md_content
    assert "| 交付阶段 | 交付物 | 签约日期 |" in md_content

    # 5. markdown_to_docx
    md_src = tmp_path / "产品规划.md"
    md_src.write_text(
        "# 2026 产品规划\n\n"
        "这是**重点强调**的中文段落，包含`gsdoc`代码标识。\n\n"
        "- 支持 Word 中文排版\n"
        "- 支持 Excel 公式无损修改\n\n"
        "| 模块 | 状态 |\n"
        "| --- | --- |\n"
        "| PDF 引擎 | 已就绪 |\n",
        encoding="utf-8",
    )
    from_md = markdown_to_docx(md_src, preset="standard_cn")
    assert from_md.ok is True
    assert from_md.details["heading_count"] == 1
    assert from_md.details["list_item_count"] == 2
    assert from_md.details["table_count"] == 1
    d_gen = docx.Document(from_md.outputs[0])
    assert any("2026 产品规划" in p.text for p in d_gen.paragraphs)
    assert len(d_gen.tables) == 1
    assert d_gen.tables[0].cell(1, 0).text == "PDF 引擎"


# ---------------------------------------------------------------------------
# Excel (.xlsx / .csv) 真实中文端到端测试（CI 100% 运行）
# ---------------------------------------------------------------------------


def _create_chinese_xlsx(target: Path, *, rows: list[list[object]], include_formula: bool = True) -> Path:
    import openpyxl  # type: ignore[import-not-found]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "销售明细"
    for row in rows:
        ws.append(row)
    if include_formula:
        ws.append(["合计", "=SUM(B2:B4)", "自动汇总"])

    ws2 = wb.create_sheet("汇总说明")
    ws2.append(["说明项", "内容"])
    ws2.append(["币种", "人民币（元）"])

    wb.save(str(target))
    wb.close()
    return target


@pytest.mark.skipif(not HAS_OPENPYXL, reason="需要 openpyxl")
def test_xlsx_inspect_update_merge_and_csv_gb18030_e2e(tmp_path: Path) -> None:
    import openpyxl  # type: ignore[import-not-found]

    wb1 = _create_chinese_xlsx(
        tmp_path / "一月销售.xlsx",
        rows=[
            ["产品名称", "销售额", "负责人"],
            ["云文档专业版", 12000, "张伟"],
            ["智能排版模块", 8500, "李芳"],
            ["企业安全网关", 15000, "王强"],
        ],
        include_formula=True,
    )
    wb2 = _create_chinese_xlsx(
        tmp_path / "二月销售.xlsx",
        rows=[
            ["产品名称", "销售额", "负责人", "备注"],
            ["本地OCR插件", 6800, "赵敏", "新客签约"],
        ],
        include_formula=False,
    )

    # 1. xlsx_inspect
    insp = xlsx_inspect(wb1)
    assert insp.ok is True
    assert insp.details["sheet_names"] == ["销售明细", "汇总说明"]
    assert insp.details["total_formula_count"] == 1

    # 2. xlsx_update_cells（验证原 =SUM(B2:B4) 公式无损保留！）
    updated = xlsx_update_cells(
        wb1,
        updates=[{"sheet": "销售明细", "cell": "B2", "value": 18000}],
        append_rows=[{"sheet": "汇总说明", "rows": [["审核人", "陈总"]]}],
    )
    assert updated.ok is True
    assert updated.details["updated_cells"] == 1
    assert updated.details["appended_rows"] == 1
    wb_check = openpyxl.load_workbook(updated.outputs[0], data_only=False)
    try:
        assert wb_check["销售明细"]["B2"].value == 18000
        assert wb_check["销售明细"]["B5"].value == "=SUM(B2:B4)"
        assert wb_check["汇总说明"]["A3"].value == "审核人"
        assert wb_check["汇总说明"]["B3"].value == "陈总"
    finally:
        wb_check.close()

    # 3. xlsx_merge: append_rows（表头不一致时自动并集对齐并附带 _source_file）
    merged_rows = xlsx_merge([wb1, wb2], mode="append_rows", sheet_name="销售明细")
    assert merged_rows.ok is True
    assert merged_rows.details["headers_differ"] is True
    assert merged_rows.details["included_source_column"] is True
    assert "_source_file" in merged_rows.details["headers"]
    assert "备注" in merged_rows.details["headers"]
    assert merged_rows.details["total_data_rows"] == 5

    # 4. xlsx_merge: separate_sheets
    merged_sheets = xlsx_merge([wb1, wb2], mode="separate_sheets")
    assert merged_sheets.ok is True
    assert len(merged_sheets.details["sheet_names"]) == 4

    # 5. xlsx_to_csv（默认 UTF-8-SIG BOM）
    to_csv = xlsx_to_csv(wb1, output_dir=tmp_path / "csv_out", sheet="汇总说明")
    assert to_csv.ok is True
    csv_path = Path(to_csv.outputs[0])
    raw_csv = csv_path.read_bytes()
    assert raw_csv.startswith(b"\xef\xbb\xbf")
    csv_text = raw_csv.decode("utf-8-sig")
    assert "人民币（元）" in csv_text

    # 6. csv_to_xlsx（真实 GB18030 中文 CSV 自动探测与零乱码转换）
    gb_csv = tmp_path / "财务明细_gb18030.csv"
    gb_content = "部门,员工姓名,月薪\r\n研发部,张伟,28500\r\n市场部,李芳,19800.5\r\n"
    gb_csv.write_bytes(gb_content.encode("gb18030"))

    from_csv = csv_to_xlsx(gb_csv, sheet_name="薪酬表")
    assert from_csv.ok is True
    assert from_csv.details["detected_encoding"] == "gb18030"
    assert from_csv.details["row_count"] == 3

    wb_from_csv = openpyxl.load_workbook(from_csv.outputs[0], data_only=True)
    try:
        ws = wb_from_csv["薪酬表"]
        assert ws["A1"].value == "部门"
        assert ws["B2"].value == "张伟"
        assert ws["C2"].value == 28500
        assert ws["B3"].value == "李芳"
        assert ws["C3"].value == 19800.5
    finally:
        wb_from_csv.close()


# ---------------------------------------------------------------------------
# PowerPoint (.pptx) 真实中文端到端测试（CI 100% 运行）
# ---------------------------------------------------------------------------


def _create_chinese_template_pptx(target: Path) -> Path:
    import pptx  # type: ignore[import-not-found]
    from pptx.util import Inches  # type: ignore[import-not-found]

    prs = pptx.Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "项目汇报：{{项目名}}"

    # 跨 run 拆分占位符
    body_tf = slide.placeholders[1].text_frame
    body_tf.clear()
    p = body_tf.paragraphs[0]
    for seg in ("牵头单位：{{", "客户方", "}}"):
        run = p.add_run()
        run.text = seg

    tbl_shape = slide.shapes.add_table(2, 2, Inches(1.0), Inches(3.5), Inches(6.0), Inches(1.2))
    tbl = tbl_shape.table
    tbl.cell(0, 0).text = "角色"
    tbl.cell(0, 1).text = "姓名"
    tbl.cell(1, 0).text = "项目经理"
    tbl.cell(1, 1).text = "{{负责人}}"

    slide.notes_slide.notes_text_frame.text = "备注：汇报日期 {{汇报日期}}"
    prs.save(str(target))
    return target


@pytest.mark.skipif(not HAS_PPTX, reason="需要 python-pptx")
def test_pptx_inspect_fill_and_from_outline_e2e(tmp_path: Path) -> None:
    import pptx  # type: ignore[import-not-found]

    src = _create_chinese_template_pptx(tmp_path / "季度汇报模板.pptx")

    # 1. pptx_inspect
    insp = pptx_inspect(src)
    assert insp.ok is True
    assert insp.details["slide_count"] == 1
    assert set(insp.details["placeholders"]) == {"项目名", "客户方", "负责人", "汇报日期"}

    # 2. pptx_fill_template
    filled = pptx_fill_template(
        src,
        replacements={
            "项目名": "格式文档自动化平台",
            "客户方": "星河科技集团",
            "负责人": "林东",
            "汇报日期": "2026-12-29",
        },
    )
    assert filled.ok is True
    assert filled.details["replaced_total"] == 4
    assert filled.details["remaining_placeholders"] == []

    recheck = pptx_inspect(filled.outputs[0])
    assert recheck.details["placeholders"] == []
    slide0 = recheck.details["slides"][0]
    assert slide0["title"] == "项目汇报：格式文档自动化平台"
    assert any("星河科技集团" in txt for txt in slide0["body_texts"])
    assert slide0["tables"][0][1][1] == "林东"
    assert "2026-12-29" in slide0["notes"]

    # 3. pptx_from_outline（Markdown 大纲生成规范中文 PPT）
    outline_md = tmp_path / "汇报大纲.md"
    outline_md.write_text(
        "# 格式文档 gsdoc 产品发布\n"
        "本地零广告 PDF 与 AI Office 工具箱\n\n"
        "## 核心亮点\n"
        "- 全本地运行，无上传风险\n"
        "  - 支持中文排版与表格无损转换\n"
        "- 低 Token MCP 协议接入\n"
        "> 演讲者提示：强调中文编码兼容与防覆盖机制\n\n"
        "## 关键指标\n"
        "| 能力项 | 目标 |\n"
        "| --- | --- |\n"
        "| MCP 工具数 | 9 个 |\n",
        encoding="utf-8",
    )
    gen = pptx_from_outline(outline_md)
    assert gen.ok is True
    assert gen.details["slide_count"] == 3
    prs = pptx.Presentation(gen.outputs[0])
    assert len(prs.slides) == 3
    assert "格式文档 gsdoc 产品发布" in (prs.slides[0].shapes.title.text or "")
    assert "演讲者提示" in prs.slides[1].notes_slide.notes_text_frame.text


# ---------------------------------------------------------------------------
# 统一跨格式转换路由器 office_convert 端到端测试（CI 100% 运行）
# ---------------------------------------------------------------------------


@pytest.mark.skipif(
    not (HAS_DOCX and HAS_OPENPYXL and HAS_PPTX),
    reason="需要 python-docx、openpyxl 与 python-pptx",
)
def test_office_convert_router_e2e(tmp_path: Path) -> None:
    # 1. Markdown -> DOCX -> TXT & MD
    md_file = tmp_path / "会议纪要.md"
    md_file.write_text("# 架构评审纪要\n\n确认全链路中文编码采用 UTF-8。\n", encoding="utf-8")

    r_docx = office_convert(md_file, to="docx")
    assert r_docx.ok is True
    docx_out = Path(r_docx.outputs[0])
    assert docx_out.suffix == ".docx"

    r_txt = office_convert(docx_out, to="txt")
    assert r_txt.ok is True
    assert "架构评审纪要" in Path(r_txt.outputs[0]).read_text(encoding="utf-8")

    r_md = office_convert(docx_out, to="md")
    assert r_md.ok is True
    assert "架构评审纪要" in Path(r_md.outputs[0]).read_text(encoding="utf-8")

    # 2. Markdown -> PPTX
    r_pptx = office_convert(md_file, to="pptx")
    assert r_pptx.ok is True
    assert Path(r_pptx.outputs[0]).suffix == ".pptx"

    # 3. CSV -> XLSX -> CSV
    csv_file = tmp_path / "清单.csv"
    csv_file.write_text("项目,数量\n服务器,12\n", encoding="utf-8")

    r_xlsx = office_convert(csv_file, to="xlsx")
    assert r_xlsx.ok is True
    xlsx_out = Path(r_xlsx.outputs[0])
    assert xlsx_out.suffix == ".xlsx"

    r_csv = office_convert(xlsx_out, to="csv", output_dir=tmp_path / "roundtrip_csv")
    assert r_csv.ok is True
    assert "服务器" in Path(r_csv.outputs[0]).read_text(encoding="utf-8-sig")
