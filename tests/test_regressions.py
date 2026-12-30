"""针对深度审计所修全部 P0/P1 隐患的专项回归测试。"""

from __future__ import annotations

import json
import os
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from click.testing import CliRunner

from gsdoc.cli.main import cli
from gsdoc.config import (
    GsdocConfig,
    get_config_path,
    load_config,
    normalize_win_path,
    save_config,
)
from gsdoc.core.docx_ops import _join_markdown_lines, _parse_pipe_row
from gsdoc.core.pdf_convert import (
    _parse_markdown_to_elements,
    _sanitize_xml_text,
    _strip_inline_md,
)
from gsdoc.core.pdf_ops import parse_page_spec
from gsdoc.core.watermark import remove_docx_watermark
from gsdoc.core.xlsx_ops import _sanitize_sheet_name, csv_to_xlsx, xlsx_update_cells
from gsdoc.gui.app import _cleanup_old_jobs, _sanitize_filename, create_app
from gsdoc.gui.launcher import _connect_host_for, _ensure_stdio
from gsdoc.mcp.server import GsdocMcpServer, run_stdio
from gsdoc.security import PathGuard, resolve_output_path
from gsdoc.types import GsdocError, SecurityError, error_result
from tests.conftest import HAS_DOCX, HAS_OPENPYXL, AsgiClient, build_watermarked_docx

# ---------------------------------------------------------------------------
# 1. 安全、配置与基础契约回归
# ---------------------------------------------------------------------------


def test_resolve_output_path_rejects_same_input_even_with_force(tmp_path: Path) -> None:
    src = tmp_path / "原件.docx"
    src.write_bytes(b"original-content")
    with pytest.raises(GsdocError) as exc:
        resolve_output_path(src, src, force=True)
    assert exc.value.code == "SAME_INPUT_OUTPUT"
    assert src.read_bytes() == b"original-content"


def test_resolve_output_path_checks_guard_before_exists(tmp_path: Path) -> None:
    allowed = tmp_path / "allowed"
    outside = tmp_path / "outside"
    allowed.mkdir()
    outside.mkdir()
    src = allowed / "a.pdf"
    src.write_bytes(b"%PDF-1.4\n%%EOF\n")
    secret_existing = outside / "secret.pdf"
    secret_existing.write_bytes(b"top-secret")

    guard = PathGuard([allowed], enforce=True)
    # 即使目标文件真实存在，也必须先抛 SECURITY_VIOLATION 而非 OUTPUT_EXISTS（消除存在性侧信道）
    with pytest.raises(SecurityError) as exc:
        resolve_output_path(src, secret_existing, force=False, guard=guard)
    assert exc.value.code == "SECURITY_VIOLATION"


def test_error_result_coerces_non_string_code() -> None:
    class FakeHttpError(Exception):
        code = 404

    res = error_result("vlm_call", FakeHttpError("Not Found"))
    assert res.ok is False
    assert isinstance(res.error_code, str)
    assert res.error_code == "FakeHttpError"


def test_config_resilience_malformed_json_and_quotes(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    cfg_path = get_config_path()
    # 非 dict 根 JSON 不应崩溃
    cfg_path.write_text("[]", encoding="utf-8")
    cfg = load_config()
    assert isinstance(cfg, GsdocConfig)

    # 错误类型字段 + 无效超时 env 不应崩溃
    cfg_path.write_text(
        json.dumps({"allowed_roots": "not-a-list", "vlm": {"timeout_seconds": None}}),
        encoding="utf-8",
    )
    monkeypatch.setenv("GSDOC_VLM_TIMEOUT", "abc")
    cfg2 = load_config()
    assert cfg2.effective_vlm().timeout_seconds == 120

    # 仅剥离成对外引号，保留正常文件名末尾撇号
    assert normalize_win_path("\"O'Brien's\"").name == "O'Brien's"

    # 单路径含逗号时不应误拆
    comma_dir = tmp_path / "Docs, 2026"
    comma_dir.mkdir()
    monkeypatch.setenv("GSDOC_ALLOWED_ROOTS", str(comma_dir))
    roots = load_config().resolved_allowed_roots()
    assert comma_dir.resolve() in roots

    # 原子保存正常往返
    save_config(GsdocConfig(default_workspace=str(comma_dir), allowed_roots=[str(comma_dir)]))
    assert load_config().default_workspace == str(comma_dir)


# ---------------------------------------------------------------------------
# 2. PDF / Watermark / Markdown / Office 文本解析回归
# ---------------------------------------------------------------------------


def test_parse_page_spec_semicolon_tilde_end_and_unicode_digit() -> None:
    assert parse_page_spec("1-2;4-5", 6) == [0, 1, 3, 4]
    assert parse_page_spec("1～3；end", 6) == [0, 1, 2, 5]
    with pytest.raises(ValueError):
        parse_page_spec("²", 5)


def test_pdf_convert_markdown_and_xml_sanitization() -> None:
    assert _strip_inline_md("my_file_name.pdf and a * b * c") == "my_file_name.pdf and a * b * c"
    assert _strip_inline_md("请看 **重点** 与 `code_var`") == "请看 重点 与 code_var"
    assert _sanitize_xml_text("正文\x00\x0b\x0c内容\n第二行") == "正文内容\n第二行"

    md = (
        "<!-- Page 1 -->\n"
        "| 序号 | 名称 |\n"
        "| - | -- |\n"
        "| 1 | 甲\\|乙 |\n"
        "<!-- Page 2 -->\n"
        "| 序号 | 名称 |\n"
        "| - | -- |\n"
        "| 2 | 丙 |\n"
    )
    elements = _parse_markdown_to_elements(md)
    tables = [e for e in elements if e.kind == "table"]
    assert len(tables) == 2
    assert tables[0].page == 1
    assert tables[1].page == 2
    assert tables[0].rows[1][1] == "甲|乙"


def test_docx_helpers_escaped_pipe_and_cjk_join() -> None:
    assert _parse_pipe_row(r"| 字段 | 值A\|值B |") == ["字段", "值A|值B"]
    assert _join_markdown_lines(["中文第一行", "紧接第二行"]) == "中文第一行紧接第二行"
    assert _join_markdown_lines(["hello", "world"]) == "hello world"


def test_docx_watermark_self_closing_root_and_footer(tmp_path: Path) -> None:
    # 构造仅包含水印的页眉（清理后在 ElementTree 中会序列化为自闭合 <w:hdr .../>）+ 页脚水印
    docx_path = build_watermarked_docx(tmp_path / "仅水印页眉.docx")
    with zipfile.ZipFile(docx_path, "r") as zin:
        items = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    # 替换 header1.xml 为只含单个水印段落（移除后根节点为空），并添加 footer1.xml 水印
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    v_ns = "urn:schemas-microsoft-com:vml"
    items["word/header1.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:hdr xmlns:w="{w_ns}" xmlns:v="{v_ns}">'
        f'<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1">'
        f'<v:textpath string="机密"/>'
        f"</v:shape></w:pict></w:r></w:p></w:hdr>"
    ).encode()
    items["word/footer1.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:ftr xmlns:w="{w_ns}" xmlns:v="{v_ns}">'
        f'<w:p><w:r><w:t>第1页</w:t></w:r></w:p>'
        f'<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject2">'
        f'<v:textpath string="页脚水印"/>'
        f"</v:shape></w:pict></w:r></w:p></w:ftr>"
    ).encode()

    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)

    res = remove_docx_watermark(docx_path, dry_run=False)
    assert res.ok is True
    out = Path(res.outputs[0])
    with zipfile.ZipFile(out, "r") as zf:
        # 清理后的 header1.xml 和 footer1.xml 都必须是合法 XML
        hdr_xml = zf.read("word/header1.xml")
        ftr_xml = zf.read("word/footer1.xml")
        ET.fromstring(hdr_xml)
        ET.fromstring(ftr_xml)
        assert b"PowerPlusWaterMarkObject" not in hdr_xml
        assert b"PowerPlusWaterMarkObject" not in ftr_xml
        assert "第1页" in ftr_xml.decode("utf-8")


def test_xlsx_sheet_name_sanitization_history_and_trailing_quote() -> None:
    assert _sanitize_sheet_name("History", set()).lower() != "history"
    truncated = _sanitize_sheet_name("A" * 30 + "'B", set())
    assert len(truncated) <= 31
    assert not truncated.endswith("'")


@pytest.mark.skipif(not HAS_OPENPYXL, reason="需要 openpyxl")
def test_csv_with_blank_cells_and_xlsx_merged_cell_guards(tmp_path: Path) -> None:
    import openpyxl  # type: ignore[import-not-found]

    # 含空单元格的中文 CSV 不应再触发 _autofit_columns IndexError
    csv_file = tmp_path / "含空单元格.csv"
    csv_file.write_text("部门,预算,备注\n研发部,,待补充\n,50万,\n", encoding="utf-8-sig")
    res = csv_to_xlsx(csv_file)
    assert res.ok is True
    assert Path(res.outputs[0]).is_file()

    # 合并单元格写入与非法单元格坐标必须抛出清晰 GsdocError
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "标题"
    ws.merge_cells("A1:B1")
    xlsx_path = tmp_path / "合并单元格.xlsx"
    wb.save(xlsx_path)
    wb.close()

    with pytest.raises(GsdocError) as exc_bad:
        xlsx_update_cells(xlsx_path, [{"sheet": "汇总", "cell": "A1:B1", "value": "x"}])
    assert exc_bad.value.code == "INVALID_CELL_REF"

    with pytest.raises(GsdocError) as exc_merged:
        xlsx_update_cells(xlsx_path, [{"sheet": "汇总", "cell": "B1", "value": "x"}])
    assert exc_merged.value.code == "MERGED_CELL_READONLY"


@pytest.mark.skipif(not HAS_DOCX, reason="需要 python-docx")
def test_docx_normalize_clears_east_asia_theme_and_keeps_sectpr(tmp_path: Path) -> None:
    import docx  # type: ignore[import-not-found]
    from docx.oxml import OxmlElement  # type: ignore[import-not-found]
    from docx.oxml.ns import qn  # type: ignore[import-not-found]

    from gsdoc.core.docx_ops import docx_normalize_style

    doc = docx.Document()
    p = doc.add_paragraph()
    run = p.add_run("中文主题字体测试")
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsiaTheme"), "minorEastAsia")
    # 添加包含分节符的空段落（clean_blank_lines=True 必须保留！）
    p_sec = doc.add_paragraph("")
    p_sec._p.get_or_add_pPr().append(OxmlElement("w:sectPr"))
    doc.add_paragraph("第二页正文")

    src = tmp_path / "主题字体与分节符.docx"
    doc.save(str(src))

    res = docx_normalize_style(src, preset="official_cn")
    assert res.ok is True
    out = docx.Document(res.outputs[0])
    first_rfonts = out.paragraphs[0].runs[0]._r.rPr.rFonts
    assert first_rfonts.get(qn("w:eastAsia")) == "仿宋_GB2312"
    assert first_rfonts.get(qn("w:eastAsiaTheme")) is None
    # 分节符段落完整保留
    has_sect = any(p._p.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None for p in out.paragraphs)
    assert has_sect is True


# ---------------------------------------------------------------------------
# 3. CLI / MCP / GUI / Launcher 回归
# ---------------------------------------------------------------------------


def test_cli_long_inline_json_and_vlm_validation(tmp_path: Path) -> None:
    runner = CliRunner()
    # 超过 255 字符的内联 JSON 不应触发 OSError: File name too long
    long_data = json.dumps({f"key_{i}": f"中文值_{i}" for i in range(25)}, ensure_ascii=False)
    assert len(long_data) > 300
    missing_docx = tmp_path / "not_exist.docx"
    r = runner.invoke(cli, ["--json", "docx", "fill", str(missing_docx), "--data", long_data])
    assert r.exit_code == 1
    payload = json.loads(r.output)
    assert payload["ok"] is False
    assert "File name too long" not in (payload.get("error") or "")

    # 空白 --base-url / --model 必须被拒绝
    r2 = runner.invoke(cli, ["--json", "config", "set-vlm", "--base-url", "   ", "--model", "m"])
    assert r2.exit_code == 1
    assert json.loads(r2.output)["ok"] is False


def test_mcp_strict_bool_glob_traversal_and_batch(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import io

    ws = tmp_path / "ws"
    ws.mkdir()
    monkeypatch.setenv("GSDOC_ALLOWED_ROOTS", str(ws))
    srv = GsdocMcpServer()

    # 字符串 "false" 绝不能被 bool("false") 误判为 True
    res_bool = srv.call_tool(
        "watermark_remove",
        {"input_path": str(ws / "x.docx"), "force": "false"},
    )
    assert res_bool["ok"] is False

    # 含 .. 的 glob 必须被拦截
    res_glob = srv.call_tool("workspace_inspect", {"directory": str(ws), "glob": "../*"})
    assert res_glob["ok"] is False
    assert res_glob.get("error_code") == "SECURITY_VIOLATION"

    # 非法 JSON-RPC id (bool / null) 返回 -32600
    bad_id = srv.handle_message({"jsonrpc": "2.0", "id": True, "method": "ping"})
    assert bad_id is not None and bad_id["error"]["code"] == -32600

    # JSON-RPC 批量请求数组 [...] 正常返回数组响应（忽略通知）
    batch_in = io.StringIO(
        json.dumps(
            [
                {"jsonrpc": "2.0", "id": 1, "method": "ping"},
                {"jsonrpc": "2.0", "method": "notifications/initialized"},
                {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
            ]
        )
        + "\n"
    )
    batch_out = io.StringIO()
    run_stdio(in_stream=batch_in, out_stream=batch_out, server=srv)
    resp_list = json.loads(batch_out.getvalue().strip())
    assert isinstance(resp_list, list) and len(resp_list) == 2
    assert resp_list[0]["id"] == 1
    assert len(resp_list[1]["result"]["tools"]) == 9


def test_gui_launcher_stdio_guard_and_app_hardening(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # 1. PyInstaller console=False 下 sys.stdout/stderr 为 None 时 _ensure_stdio 自动兜底
    monkeypatch.setattr(sys, "stdout", None)
    monkeypatch.setattr(sys, "stderr", None)
    _ensure_stdio()
    assert sys.stdout is not None and sys.stderr is not None
    assert _connect_host_for("0.0.0.0") == "127.0.0.1"

    # 2. Windows 保留文件名与超长文件名清洗
    assert _sanitize_filename("CON.pdf").startswith("_")
    long_clean = _sanitize_filename("汉" * 180 + ".pdf")
    assert len(Path(long_clean).stem) <= 100 and long_clean.endswith(".pdf")

    # 3. 过期临时任务自动清理
    jobs_dir = tmp_path / "jobs"
    old_job = jobs_dir / "oldjob001"
    fresh_job = jobs_dir / "freshjob001"
    old_job.mkdir(parents=True)
    fresh_job.mkdir(parents=True)
    old_ts = time.time() - 48 * 3600
    os.utime(old_job, (old_ts, old_ts))
    _cleanup_old_jobs(jobs_dir, max_age_seconds=24 * 3600, max_jobs=100)
    assert not old_job.exists()
    assert fresh_job.exists()

    # 4. Localhost CSRF Origin 拦截与新增端点存在性
    client = AsgiClient(create_app())
    resp = client.request(
        "POST",
        "/api/config",
        headers={"origin": "https://evil.example"},
        json_body={},
    )
    assert resp.status_code == 403
    assert resp.json()["error_code"] == "FORBIDDEN_ORIGIN"
