"""安全护栏（PathGuard、防覆盖命名、审计日志）与配置管理测试（全量常驻运行）。"""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest

from gsdoc.config import (
    GsdocConfig,
    VlmConfig,
    detect_engines,
    get_audit_log_path,
    get_config_path,
    load_config,
    normalize_win_path,
    save_config,
)
from gsdoc.security import PathGuard, resolve_output_dir, resolve_output_path, write_audit_log
from gsdoc.types import ActionResult, GsdocError, OutputExistsError, SecurityError, error_result


def test_normalize_win_path_uppercase_drive_and_quotes() -> None:
    p1 = normalize_win_path(r"c:\Users\demo\合同报告.pdf")
    assert str(p1).startswith("C:")
    assert "合同报告.pdf" in str(p1)

    p2 = normalize_win_path('  "d:/AI-Office-Workspace/月度报表.xlsx"  ')
    assert str(p2).startswith("D:")
    assert "月度报表.xlsx" in str(p2)

    p3 = normalize_win_path("'e:\\资料\\演示.pptx'")
    assert str(p3).startswith("E:")


def test_path_guard_allows_inside_and_blocks_outside(tmp_path: Path) -> None:
    workspace = tmp_path / "AI-Office-Workspace"
    sub_dir = workspace / "2026合同"
    sub_dir.mkdir(parents=True)
    inside_file = sub_dir / "项目方案.docx"
    inside_file.write_text("ok", encoding="utf-8")

    outside_file = tmp_path / "secret.txt"
    outside_file.write_text("secret", encoding="utf-8")

    guard = PathGuard([workspace], enforce=True)
    checked = guard.check_path(inside_file)
    assert checked == inside_file.resolve()

    with pytest.raises(SecurityError) as exc_info:
        guard.check_path(outside_file, label="敏感文件")
    assert exc_info.value.code == "SECURITY_VIOLATION"
    assert "敏感文件" in str(exc_info.value)

    # 非严格模式允许任意路径
    unrestricted = PathGuard.unrestricted()
    assert unrestricted.check_path(outside_file) == outside_file.resolve()


def test_path_guard_blocks_when_no_roots_configured(tmp_path: Path) -> None:
    target = tmp_path / "任意文件.pdf"
    guard = PathGuard([], enforce=True)
    with pytest.raises(SecurityError) as exc_info:
        guard.check_path(target)
    assert exc_info.value.code == "SECURITY_VIOLATION"
    assert "尚未配置白名单目录" in str(exc_info.value)


def test_path_guard_blocks_symlink_escape(tmp_path: Path) -> None:
    workspace = tmp_path / "allowed_ws"
    workspace.mkdir()
    outside = tmp_path / "outside_secret.txt"
    outside.write_text("top-secret", encoding="utf-8")

    escape_link = workspace / "escape_link.txt"
    try:
        os.symlink(outside, escape_link)
    except (OSError, NotImplementedError):
        pytest.skip("当前系统/权限不支持创建符号链接")

    guard = PathGuard([workspace], enforce=True)
    with pytest.raises(SecurityError) as exc_info:
        guard.check_path(escape_link)
    assert exc_info.value.code == "SECURITY_VIOLATION"


def test_path_guard_for_mcp_respects_env_overrides(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ws = tmp_path / "mcp_ws"
    ws.mkdir()
    outside = tmp_path / "other.txt"
    outside.write_text("x", encoding="utf-8")

    monkeypatch.setenv("GSDOC_ALLOWED_ROOTS", str(ws))
    guard = PathGuard.for_mcp()
    assert guard.enforce is True
    assert guard.check_path(ws / "a.pdf") == (ws / "a.pdf").resolve(strict=False)
    with pytest.raises(SecurityError):
        guard.check_path(outside)

    monkeypatch.setenv("GSDOC_ENFORCE_MCP_ROOTS", "false")
    relaxed = PathGuard.for_mcp()
    assert relaxed.enforce is False
    assert relaxed.check_path(outside) == outside.resolve()


def test_resolve_output_path_non_overwrite_and_auto_increment(tmp_path: Path) -> None:
    src = tmp_path / "季度汇报.pdf"
    src.write_bytes(b"%PDF-1.4")

    # 默认自动生成新文件名，绝不覆盖原件
    out1 = resolve_output_path(src, None, suffix="_compressed")
    assert out1 == tmp_path / "季度汇报_compressed.pdf"
    assert out1 != src
    out1.write_bytes(b"v1")

    # 同名已存在时自动追加 _2 / _3
    out2 = resolve_output_path(src, None, suffix="_compressed")
    assert out2 == tmp_path / "季度汇报_compressed_2.pdf"
    out2.write_bytes(b"v2")

    out3 = resolve_output_path(src, None, suffix="_compressed")
    assert out3 == tmp_path / "季度汇报_compressed_3.pdf"

    # 即使 suffix="" 且 ext 相同，也不能返回原文件本身
    out_same_ext = resolve_output_path(src, None, suffix="", ext=".pdf")
    assert out_same_ext.resolve(strict=False) != src.resolve(strict=False)
    assert out_same_ext.name == "季度汇报_2.pdf"


def test_resolve_output_path_explicit_force_and_guard(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    src = ws / "合同.docx"
    src.write_bytes(b"src")
    existing = ws / "目标输出.docx"
    existing.write_bytes(b"old")

    # 显式指定已存在路径且未传 force -> 拒绝覆盖
    with pytest.raises(OutputExistsError) as exc_info:
        resolve_output_path(src, existing, force=False)
    assert exc_info.value.code == "OUTPUT_EXISTS"

    # 显式传 force=True -> 允许覆盖
    allowed = resolve_output_path(src, existing, force=True)
    assert allowed == existing

    # 指定目录时自动拼出目标文件名
    out_dir = ws / "out_dir"
    out_dir.mkdir()
    in_dir = resolve_output_path(src, out_dir, suffix="_nowm", ext=".docx")
    assert in_dir == out_dir / "合同_nowm.docx"

    # 越权输出路径被 PathGuard 拦截
    guard = PathGuard([ws], enforce=True)
    with pytest.raises(SecurityError):
        resolve_output_path(src, tmp_path / "escape.docx", guard=guard)

    # resolve_output_dir 同样受 PathGuard 保护
    ok_dir = resolve_output_dir(src, ws / "split_out", guard=guard)
    assert ok_dir.is_dir()
    with pytest.raises(SecurityError):
        resolve_output_dir(src, tmp_path / "escape_dir", guard=guard)


def test_load_save_config_and_vlm_masking(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ws = tmp_path / "我的办公区"
    ws.mkdir()
    extra_root = tmp_path / "归档目录"
    extra_root.mkdir()

    cfg = GsdocConfig(
        default_workspace=str(ws),
        allowed_roots=[str(ws), str(extra_root)],
        enforce_mcp_roots=True,
        vlm=VlmConfig(
            base_url="http://127.0.0.1:8080/v1",
            api_key="sk-test-1234567890abcd",
            model="gemini-2.5-flash",
            timeout_seconds=90,
        ),
    )
    saved_path = save_config(cfg)
    assert saved_path == get_config_path()
    assert saved_path.is_file()

    loaded = load_config()
    assert loaded.default_workspace == str(ws)
    assert len(loaded.allowed_roots) == 2
    assert loaded.vlm.api_key == "sk-test-1234567890abcd"
    assert loaded.vlm.timeout_seconds == 90

    safe = loaded.to_safe_dict()
    assert safe["vlm"]["configured"] is True
    assert safe["vlm"]["has_api_key"] is True
    assert safe["vlm"]["api_key_masked"] == "sk-t...abcd"
    assert "1234567890" not in json.dumps(safe, ensure_ascii=False)

    # 短密钥脱敏为 ****，空密钥为空字符串
    assert VlmConfig(api_key="short").masked_dict()["api_key_masked"] == "****"
    assert VlmConfig(api_key="").masked_dict()["api_key_masked"] == ""
    assert VlmConfig(api_key="").masked_dict()["has_api_key"] is False

    # 环境变量优先于 config.json
    monkeypatch.setenv("GSDOC_VLM_MODEL", "gpt-4o-mini")
    monkeypatch.setenv("GSDOC_VLM_API_KEY", "env-secret-9999")
    eff = loaded.effective_vlm()
    assert eff.model == "gpt-4o-mini"
    assert eff.api_key == "env-secret-9999"


def test_detect_engines_structure_and_vlm_reflection() -> None:
    engines = detect_engines()
    expected = {
        "pymupdf",
        "pikepdf",
        "pdfplumber",
        "office_python",
        "rapidocr",
        "libreoffice",
        "ghostscript",
        "mineru",
        "vlm_byok",
        "pywebview",
    }
    assert expected.issubset(engines.keys())
    for name in ("pymupdf", "pikepdf", "pdfplumber", "office_python"):
        assert engines[name]["bundled"] is True
        assert engines[name]["available"] is True
    assert engines["vlm_byok"]["available"] is False

    cfg = load_config()
    cfg.vlm = VlmConfig(base_url="https://api.example.com/v1", model="vision-pro")
    save_config(cfg)
    engines_after = detect_engines()
    assert engines_after["vlm_byok"]["available"] is True
    assert engines_after["vlm_byok"]["model"] == "vision-pro"


def test_write_audit_log_and_action_result_contract() -> None:
    write_audit_log(
        source="cli",
        action="remove_docx_watermark",
        inputs=["/data/合同草案.docx"],
        outputs=["/data/合同草案_nowm.docx"],
        ok=True,
        details={"removed_count": 2},
    )
    write_audit_log(
        source="mcp",
        action="workspace_inspect",
        inputs=["/etc/passwd"],
        outputs=[],
        ok=False,
        error="拒绝访问",
        details={"error_code": "SECURITY_VIOLATION"},
    )

    log_path = get_audit_log_path()
    assert log_path.is_file()
    lines = log_path.read_text(encoding="utf-8").strip().splitlines()
    assert len(lines) == 2
    rec1 = json.loads(lines[0])
    rec2 = json.loads(lines[1])
    assert rec1["source"] == "cli"
    assert rec1["ok"] is True
    assert rec1["inputs"] == ["/data/合同草案.docx"]
    assert rec2["source"] == "mcp"
    assert rec2["ok"] is False
    assert rec2["details"]["error_code"] == "SECURITY_VIOLATION"

    # ActionResult saved_bytes / saved_percent 计算与 error_result
    res = ActionResult(
        ok=True,
        action="pdf_compress",
        inputs=["a.pdf"],
        outputs=["a_compressed.pdf"],
        input_bytes=1000,
        output_bytes=400,
        summary="压缩完成",
    )
    d = res.to_dict()
    assert d["saved_bytes"] == 600
    assert d["saved_percent"] == 60.0
    assert json.loads(res.to_json())["summary"] == "压缩完成"

    err = error_result("pdf_compress", GsdocError("失败原因", code="CUSTOM_ERR"), inputs=["a.pdf"])
    err_d = err.to_dict()
    assert err_d["ok"] is False
    assert err_d["error_code"] == "CUSTOM_ERR"
    assert "失败原因" in err_d["error"]
