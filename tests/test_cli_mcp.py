"""统一 CLI (Click) 与 MCP (JSON-RPC 2.0 stdio 子进程) 端到端测试（全量常驻运行）。"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

from click.testing import CliRunner

from gsdoc import __version__
from gsdoc.cli.main import cli
from gsdoc.config import get_audit_log_path, load_config
from tests.conftest import SRC_DIR, build_watermarked_docx

EXPECTED_MCP_TOOLS = {
    "gsdoc_status",
    "workspace_inspect",
    "pdf_process",
    "pdf_convert",
    "watermark_remove",
    "docx_edit",
    "xlsx_edit",
    "pptx_edit",
    "office_convert",
}


# ---------------------------------------------------------------------------
# CLI 端到端测试（click.testing.CliRunner）
# ---------------------------------------------------------------------------


def test_cli_version_status_and_capabilities() -> None:
    runner = CliRunner()

    ver = runner.invoke(cli, ["--version"])
    assert ver.exit_code == 0
    assert __version__ in ver.output

    # 局部 --json（status --json）
    res_local = runner.invoke(cli, ["status", "--json"])
    assert res_local.exit_code == 0, res_local.output
    data_local = json.loads(res_local.output)
    assert data_local["ok"] is True
    assert data_local["action"] == "status"
    assert data_local["details"]["version"] == __version__
    assert "pymupdf" in data_local["details"]["engines"]
    assert "watermark" in data_local["details"]["commands"]

    # 全局 --json（--json status）
    res_global = runner.invoke(cli, ["--json", "status"])
    assert res_global.exit_code == 0, res_global.output
    data_global = json.loads(res_global.output)
    assert data_global["ok"] is True
    assert data_global["action"] == "status"

    # capabilities --json
    res_caps = runner.invoke(cli, ["capabilities", "--json"])
    assert res_caps.exit_code == 0, res_caps.output
    data_caps = json.loads(res_caps.output)
    assert data_caps["ok"] is True
    assert data_caps["action"] == "capabilities"
    assert len(data_caps["details"]["commands"]) >= 25


def test_cli_config_show_set_workspace_and_set_vlm(tmp_path: Path) -> None:
    runner = CliRunner()
    ws = tmp_path / "AI办公工作区"
    ws.mkdir()

    # config show
    res_show = runner.invoke(cli, ["config", "show", "--json"])
    assert res_show.exit_code == 0
    assert json.loads(res_show.output)["ok"] is True

    # config set-workspace
    res_ws = runner.invoke(cli, ["config", "set-workspace", str(ws), "--json"])
    assert res_ws.exit_code == 0, res_ws.output
    ws_data = json.loads(res_ws.output)
    assert ws_data["ok"] is True
    assert Path(ws_data["details"]["default_workspace"]).resolve() == ws.resolve()
    assert str(ws.resolve()) in ws_data["details"]["allowed_roots"]

    # config set-vlm
    res_vlm = runner.invoke(
        cli,
        [
            "config",
            "set-vlm",
            "--base-url",
            "http://127.0.0.1:9000/v1",
            "--model",
            "qwen-vl-max",
            "--api-key",
            "sk-cli-secret-99887766",
            "--timeout",
            "60",
            "--json",
        ],
    )
    assert res_vlm.exit_code == 0, res_vlm.output
    vlm_data = json.loads(res_vlm.output)
    assert vlm_data["ok"] is True
    assert vlm_data["details"]["vlm"]["configured"] is True
    assert vlm_data["details"]["vlm"]["api_key_masked"] == "sk-c...7766"
    assert "9988" not in res_vlm.output

    # 持久化校验
    cfg = load_config()
    assert cfg.vlm.model == "qwen-vl-max"
    assert cfg.vlm.api_key == "sk-cli-secret-99887766"
    assert cfg.vlm.timeout_seconds == 60


def test_cli_watermark_dry_run_apply_and_error_contract(tmp_path: Path) -> None:
    runner = CliRunner()
    src = build_watermarked_docx(tmp_path / "项目协议.docx")
    orig_bytes = src.read_bytes()

    # 默认 dry-run 预检
    res_dry = runner.invoke(cli, ["watermark", str(src), "--json"])
    assert res_dry.exit_code == 0, res_dry.output
    dry_data = json.loads(res_dry.output)
    assert dry_data["ok"] is True
    assert dry_data["details"]["dry_run"] is True
    assert dry_data["details"]["candidate_count"] == 2
    assert dry_data["outputs"] == []
    assert src.read_bytes() == orig_bytes

    # 传入 --apply 执行实际清理
    res_apply = runner.invoke(cli, ["watermark", str(src), "--apply", "--json"])
    assert res_apply.exit_code == 0, res_apply.output
    apply_data = json.loads(res_apply.output)
    assert apply_data["ok"] is True
    assert apply_data["details"]["dry_run"] is False
    assert apply_data["details"]["removed_count"] == 2
    assert len(apply_data["outputs"]) == 1

    out_file = Path(apply_data["outputs"][0])
    assert out_file.is_file()
    with zipfile.ZipFile(out_file, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        hdr_xml = zf.read("word/header1.xml").decode("utf-8")
    assert "内部机密" not in hdr_xml
    assert "星河科技有限公司" in doc_xml
    assert src.read_bytes() == orig_bytes

    # 错误退出码 1 与标准 JSON 错误契约
    missing = tmp_path / "不存在的文件.docx"
    res_err = runner.invoke(cli, ["watermark", str(missing), "--json"])
    assert res_err.exit_code == 1
    err_data = json.loads(res_err.output)
    assert err_data["ok"] is False
    assert err_data["error"]
    assert err_data["error_code"] == "FileNotFoundError"

    # 审计日志应包含 cli 的 --apply 记录
    audit_lines = get_audit_log_path().read_text(encoding="utf-8").strip().splitlines()
    records = [json.loads(line) for line in audit_lines]
    assert any(r["source"] == "cli" and r["action"] == "remove_docx_watermark" and r["ok"] for r in records)


# ---------------------------------------------------------------------------
# MCP JSON-RPC 2.0 STDIO 子进程端到端测试
# ---------------------------------------------------------------------------


def test_mcp_stdio_subprocess_full_protocol_and_security(
    tmp_path: Path, isolate_gsdoc_env: Path
) -> None:
    allowed_dir = tmp_path / "AI-Office-Workspace"
    allowed_dir.mkdir()
    docx_in_ws = build_watermarked_docx(allowed_dir / "合同草案.docx")
    orig_bytes = docx_in_ws.read_bytes()

    outside_file = tmp_path / "机密外泄测试.txt"
    outside_file.write_text("do not read", encoding="utf-8")

    requests = [
        {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "pytest-mcp-client", "version": "1.0"},
            },
        },
        # 通知类消息：无 id，服务端绝不能返回响应
        {
            "jsonrpc": "2.0",
            "method": "notifications/initialized",
        },
        {
            "jsonrpc": "2.0",
            "id": 2,
            "method": "ping",
        },
        {
            "jsonrpc": "2.0",
            "id": 3,
            "method": "tools/list",
        },
        {
            "jsonrpc": "2.0",
            "id": 4,
            "method": "tools/call",
            "params": {"name": "gsdoc_status", "arguments": {}},
        },
        {
            "jsonrpc": "2.0",
            "id": 5,
            "method": "tools/call",
            "params": {
                "name": "workspace_inspect",
                "arguments": {"directory": str(allowed_dir)},
            },
        },
        {
            "jsonrpc": "2.0",
            "id": 6,
            "method": "tools/call",
            "params": {
                "name": "workspace_inspect",
                "arguments": {"path": str(outside_file)},
            },
        },
        # watermark_remove 默认 dry_run=True（不传 dry_run 参数）
        {
            "jsonrpc": "2.0",
            "id": 7,
            "method": "tools/call",
            "params": {
                "name": "watermark_remove",
                "arguments": {"input_path": str(docx_in_ws)},
            },
        },
        # watermark_remove 显式 dry_run=False 实际清理
        {
            "jsonrpc": "2.0",
            "id": 8,
            "method": "tools/call",
            "params": {
                "name": "watermark_remove",
                "arguments": {"input_path": str(docx_in_ws), "dry_run": False},
            },
        },
    ]

    stdin_payload = "\n".join(json.dumps(req, ensure_ascii=False) for req in requests) + "\n"

    env = os.environ.copy()
    existing_pp = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = str(SRC_DIR) if not existing_pp else f"{SRC_DIR}{os.pathsep}{existing_pp}"
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["GSDOC_HOME"] = str(isolate_gsdoc_env)
    env["GSDOC_ALLOWED_ROOTS"] = str(allowed_dir)
    env["GSDOC_ENFORCE_MCP_ROOTS"] = "1"

    proc = subprocess.run(
        [sys.executable, "-m", "gsdoc.mcp.server"],
        input=stdin_payload,
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
        timeout=30,
        check=False,
    )
    assert proc.returncode == 0, f"MCP stderr:\n{proc.stderr}"

    raw_lines = [line for line in proc.stdout.splitlines() if line.strip()]
    # 9 条输入中 1 条为 notifications/initialized，故应精确返回 8 行 JSON-RPC 响应
    assert len(raw_lines) == 8, f"Expected 8 responses, got {len(raw_lines)}: {raw_lines}"
    responses = {msg["id"]: msg for msg in (json.loads(line) for line in raw_lines)}

    # 1. initialize
    init_res = responses[1]["result"]
    assert init_res["protocolVersion"] == "2024-11-05"
    assert init_res["serverInfo"]["name"] == "gsdoc"
    assert init_res["serverInfo"]["version"] == __version__

    # 2. ping
    assert responses[2]["result"] == {}

    # 3. tools/list: 精确 9 个工具且总 Schema 体积 < 8,000 字符
    tools = responses[3]["result"]["tools"]
    tool_names = {t["name"] for t in tools}
    assert len(tools) == 9
    assert tool_names == EXPECTED_MCP_TOOLS
    schema_size = len(json.dumps(tools, ensure_ascii=False))
    assert schema_size < 8000, f"MCP tools schema too large: {schema_size} chars"

    # 4. gsdoc_status
    r4 = responses[4]["result"]
    assert r4["isError"] is False
    status_payload = json.loads(r4["content"][0]["text"])
    assert status_payload["ok"] is True
    assert status_payload["details"]["enforce_mcp_roots"] is True
    assert str(allowed_dir.resolve()) in status_payload["details"]["allowed_roots"]

    # 5. workspace_inspect (白名单内目录)
    r5 = responses[5]["result"]
    assert r5["isError"] is False
    ws_payload = json.loads(r5["content"][0]["text"])
    assert ws_payload["ok"] is True
    names_listed = [item["name"] for item in ws_payload["details"]["items"]]
    assert "合同草案.docx" in names_listed

    # 6. workspace_inspect (白名单外文件 -> 被 PathGuard 拦截)
    r6 = responses[6]["result"]
    assert r6["isError"] is True
    blocked_payload = json.loads(r6["content"][0]["text"])
    assert blocked_payload["ok"] is False
    assert blocked_payload["error_code"] == "SECURITY_VIOLATION"

    # 7. watermark_remove 默认 dry_run=True
    r7 = responses[7]["result"]
    assert r7["isError"] is False
    wm_dry = json.loads(r7["content"][0]["text"])
    assert wm_dry["ok"] is True
    assert wm_dry["details"]["dry_run"] is True
    assert wm_dry["details"]["candidate_count"] == 2
    assert wm_dry["outputs"] == []
    assert docx_in_ws.read_bytes() == orig_bytes

    # 8. watermark_remove 显式 dry_run=False
    r8 = responses[8]["result"]
    assert r8["isError"] is False
    wm_apply = json.loads(r8["content"][0]["text"])
    assert wm_apply["ok"] is True
    assert wm_apply["details"]["dry_run"] is False
    assert wm_apply["details"]["removed_count"] == 2
    out_docx = Path(wm_apply["outputs"][0])
    assert out_docx.is_file()
    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        hdr_xml = zf.read("word/header1.xml").decode("utf-8")
    assert "内部机密" not in hdr_xml
    assert "星河科技有限公司" in doc_xml
    assert docx_in_ws.read_bytes() == orig_bytes

    # 9. 审计日志已记录全部 5 次 tools/call
    audit_path = isolate_gsdoc_env / "audit.jsonl"
    assert audit_path.is_file()
    audit_records = [
        json.loads(line)
        for line in audit_path.read_text(encoding="utf-8").strip().splitlines()
    ]
    mcp_records = [r for r in audit_records if r["source"] == "mcp"]
    assert len(mcp_records) == 5
    assert any(r["details"].get("error_code") == "SECURITY_VIOLATION" and not r["ok"] for r in mcp_records)
    assert any(r["details"].get("tool") == "watermark_remove" and r["outputs"] for r in mcp_records)
