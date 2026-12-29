"""FastAPI 本地桌面 GUI 后端端到端测试（纯 anyio ASGI，零 httpx 依赖，全量常驻运行）。"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from gsdoc import __version__
from gsdoc.config import load_config
from tests.conftest import AsgiClient, build_watermarked_docx


def test_gui_static_index_and_assets(asgi_client: AsgiClient) -> None:
    resp_index = asgi_client.get("/")
    assert resp_index.status_code == 200
    assert "text/html" in resp_index.get_header("content-type")
    assert "gsdoc" in resp_index.text or "格式文档" in resp_index.text

    resp_js = asgi_client.get("/static/app.js")
    assert resp_js.status_code == 200
    assert len(resp_js.content) > 100

    resp_css = asgi_client.get("/static/styles.css")
    assert resp_css.status_code == 200
    assert len(resp_css.content) > 50


def test_gui_api_status_and_config_preserves_vlm_key(
    asgi_client: AsgiClient, tmp_path: Path
) -> None:
    status_resp = asgi_client.get("/api/status")
    assert status_resp.status_code == 200
    status_data = status_resp.json()
    assert status_data["ok"] is True
    assert status_data["version"] == __version__
    assert "pymupdf" in status_data["engines"]
    assert "config" in status_data

    ws = tmp_path / "桌面工作区"
    ws.mkdir()

    # 首次保存：写入完整 VLM API Key
    save_resp1 = asgi_client.post(
        "/api/config",
        json_body={
            "default_workspace": str(ws),
            "allowed_roots": [str(ws)],
            "enforce_mcp_roots": True,
            "vlm_base_url": "http://127.0.0.1:8088/v1",
            "vlm_model": "gemini-2.5-flash",
            "vlm_api_key": "sk-gui-secret-12345678",
        },
    )
    assert save_resp1.status_code == 200
    data1 = save_resp1.json()
    assert data1["ok"] is True
    assert data1["config"]["vlm"]["configured"] is True
    assert data1["config"]["vlm"]["has_api_key"] is True
    assert data1["config"]["vlm"]["api_key_masked"] == "sk-g...5678"
    assert "1234" not in save_resp1.text

    # 二次保存：vlm_api_key 留空时必须保留原 API Key，不得清空
    save_resp2 = asgi_client.post(
        "/api/config",
        json_body={
            "default_workspace": str(ws),
            "allowed_roots": [str(ws)],
            "enforce_mcp_roots": False,
            "vlm_base_url": "http://127.0.0.1:8088/v1",
            "vlm_model": "gemini-2.5-pro",
            "vlm_api_key": "",
        },
    )
    assert save_resp2.status_code == 200
    data2 = save_resp2.json()
    assert data2["ok"] is True
    assert data2["config"]["enforce_mcp_roots"] is False
    assert data2["config"]["vlm"]["model"] == "gemini-2.5-pro"
    assert data2["config"]["vlm"]["has_api_key"] is True
    assert data2["config"]["vlm"]["api_key_masked"] == "sk-g...5678"

    persisted = load_config()
    assert persisted.vlm.api_key == "sk-gui-secret-12345678"
    assert persisted.vlm.model == "gemini-2.5-pro"


def test_gui_watermark_preview_apply_and_download_chinese_docx(
    asgi_client: AsgiClient, tmp_path: Path
) -> None:
    src = build_watermarked_docx(
        tmp_path / "测试合同.docx",
        body_paragraphs=[
            "软件采购与实施协议",
            "甲方：东方云数科技有限公司",
            "乙方：星辰软件工程有限公司",
        ],
        watermark_text="机密草案 切勿外发",
    )
    docx_bytes = src.read_bytes()

    # Step 1: POST /api/watermark/preview
    preview_resp = asgi_client.post(
        "/api/watermark/preview",
        multipart_fields={"keywords": "机密草案"},
        multipart_files=[
            (
                "file",
                "测试合同.docx",
                docx_bytes,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        ],
    )
    assert preview_resp.status_code == 200
    preview_data = preview_resp.json()
    assert preview_data["ok"] is True
    assert preview_data["details"]["dry_run"] is True
    assert preview_data["details"]["candidate_count"] == 2
    staged_id = preview_data["staged_id"]
    assert staged_id and staged_id.isalnum()

    # Step 2: POST /api/watermark/apply
    apply_resp = asgi_client.post(
        "/api/watermark/apply",
        json_body={"staged_id": staged_id, "keywords": "机密草案"},
    )
    assert apply_resp.status_code == 200
    apply_data = apply_resp.json()
    assert apply_data["ok"] is True
    assert apply_data["details"]["dry_run"] is False
    assert apply_data["details"]["removed_count"] == 2
    assert len(apply_data["downloads"]) == 1

    download_item = apply_data["downloads"][0]
    assert download_item["name"].endswith("_nowm.docx")
    assert download_item["url"].startswith(f"/api/download/{staged_id}/")

    # Step 3: GET /api/download/{job_id}/{filename}
    dl_resp = asgi_client.get(download_item["url"])
    assert dl_resp.status_code == 200
    assert "attachment" in dl_resp.get_header("content-disposition").lower()

    with zipfile.ZipFile(io.BytesIO(dl_resp.content), "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        hdr_xml = zf.read("word/header1.xml").decode("utf-8")
    assert "机密草案" not in hdr_xml
    assert "PowerPlusWaterMarkObject" not in hdr_xml
    assert "background" not in doc_xml.lower()
    assert "东方云数科技有限公司" in doc_xml
    assert "星辰软件工程有限公司" in doc_xml


def test_gui_download_and_staged_id_reject_path_traversal(asgi_client: AsgiClient) -> None:
    # 非法 job_id（含非字母数字字符）
    r_bad_job = asgi_client.get("/api/download/bad_job-id!/file.docx")
    assert r_bad_job.status_code == 400

    # job_id 目录穿越尝试
    r_trav_job = asgi_client.get("/api/download/..%2Fetc/passwd")
    assert r_trav_job.status_code in (400, 404)

    # filename 为 ".."
    r_dotdot = asgi_client.get("/api/download/abc123def456/..")
    assert r_dotdot.status_code in (400, 404)

    # filename 含反斜杠路径穿越（编码为 %5C）
    r_bslash = asgi_client.get("/api/download/abc123def456/..%5Csecret.txt")
    assert r_bslash.status_code == 400

    # filename 含斜杠路径穿越（编码为 %2F）
    r_slash = asgi_client.get("/api/download/abc123def456/..%2Fsecret.txt")
    assert r_slash.status_code in (400, 404)

    # 合法格式但不存在的任务 -> 404
    r_missing = asgi_client.get("/api/download/abcdef123456/missing.docx")
    assert r_missing.status_code == 404

    # /api/watermark/apply 拒绝非法 staged_id
    r_bad_staged = asgi_client.post(
        "/api/watermark/apply",
        json_body={"staged_id": "../escape", "keywords": ""},
    )
    assert r_bad_staged.status_code == 200
    bad_data = r_bad_staged.json()
    assert bad_data["ok"] is False
    assert bad_data["error_code"] == "INVALID_STAGED_ID"
