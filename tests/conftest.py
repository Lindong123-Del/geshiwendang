"""gsdoc 测试公共夹具、纯标准库中文 DOCX 构造器与轻量 ASGI 客户端。"""

from __future__ import annotations

import importlib.util
import json
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlsplit

import anyio
import pytest

HAS_FITZ = importlib.util.find_spec("fitz") is not None
HAS_PIKEPDF = importlib.util.find_spec("pikepdf") is not None
HAS_PDFPLUMBER = importlib.util.find_spec("pdfplumber") is not None
HAS_DOCX = importlib.util.find_spec("docx") is not None
HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None
HAS_PPTX = importlib.util.find_spec("pptx") is not None
HAS_LXML = importlib.util.find_spec("lxml") is not None

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"

_GSDOC_ENV_VARS = (
    "GSDOC_HOME",
    "GSDOC_ALLOWED_ROOTS",
    "GSDOC_ENFORCE_MCP_ROOTS",
    "GSDOC_VLM_BASE_URL",
    "GSDOC_VLM_API_KEY",
    "GSDOC_VLM_MODEL",
    "GSDOC_VLM_TIMEOUT",
)


@pytest.fixture(autouse=True)
def isolate_gsdoc_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """隔离每个测试的 GSDOC_HOME 与全部环境变量，避免污染本机 ~/.gsdoc。"""
    for var in _GSDOC_ENV_VARS:
        monkeypatch.delenv(var, raising=False)
    gsdoc_home = tmp_path / ".gsdoc_home"
    gsdoc_home.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("GSDOC_HOME", str(gsdoc_home))
    return gsdoc_home


def build_watermarked_docx(
    target_path: Path,
    *,
    body_paragraphs: list[str] | None = None,
    watermark_text: str = "内部机密 严禁外传",
    header_normal_text: str = "星河科技合同页眉",
    include_background: bool = True,
    include_sdt_watermark: bool = False,
) -> Path:
    """使用纯 Python 标准库 zipfile/XML 构造含真实 Word 水印的中文 .docx 文件。"""
    paragraphs = body_paragraphs or [
        "技术服务合同（草案）",
        "甲方：星河科技有限公司",
        "乙方：蓝海数据服务有限公司",
        "本合同正文包含中文条款与金额 ￥128,000.00，用于验证水印清理后正文完整无损。",
    ]

    content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>
"""

    root_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

    doc_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>
"""

    body_xml_parts = [
        f"    <w:p><w:r><w:t>{text}</w:t></w:r></w:p>" for text in paragraphs
    ]
    bg_xml = '  <w:background w:color="ECEFF4"/>\n' if include_background else ""
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document'
        ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
        ' mc:Ignorable="w14"'
        ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">\n'
        f"{bg_xml}"
        "  <w:body>\n"
        + "\n".join(body_xml_parts)
        + "\n    <w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId1\"/></w:sectPr>\n"
        "  </w:body>\n"
        "</w:document>\n"
    )

    sdt_block = ""
    if include_sdt_watermark:
        sdt_block = (
            "  <w:sdt>\n"
            "    <w:sdtPr>\n"
            "      <w:docPartObj><w:docPartGallery w:val=\"Watermarks\"/></w:docPartObj>\n"
            "    </w:sdtPr>\n"
            "    <w:sdtContent>\n"
            "      <w:p><w:r><w:t>受控副本水印</w:t></w:r></w:p>\n"
            "    </w:sdtContent>\n"
            "  </w:sdt>\n"
        )

    header_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:hdr'
        ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:v="urn:schemas-microsoft-com:vml"'
        ' xmlns:o="urn:schemas-microsoft-com:office:office">\n'
        f"  <w:p><w:r><w:t>{header_normal_text}</w:t></w:r></w:p>\n"
        "  <w:p>\n"
        "    <w:r>\n"
        "      <w:pict>\n"
        '        <v:shape id="PowerPlusWaterMarkObject357476642"'
        ' o:spid="_x0000_s2049" type="#_x0000_t136"'
        ' style="position:absolute;width:468pt;height:117pt;rotation:315"'
        ' fillcolor="silver" stroked="f">\n'
        f'          <v:textpath style="font-family:&quot;SimSun&quot;;font-size:1pt"'
        f' string="{watermark_text}"/>\n'
        "        </v:shape>\n"
        "      </w:pict>\n"
        "    </w:r>\n"
        "  </w:p>\n"
        f"{sdt_block}"
        "</w:hdr>\n"
    )

    target_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        zf.writestr("word/header1.xml", header_xml.encode("utf-8"))
    return target_path


@dataclass
class AsgiResponse:
    """轻量 ASGI 响应对象（零 httpx 依赖）。"""

    status_code: int
    headers: list[tuple[str, str]]
    content: bytes

    @property
    def text(self) -> str:
        return self.content.decode("utf-8", errors="replace")

    def json(self) -> Any:
        return json.loads(self.content.decode("utf-8"))

    def get_header(self, name: str, default: str = "") -> str:
        lower = name.lower()
        for k, v in self.headers:
            if k.lower() == lower:
                return v
        return default


def _encode_multipart(
    *,
    fields: dict[str, str] | None = None,
    files: list[tuple[str, str, bytes, str]] | None = None,
) -> tuple[bytes, str]:
    boundary = f"----gsdocTestBoundary{uuid.uuid4().hex}"
    chunks: list[bytes] = []
    for key, val in (fields or {}).items():
        chunks.append(f"--{boundary}\r\n".encode("ascii"))
        chunks.append(f'Content-Disposition: form-data; name="{key}"\r\n\r\n'.encode())
        chunks.append(str(val).encode("utf-8"))
        chunks.append(b"\r\n")
    for field_name, filename, data, content_type in (files or []):
        chunks.append(f"--{boundary}\r\n".encode("ascii"))
        chunks.append(
            f'Content-Disposition: form-data; name="{field_name}"; filename="{filename}"\r\n'.encode()
        )
        chunks.append(f"Content-Type: {content_type}\r\n\r\n".encode("ascii"))
        chunks.append(data)
        chunks.append(b"\r\n")
    chunks.append(f"--{boundary}--\r\n".encode("ascii"))
    return b"".join(chunks), f"multipart/form-data; boundary={boundary}"


class AsgiClient:
    """基于 anyio 的轻量 ASGI 同步调用器，不依赖 httpx。"""

    def __init__(self, app: Any):
        self.app = app

    def request(
        self,
        method: str,
        url: str,
        *,
        headers: dict[str, str] | None = None,
        json_body: Any | None = None,
        data: bytes | None = None,
        multipart_fields: dict[str, str] | None = None,
        multipart_files: list[tuple[str, str, bytes, str]] | None = None,
        raw_path_override: bytes | None = None,
    ) -> AsgiResponse:
        req_headers: dict[str, str] = {k.lower(): v for k, v in (headers or {}).items()}
        body = b""

        if json_body is not None:
            body = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
            req_headers.setdefault("content-type", "application/json; charset=utf-8")
        elif multipart_fields is not None or multipart_files is not None:
            body, ctype = _encode_multipart(fields=multipart_fields, files=multipart_files)
            req_headers["content-type"] = ctype
        elif data is not None:
            body = data

        req_headers.setdefault("content-length", str(len(body)))
        req_headers.setdefault("host", "127.0.0.1:8000")

        parts = urlsplit(url)
        raw_path = raw_path_override if raw_path_override is not None else parts.path.encode("ascii")
        decoded_path = unquote(parts.path)
        query_string = parts.query.encode("ascii")

        scope: dict[str, Any] = {
            "type": "http",
            "asgi": {"version": "3.0", "spec_version": "2.3"},
            "http_version": "1.1",
            "method": method.upper(),
            "scheme": "http",
            "path": decoded_path,
            "raw_path": raw_path,
            "root_path": "",
            "query_string": query_string,
            "headers": [(k.encode("latin-1"), v.encode("latin-1")) for k, v in req_headers.items()],
            "client": ("127.0.0.1", 54321),
            "server": ("127.0.0.1", 8000),
        }

        async def _call() -> AsgiResponse:
            sent_body = False
            response_done = anyio.Event()
            status_code = 500
            resp_headers: list[tuple[str, str]] = []
            body_chunks: list[bytes] = []

            async def receive() -> dict[str, Any]:
                nonlocal sent_body
                if not sent_body:
                    sent_body = True
                    return {"type": "http.request", "body": body, "more_body": False}
                await response_done.wait()
                return {"type": "http.disconnect"}

            async def send(message: dict[str, Any]) -> None:
                nonlocal status_code, resp_headers
                if message["type"] == "http.response.start":
                    status_code = int(message["status"])
                    resp_headers = [
                        (k.decode("latin-1"), v.decode("latin-1"))
                        for k, v in message.get("headers", [])
                    ]
                elif message["type"] == "http.response.body":
                    chunk = message.get("body", b"")
                    if chunk:
                        body_chunks.append(chunk)
                    if not message.get("more_body", False):
                        response_done.set()

            await self.app(scope, receive, send)
            return AsgiResponse(
                status_code=status_code,
                headers=resp_headers,
                content=b"".join(body_chunks),
            )

        return anyio.run(_call)

    def get(self, url: str, **kwargs: Any) -> AsgiResponse:
        return self.request("GET", url, **kwargs)

    def post(self, url: str, **kwargs: Any) -> AsgiResponse:
        return self.request("POST", url, **kwargs)


@pytest.fixture
def asgi_client() -> AsgiClient:
    from gsdoc.gui.app import create_app

    return AsgiClient(create_app())


@pytest.fixture
def watermarked_docx(tmp_path: Path) -> Path:
    """在临时目录生成带中文正文与标准 Word 水印的 合同草案.docx。"""
    return build_watermarked_docx(tmp_path / "合同草案.docx")
