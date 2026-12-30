"""gsdoc 本地桌面 GUI 后端（FastAPI）。"""

from __future__ import annotations

import json
import os
import re
import secrets
import shutil
import sys
import threading
import time
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import quote, urlsplit

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from gsdoc import __version__
from gsdoc.config import (
    detect_engines,
    get_gsdoc_home,
    load_config,
    normalize_win_path,
    save_config,
)
from gsdoc.core.docx_ops import docx_fill_template, docx_inspect, docx_normalize_style
from gsdoc.core.office_convert import office_convert
from gsdoc.core.pdf_ops import (
    pdf_compress,
    pdf_merge,
    pdf_protect,
    pdf_rotate,
    pdf_split,
    pdf_to_images,
)
from gsdoc.core.watermark import remove_watermark
from gsdoc.core.xlsx_ops import xlsx_merge
from gsdoc.security import PathGuard, write_audit_log
from gsdoc.types import ActionResult, GsdocError, error_result

_JOB_ID_RE = re.compile(r"^[A-Za-z0-9]+$")
_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_KEYWORDS_SPLIT_RE = re.compile(r"[,，;；\r\n]+")
_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)
_UPLOAD_CHUNK_BYTES = 1024 * 1024
_DEFAULT_MAX_UPLOAD_MB = 500
_CLEANUP_INTERVAL_SECONDS = 600.0
_CLEANUP_LOCK = threading.Lock()
_LAST_CLEANUP_BY_ROOT: dict[str, float] = {}
_ALLOWED_LOCAL_HOSTS = frozenset({"localhost", "127.0.0.1", "::1", "[::1]", "testserver"})
_STATE_CHANGING_METHODS = frozenset({"POST", "PUT", "PATCH", "DELETE"})


class ConfigUpdatePayload(BaseModel):
    """GUI 本机设置更新请求体。"""

    default_workspace: str = ""
    allowed_roots: list[str] = Field(default_factory=list)
    enforce_mcp_roots: bool = True
    vlm_base_url: str = ""
    vlm_model: str = ""
    vlm_api_key: str = ""
    clear_vlm_api_key: bool = False


class WatermarkApplyPayload(BaseModel):
    """水印两步确认：第二步清理请求体。"""

    staged_id: str
    keywords: str = ""


def _resolve_static_dir() -> Path:
    """定位前端静态资源目录，同时兼容源码运行与 PyInstaller 打包布局。"""
    meipass = getattr(sys, "_MEIPASS", None)
    if getattr(sys, "frozen", False) and meipass:
        frozen_dir = Path(meipass) / "gsdoc" / "gui" / "static"
        if frozen_dir.is_dir():
            return frozen_dir
    return Path(__file__).resolve().parent / "static"


def _get_jobs_root() -> Path:
    """获取 GUI 会话临时任务工作区根目录（<GSDOC_HOME>/gui_jobs）。"""
    root = get_gsdoc_home() / "gui_jobs"
    root.mkdir(parents=True, exist_ok=True)
    return root


def _cleanup_old_jobs(
    jobs_root: Path,
    *,
    max_age_seconds: int = 24 * 3600,
    max_jobs: int = 100,
) -> None:
    """清理过期或超出数量上限的临时 GUI 任务目录，防止磁盘无限增长。"""
    if not jobs_root.is_dir():
        return
    now = time.time()
    entries: list[tuple[float, Path]] = []
    try:
        children = list(jobs_root.iterdir())
    except OSError:
        return

    for child in children:
        if not child.is_dir():
            continue
        try:
            mtime = child.stat().st_mtime
        except OSError:
            continue
        if max_age_seconds >= 0 and (now - mtime) > max_age_seconds:
            shutil.rmtree(child, ignore_errors=True)
        else:
            entries.append((mtime, child))

    if max_jobs >= 0 and len(entries) > max_jobs:
        entries.sort(key=lambda item: item[0])
        excess = len(entries) - max_jobs
        for _, old_dir in entries[:excess]:
            shutil.rmtree(old_dir, ignore_errors=True)


def _maybe_cleanup_old_jobs(jobs_root: Path) -> None:
    key = str(jobs_root.resolve(strict=False))
    now = time.monotonic()
    with _CLEANUP_LOCK:
        last = _LAST_CLEANUP_BY_ROOT.get(key, 0.0)
        if now - last < _CLEANUP_INTERVAL_SECONDS:
            return
        _LAST_CLEANUP_BY_ROOT[key] = now
    _cleanup_old_jobs(jobs_root)


def _get_max_upload_mb() -> int:
    raw = os.environ.get("GSDOC_MAX_UPLOAD_MB", "").strip()
    if not raw:
        return _DEFAULT_MAX_UPLOAD_MB
    try:
        val = int(raw)
        return val if val > 0 else _DEFAULT_MAX_UPLOAD_MB
    except ValueError:
        return _DEFAULT_MAX_UPLOAD_MB


def _extract_host_without_port(host_header: str) -> str:
    raw = host_header.strip().lower()
    if not raw:
        return ""
    if raw.startswith("["):
        end = raw.find("]")
        return raw[: end + 1] if end != -1 else raw
    return raw.split(":", 1)[0]


def _is_allowed_local_origin(origin_header: str) -> bool:
    try:
        parsed = urlsplit(origin_header.strip())
    except ValueError:
        return False
    if parsed.scheme not in ("http", "https"):
        return False
    hostname = (parsed.hostname or "").lower()
    return hostname in ("127.0.0.1", "localhost", "::1")


def _new_job_id() -> str:
    return secrets.token_hex(12)


def _is_valid_job_id(job_id: str) -> bool:
    return bool(job_id and _JOB_ID_RE.fullmatch(job_id))


def _is_safe_download_filename(filename: str) -> bool:
    if not filename or filename in (".", ".."):
        return False
    if "/" in filename or "\\" in filename or "\x00" in filename:
        return False
    return Path(filename).name == filename


def _sanitize_filename(filename: str | None, *, default_name: str = "upload.bin") -> str:
    """清洗上传文件名，剥离路径片段、防 Windows 保留设备名并限制长度，完整保留中文字符。"""
    raw = (filename or "").strip()
    if not raw:
        return default_name
    # 兼容 Windows 路径分隔符，避免 Linux 上反斜杠被当作普通文件名字符
    base = raw.replace("\\", "/").split("/")[-1].strip()
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("_", base).strip(" .")
    if not cleaned or cleaned in (".", ".."):
        return default_name

    parsed = Path(cleaned)
    stem = parsed.stem.strip(" .")
    suffix = parsed.suffix[:20] if parsed.suffix else ""
    if not stem:
        stem = Path(default_name).stem or "upload"
    if len(stem) > 100:
        stem = stem[:100].rstrip(" .") or "upload"
    if stem.upper() in _WINDOWS_RESERVED_NAMES:
        stem = f"_{stem}"
    return f"{stem}{suffix}"


def _create_job_dirs(job_id: str | None = None) -> tuple[str, Path, Path]:
    jobs_root = _get_jobs_root()
    _maybe_cleanup_old_jobs(jobs_root)
    jid = job_id or _new_job_id()
    job_dir = jobs_root / jid
    in_dir = job_dir / "in"
    out_dir = job_dir / "out"
    in_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    return jid, in_dir, out_dir


async def _save_upload(
    upload: UploadFile,
    in_dir: Path,
    *,
    default_name: str = "upload.bin",
) -> Path:
    """以 1 MB 分块流式写入单个 UploadFile 并校验体积上限，失败自动清理残余文件。"""
    safe_name = _sanitize_filename(upload.filename, default_name=default_name)
    stem = Path(safe_name).stem or "upload"
    suffix = Path(safe_name).suffix
    target = in_dir / safe_name
    idx = 2
    while target.exists():
        target = in_dir / f"{stem}_{idx}{suffix}"
        idx += 1

    max_mb = _get_max_upload_mb()
    max_bytes = max_mb * 1024 * 1024
    total_written = 0

    try:
        with target.open("wb") as fh:
            while True:
                chunk = await upload.read(_UPLOAD_CHUNK_BYTES)
                if not chunk:
                    break
                total_written += len(chunk)
                if total_written > max_bytes:
                    raise GsdocError(
                        f"上传的文件超出体积上限（最大 {max_mb} MB）: {safe_name}",
                        code="FILE_TOO_LARGE",
                    )
                fh.write(chunk)
        if total_written == 0:
            raise GsdocError(f"上传的文件为空: {safe_name}", code="EMPTY_UPLOAD")
    except Exception:
        target.unlink(missing_ok=True)
        raise
    finally:
        await upload.close()

    return target


async def _save_uploads(
    uploads: list[UploadFile],
    in_dir: Path,
    *,
    default_ext: str = ".bin",
) -> list[Path]:
    if not uploads:
        raise GsdocError("未选择任何上传文件", code="EMPTY_UPLOAD")
    saved: list[Path] = []
    try:
        for idx, upload in enumerate(uploads, start=1):
            saved.append(await _save_upload(upload, in_dir, default_name=f"file_{idx}{default_ext}"))
        return saved
    except Exception:
        for remaining in uploads[len(saved) + 1 :]:
            try:
                await remaining.close()
            except Exception:  # noqa: BLE001
                pass
        raise


def _parse_keywords(raw: str) -> list[str] | None:
    if not raw or not raw.strip():
        return None
    items = [part.strip() for part in _KEYWORDS_SPLIT_RE.split(raw) if part.strip()]
    return items or None


def _normalize_pages_spec(raw: str) -> str | None:
    cleaned = (raw or "").replace("；", ",").replace(";", ",").strip()
    return cleaned or None


def _ensure_in_out_dir(path: Path, out_dir: Path) -> Path:
    """确保输出文件直接位于当前任务的 out_dir 下，便于统一下载。"""
    resolved_out = out_dir.resolve()
    resolved_src = path.resolve()
    if resolved_src.parent == resolved_out:
        return path
    dest = out_dir / path.name
    idx = 2
    while dest.exists():
        dest = out_dir / f"{path.stem}_{idx}{path.suffix}"
        idx += 1
    shutil.copy2(path, dest)
    return dest


def _make_download_item(job_id: str, filename: str) -> dict[str, str]:
    return {
        "name": filename,
        "url": f"/api/download/{job_id}/{quote(filename)}",
    }


def _create_zip_bundle(files: list[Path], out_dir: Path, zip_name: str) -> Path:
    """将多个输出文件打包为 ZIP 放在任务输出目录中（大小写不敏感去重，兼容 Windows 解压）。"""
    safe_zip_name = _sanitize_filename(zip_name, default_name="outputs.zip")
    if not safe_zip_name.lower().endswith(".zip"):
        safe_zip_name += ".zip"
    zip_path = out_dir / safe_zip_name
    used_arcnames: set[str] = set()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path in files:
            if not file_path.exists() or not file_path.is_file():
                continue
            arcname = file_path.name
            if arcname.lower() in used_arcnames:
                idx = 2
                while f"{file_path.stem}_{idx}{file_path.suffix}".lower() in used_arcnames:
                    idx += 1
                arcname = f"{file_path.stem}_{idx}{file_path.suffix}"
            used_arcnames.add(arcname.lower())
            zf.write(file_path, arcname=arcname)
    return zip_path


def _build_downloads(
    job_id: str,
    out_dir: Path,
    outputs: list[str],
    *,
    zip_bundle_name: str | None = None,
    zip_only: bool = False,
) -> tuple[list[dict[str, str]], Path | None]:
    """为任务输出构造 downloads 列表，并在需要时生成 ZIP 汇总包。"""
    output_paths = [
        _ensure_in_out_dir(Path(p), out_dir)
        for p in outputs
        if Path(p).exists() and Path(p).is_file()
    ]
    zip_path: Path | None = None
    downloads: list[dict[str, str]] = []

    if zip_bundle_name and output_paths:
        zip_path = _create_zip_bundle(output_paths, out_dir, zip_bundle_name)
        downloads.append(_make_download_item(job_id, zip_path.name))

    if not zip_only:
        for p in output_paths:
            if zip_path is not None and p.resolve() == zip_path.resolve():
                continue
            downloads.append(_make_download_item(job_id, p.name))

    return downloads, zip_path


def _resolve_staged_watermark_file(staged_id: str) -> tuple[Path, Path]:
    """根据 staged_id 安全查找预检阶段保存的原始文件与任务输出目录。"""
    if not _is_valid_job_id(staged_id):
        raise GsdocError("无效的水印任务编号，请重新执行第一步扫描预览。", code="INVALID_STAGED_ID")

    jobs_root = _get_jobs_root().resolve()
    job_dir = (jobs_root / staged_id).resolve()
    if not job_dir.is_relative_to(jobs_root) or not job_dir.is_dir():
        raise GsdocError("未找到对应的扫描缓存任务，请先重新执行第一步扫描预览。", code="STAGED_NOT_FOUND")

    in_dir = (job_dir / "in").resolve()
    out_dir = job_dir / "out"
    out_dir.mkdir(parents=True, exist_ok=True)

    meta_path = job_dir / "meta.json"
    if meta_path.is_file():
        try:
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
            filename = str(meta.get("filename") or "")
            if _is_safe_download_filename(filename):
                cand = (in_dir / filename).resolve()
                if cand.is_relative_to(in_dir) and cand.is_file():
                    return cand, out_dir
        except (OSError, ValueError, TypeError):
            pass

    if in_dir.is_dir():
        files = sorted(p for p in in_dir.iterdir() if p.is_file())
        if files:
            return files[0], out_dir

    raise GsdocError("扫描缓存文件已丢失，请重新上传并执行第一步扫描预览。", code="STAGED_FILE_MISSING")


def _audit_result(action: str, result: ActionResult, *, extra_details: dict[str, Any] | None = None) -> None:
    details = dict(result.details or {})
    if extra_details:
        details.update(extra_details)
    write_audit_log(
        source="gui",
        action=action,
        inputs=result.inputs,
        outputs=result.outputs,
        ok=result.ok,
        error=result.error,
        details=details,
    )


def _handle_api_error(
    action: str,
    exc: Exception,
    *,
    inputs: list[str] | None = None,
    details: dict[str, Any] | None = None,
) -> dict[str, Any]:
    err_res = error_result(action, exc, inputs=inputs)
    _audit_result(action, err_res, extra_details=details)
    return err_res.to_dict()


def create_app() -> FastAPI:
    """构建并返回 gsdoc 本地 GUI 的 FastAPI 应用实例。"""
    _cleanup_old_jobs(_get_jobs_root())

    app = FastAPI(
        title="格式文档 gsdoc 本地桌面后端",
        version=__version__,
        docs_url=None,
        redoc_url=None,
        openapi_url=None,
    )

    @app.middleware("http")
    async def _localhost_security_middleware(request: Request, call_next: Any) -> Any:
        host_header = request.headers.get("host", "")
        if host_header:
            host_only = _extract_host_without_port(host_header)
            if host_only not in _ALLOWED_LOCAL_HOSTS:
                err = GsdocError("拒绝来自非本地 Host 的访问请求", code="FORBIDDEN_HOST")
                return JSONResponse(status_code=403, content=error_result("security", err).to_dict())

        if request.method.upper() in _STATE_CHANGING_METHODS:
            origin = request.headers.get("origin")
            if origin and not _is_allowed_local_origin(origin):
                err = GsdocError("拒绝来自非本地 Origin 的跨站请求", code="FORBIDDEN_ORIGIN")
                return JSONResponse(status_code=403, content=error_result("security", err).to_dict())

        return await call_next(request)

    static_dir = _resolve_static_dir()
    if static_dir.is_dir():
        app.mount("/static", StaticFiles(directory=str(static_dir)), name="static")

    @app.exception_handler(RequestValidationError)
    async def _validation_exception_handler(_request: Request, exc: RequestValidationError) -> JSONResponse:
        err = GsdocError(f"请求参数校验失败: {exc}", code="VALIDATION_ERROR")
        return JSONResponse(status_code=422, content=error_result("validation", err).to_dict())

    @app.exception_handler(Exception)
    async def _unhandled_exception_handler(_request: Request, exc: Exception) -> JSONResponse:
        payload = _handle_api_error("server", exc)
        return JSONResponse(status_code=500, content=payload)

    @app.get("/")
    async def index() -> FileResponse:
        index_path = static_dir / "index.html"
        if not index_path.is_file():
            raise HTTPException(status_code=404, detail="前端页面 index.html 不存在")
        return FileResponse(index_path)

    @app.get("/api/status")
    async def api_status() -> dict[str, Any]:
        try:
            cfg = load_config().to_safe_dict()
            engines = await run_in_threadpool(detect_engines)
            return {
                "ok": True,
                "version": __version__,
                "config": cfg,
                "engines": engines,
            }
        except Exception as exc:
            return _handle_api_error("status", exc)

    @app.post("/api/config")
    async def api_config(payload: ConfigUpdatePayload) -> dict[str, Any]:
        try:
            cfg = load_config()
            raw_ws = payload.default_workspace.strip()
            cfg.default_workspace = str(normalize_win_path(raw_ws)) if raw_ws else ""
            cfg.allowed_roots = [
                str(normalize_win_path(r))
                for r in payload.allowed_roots
                if isinstance(r, str) and r.strip()
            ]
            cfg.enforce_mcp_roots = bool(payload.enforce_mcp_roots)
            cfg.vlm.base_url = payload.vlm_base_url.strip()
            cfg.vlm.model = payload.vlm_model.strip()

            if payload.clear_vlm_api_key:
                cfg.vlm.api_key = ""
            else:
                # 留空时保留原有 API Key，不清空已保存密钥
                new_api_key = payload.vlm_api_key.strip()
                if new_api_key:
                    cfg.vlm.api_key = new_api_key

            cfg_path = save_config(cfg)
            safe_cfg = cfg.to_safe_dict()
            write_audit_log(
                source="gui",
                action="config_save",
                inputs=[],
                outputs=[str(cfg_path)],
                ok=True,
                details={
                    "default_workspace": cfg.default_workspace,
                    "allowed_roots_count": len(cfg.allowed_roots),
                    "enforce_mcp_roots": cfg.enforce_mcp_roots,
                    "vlm_configured": cfg.effective_vlm().is_configured(),
                },
            )
            return {"ok": True, "config": safe_cfg}
        except Exception as exc:
            return _handle_api_error("config_save", exc)

    @app.post("/api/pdf/compress")
    async def api_pdf_compress(
        file: UploadFile = File(...),
        level: str = Form("balanced"),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                pdf_compress,
                src,
                output_path=out_dir,
                level=level,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("pdf_compress", result, extra_details={"job_id": job_id})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_compress", exc, inputs=inputs)

    @app.post("/api/pdf/merge")
    async def api_pdf_merge(
        files: list[UploadFile] = File(...),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            srcs = await _save_uploads(files, in_dir, default_ext=".pdf")
            inputs = [str(p) for p in srcs]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                pdf_merge,
                srcs,
                output_path=out_dir,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("pdf_merge", result, extra_details={"job_id": job_id})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_merge", exc, inputs=inputs)

    @app.post("/api/pdf/split")
    async def api_pdf_split(
        file: UploadFile = File(...),
        ranges: str = Form(""),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                pdf_split,
                src,
                output_dir=out_dir,
                ranges=ranges.strip() or None,
                guard=guard,
            )
            zip_name = f"{src.stem}_split.zip" if len(result.outputs) > 1 else None
            downloads, zip_path = _build_downloads(
                job_id,
                out_dir,
                result.outputs,
                zip_bundle_name=zip_name,
            )
            extra = {"job_id": job_id}
            if zip_path is not None:
                extra["zip_bundle"] = str(zip_path)
            _audit_result("pdf_split", result, extra_details=extra)
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_split", exc, inputs=inputs)

    @app.post("/api/pdf/to-images")
    async def api_pdf_to_images(
        file: UploadFile = File(...),
        dpi: int = Form(150),
        pages: str = Form(""),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                pdf_to_images,
                src,
                output_dir=out_dir,
                dpi=dpi,
                pages=_normalize_pages_spec(pages),
                guard=guard,
            )
            downloads, zip_path = _build_downloads(
                job_id,
                out_dir,
                result.outputs,
                zip_bundle_name=f"{src.stem}_images.zip",
                zip_only=True,
            )
            # 打包完成后清理散落的中间图片文件，避免双倍磁盘占用
            if zip_path is not None:
                resolved_zip = zip_path.resolve()
                for item in out_dir.iterdir():
                    if item.is_file() and item.resolve() != resolved_zip:
                        item.unlink(missing_ok=True)
            extra = {"job_id": job_id}
            if zip_path is not None:
                extra["zip_bundle"] = str(zip_path)
            _audit_result("pdf_to_images", result, extra_details=extra)
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_to_images", exc, inputs=inputs)

    @app.post("/api/pdf/rotate")
    async def api_pdf_rotate(
        file: UploadFile = File(...),
        angle: int = Form(90),
        pages: str = Form(""),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                pdf_rotate,
                src,
                angle=angle,
                output_path=out_dir,
                pages=_normalize_pages_spec(pages),
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("pdf_rotate", result, extra_details={"job_id": job_id, "angle": angle})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_rotate", exc, inputs=inputs)

    @app.post("/api/pdf/protect")
    async def api_pdf_protect(
        file: UploadFile = File(...),
        mode: str = Form("encrypt"),
        password: str = Form(""),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()
            norm_mode = mode.strip().lower()

            if norm_mode == "decrypt":
                result = await run_in_threadpool(
                    pdf_protect,
                    src,
                    output_path=out_dir,
                    mode="decrypt",
                    decrypt_password=password,
                    force=True,
                    guard=guard,
                )
            else:
                result = await run_in_threadpool(
                    pdf_protect,
                    src,
                    output_path=out_dir,
                    mode=norm_mode,
                    user_password=password,
                    force=True,
                    guard=guard,
                )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("pdf_protect", result, extra_details={"job_id": job_id, "mode": norm_mode})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("pdf_protect", exc, inputs=inputs)

    @app.post("/api/watermark/preview")
    async def api_watermark_preview(
        file: UploadFile = File(...),
        keywords: str = Form(""),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            staged_id, in_dir, _out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.pdf")
            inputs = [str(src)]

            meta_path = job_dir / "meta.json"
            meta_path.write_text(
                json.dumps({"filename": src.name}, ensure_ascii=False),
                encoding="utf-8",
            )

            kw_list = _parse_keywords(keywords)
            guard = PathGuard.unrestricted()
            result = await run_in_threadpool(
                remove_watermark,
                src,
                dry_run=True,
                keywords=kw_list,
                guard=guard,
            )
            _audit_result("watermark_preview", result, extra_details={"staged_id": staged_id})
            return result.to_dict() | {"staged_id": staged_id}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("watermark_preview", exc, inputs=inputs)

    @app.post("/api/watermark/apply")
    async def api_watermark_apply(payload: WatermarkApplyPayload) -> dict[str, Any]:
        inputs: list[str] = []
        try:
            src, out_dir = _resolve_staged_watermark_file(payload.staged_id)
            inputs = [str(src)]
            kw_list = _parse_keywords(payload.keywords)
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                remove_watermark,
                src,
                output_path=out_dir,
                dry_run=False,
                keywords=kw_list,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(payload.staged_id, out_dir, result.outputs)
            _audit_result("watermark_apply", result, extra_details={"staged_id": payload.staged_id})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            return _handle_api_error("watermark_apply", exc, inputs=inputs)

    @app.post("/api/convert")
    async def api_convert(
        file: UploadFile = File(...),
        to: str = Form("docx"),
        mode: str = Form("auto"),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.bin")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                office_convert,
                src,
                to=to,
                output_path=out_dir,
                output_dir=out_dir,
                mode=mode,
                force=True,
                guard=guard,
            )
            safe_to = _sanitize_filename(to.strip().lower().lstrip("."), default_name="converted")
            zip_name = f"{src.stem}_{safe_to}.zip" if len(result.outputs) > 1 else None
            downloads, zip_path = _build_downloads(
                job_id,
                out_dir,
                result.outputs,
                zip_bundle_name=zip_name,
            )
            extra = {"job_id": job_id, "to": to, "mode": mode}
            if zip_path is not None:
                extra["zip_bundle"] = str(zip_path)
            _audit_result("office_convert", result, extra_details=extra)
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("office_convert", exc, inputs=inputs)

    @app.post("/api/office/docx-inspect")
    async def api_office_docx_inspect(
        file: UploadFile = File(...),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, _out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="template.docx")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(docx_inspect, src, guard=guard)
            _audit_result("docx_inspect", result, extra_details={"job_id": job_id})
            return result.to_dict()
        except Exception as exc:
            return _handle_api_error("docx_inspect", exc, inputs=inputs)
        finally:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)

    @app.post("/api/office/docx-fill")
    async def api_office_docx_fill(
        file: UploadFile = File(...),
        replacements_json: str = Form("{}"),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="template.docx")
            inputs = [str(src)]

            try:
                parsed = json.loads(replacements_json or "{}")
            except json.JSONDecodeError as exc:
                raise GsdocError(f"替换变量 JSON 格式错误: {exc}", code="INVALID_JSON") from exc
            if not isinstance(parsed, dict):
                raise GsdocError("replacements_json 必须为 JSON 对象（键值映射）", code="INVALID_JSON")
            replacements = {str(k): "" if v is None else str(v) for k, v in parsed.items()}

            guard = PathGuard.unrestricted()
            result = await run_in_threadpool(
                docx_fill_template,
                src,
                replacements=replacements,
                output_path=out_dir,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("docx_fill_template", result, extra_details={"job_id": job_id})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("docx_fill_template", exc, inputs=inputs)

    @app.post("/api/office/docx-normalize")
    async def api_office_docx_normalize(
        file: UploadFile = File(...),
        preset: str = Form("standard_cn"),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            src = await _save_upload(file, in_dir, default_name="document.docx")
            inputs = [str(src)]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                docx_normalize_style,
                src,
                output_path=out_dir,
                preset=preset,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("docx_normalize_style", result, extra_details={"job_id": job_id, "preset": preset})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("docx_normalize_style", exc, inputs=inputs)

    @app.post("/api/office/xlsx-merge")
    async def api_office_xlsx_merge(
        files: list[UploadFile] = File(...),
        mode: str = Form("append_rows"),
    ) -> dict[str, Any]:
        inputs: list[str] = []
        job_dir: Path | None = None
        try:
            job_id, in_dir, out_dir = _create_job_dirs()
            job_dir = in_dir.parent
            srcs = await _save_uploads(files, in_dir, default_ext=".xlsx")
            inputs = [str(p) for p in srcs]
            guard = PathGuard.unrestricted()

            result = await run_in_threadpool(
                xlsx_merge,
                srcs,
                output_path=out_dir,
                mode=mode,
                force=True,
                guard=guard,
            )
            downloads, _ = _build_downloads(job_id, out_dir, result.outputs)
            _audit_result("xlsx_merge", result, extra_details={"job_id": job_id, "mode": mode})
            return result.to_dict() | {"downloads": downloads}
        except Exception as exc:
            if job_dir is not None:
                shutil.rmtree(job_dir, ignore_errors=True)
            return _handle_api_error("xlsx_merge", exc, inputs=inputs)

    @app.get("/api/download/{job_id}/{filename}")
    async def api_download(job_id: str, filename: str) -> FileResponse:
        if not _is_valid_job_id(job_id) or not _is_safe_download_filename(filename):
            raise HTTPException(status_code=400, detail="非法的下载路径参数")

        jobs_root = _get_jobs_root().resolve()
        out_dir = (jobs_root / job_id / "out").resolve()
        if not out_dir.is_relative_to(jobs_root) or not out_dir.is_dir():
            raise HTTPException(status_code=404, detail="下载任务不存在或已过期")

        target = (out_dir / filename).resolve()
        if not target.is_relative_to(out_dir) or not target.is_file():
            raise HTTPException(status_code=404, detail="文件不存在或已过期")

        return FileResponse(
            path=target,
            filename=filename,
            content_disposition_type="attachment",
        )

    return app

