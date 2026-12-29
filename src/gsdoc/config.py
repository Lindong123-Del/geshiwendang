"""gsdoc 本地配置管理、工作区自动探测与可选外部引擎发现。"""

from __future__ import annotations

import importlib.util
import json
import os
import platform
import shutil
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any


def get_gsdoc_home() -> Path:
    """获取 gsdoc 本地状态目录（~/.gsdoc 或 GSDOC_HOME）。"""
    env_home = os.environ.get("GSDOC_HOME")
    home = Path(env_home).expanduser() if env_home else (Path.home() / ".gsdoc")
    home.mkdir(parents=True, exist_ok=True)
    return home


def get_config_path() -> Path:
    return get_gsdoc_home() / "config.json"


def get_audit_log_path() -> Path:
    return get_gsdoc_home() / "audit.jsonl"


def get_models_cache_dir() -> Path:
    cache_dir = get_gsdoc_home() / "models"
    cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir


def normalize_win_path(p: str | Path) -> Path:
    """规范化路径；在 Windows 上统一大写盘符。"""
    raw = str(p).strip().strip('"').strip("'")
    if len(raw) >= 2 and raw[1] == ":" and raw[0].isalpha():
        raw = raw[0].upper() + raw[1:]
    return Path(raw).expanduser()


def detect_ai_office_workspace() -> Path | None:
    """自动探测 Google Drive 虚拟盘或用户目录下的 AI-Office-Workspace。"""
    candidates: list[Path] = []
    if platform.system() == "Windows":
        for drive in ("G", "D", "E", "F", "C"):
            root = Path(f"{drive}:\\")
            if not root.exists():
                continue
            for sub in (
                "AI-Office-Workspace",
                "My Drive\\AI-Office-Workspace",
                "我的云端硬盘\\AI-Office-Workspace",
                "Shared drives\\AI-Office-Workspace",
            ):
                candidates.append(root / sub)
    candidates.extend(
        [
            Path.home() / "AI-Office-Workspace",
            Path.home() / "Documents" / "AI-Office-Workspace",
            Path.home() / "Desktop" / "AI-Office-Workspace",
        ]
    )
    for cand in candidates:
        try:
            if cand.exists() and cand.is_dir():
                return normalize_win_path(cand.resolve())
        except OSError:
            continue
    return None


@dataclass
class VlmConfig:
    """可选 BYOK 视觉大模型配置（标准 OpenAI 兼容协议，如本地 Magpie 网关 / Gemini / DeepSeek）。"""

    base_url: str = ""
    api_key: str = ""
    model: str = ""
    timeout_seconds: int = 120

    def is_configured(self) -> bool:
        return bool(self.base_url.strip() and self.model.strip())

    def masked_dict(self) -> dict[str, Any]:
        key = self.api_key or ""
        masked = ""
        if len(key) > 8:
            masked = f"{key[:4]}...{key[-4:]}"
        elif key:
            masked = "****"
        return {
            "base_url": self.base_url,
            "api_key_masked": masked,
            "has_api_key": bool(key),
            "model": self.model,
            "timeout_seconds": self.timeout_seconds,
            "configured": self.is_configured(),
        }


@dataclass
class GsdocConfig:
    """gsdoc 持久化本地配置。"""

    default_workspace: str = ""
    allowed_roots: list[str] = field(default_factory=list)
    enforce_mcp_roots: bool = True
    vlm: VlmConfig = field(default_factory=VlmConfig)

    def resolved_allowed_roots(self) -> list[Path]:
        """合并环境变量 GSDOC_ALLOWED_ROOTS、配置文件与自动探测的工作区。"""
        raw_items: list[str] = []
        env_roots = os.environ.get("GSDOC_ALLOWED_ROOTS", "").strip()
        if env_roots:
            sep = ";" if ";" in env_roots else (os.pathsep if os.pathsep in env_roots else ",")
            raw_items.extend([item.strip() for item in env_roots.split(sep) if item.strip()])
        raw_items.extend([item for item in self.allowed_roots if item.strip()])
        if self.default_workspace.strip():
            raw_items.append(self.default_workspace.strip())

        if not raw_items:
            detected = detect_ai_office_workspace()
            if detected:
                raw_items.append(str(detected))

        seen: set[str] = set()
        result: list[Path] = []
        for item in raw_items:
            p = normalize_win_path(item).resolve(strict=False)
            key = str(p).lower() if platform.system() == "Windows" else str(p)
            if key not in seen:
                seen.add(key)
                result.append(p)
        return result

    def effective_vlm(self) -> VlmConfig:
        """环境变量优先于本地 config.json。"""
        return VlmConfig(
            base_url=os.environ.get("GSDOC_VLM_BASE_URL", self.vlm.base_url).strip(),
            api_key=os.environ.get("GSDOC_VLM_API_KEY", self.vlm.api_key).strip(),
            model=os.environ.get("GSDOC_VLM_MODEL", self.vlm.model).strip(),
            timeout_seconds=int(
                os.environ.get("GSDOC_VLM_TIMEOUT", str(self.vlm.timeout_seconds or 120))
            ),
        )

    def to_safe_dict(self) -> dict[str, Any]:
        return {
            "config_path": str(get_config_path()),
            "audit_log_path": str(get_audit_log_path()),
            "default_workspace": self.default_workspace,
            "allowed_roots": [str(p) for p in self.resolved_allowed_roots()],
            "enforce_mcp_roots": self.enforce_mcp_roots,
            "vlm": self.effective_vlm().masked_dict(),
        }


def load_config() -> GsdocConfig:
    cfg_path = get_config_path()
    if cfg_path.exists():
        try:
            data = json.loads(cfg_path.read_text(encoding="utf-8"))
            vlm_data = data.get("vlm") or {}
            return GsdocConfig(
                default_workspace=str(data.get("default_workspace", "")),
                allowed_roots=[str(x) for x in data.get("allowed_roots", []) if x],
                enforce_mcp_roots=bool(data.get("enforce_mcp_roots", True)),
                vlm=VlmConfig(
                    base_url=str(vlm_data.get("base_url", "")),
                    api_key=str(vlm_data.get("api_key", "")),
                    model=str(vlm_data.get("model", "")),
                    timeout_seconds=int(vlm_data.get("timeout_seconds", 120)),
                ),
            )
        except (OSError, ValueError, TypeError):
            pass

    detected = detect_ai_office_workspace()
    default_ws = str(detected) if detected else ""
    return GsdocConfig(
        default_workspace=default_ws,
        allowed_roots=[default_ws] if default_ws else [],
        enforce_mcp_roots=True,
    )


def save_config(cfg: GsdocConfig) -> Path:
    cfg_path = get_config_path()
    payload = asdict(cfg)
    cfg_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return cfg_path


def _find_executable(names: list[str], extra_win_paths: list[str] | None = None) -> str | None:
    for name in names:
        found = shutil.which(name)
        if found:
            return str(normalize_win_path(found))
    if platform.system() == "Windows" and extra_win_paths:
        for candidate in extra_win_paths:
            p = Path(candidate)
            if p.exists() and p.is_file():
                return str(normalize_win_path(p))
    return None


def detect_engines() -> dict[str, dict[str, Any]]:
    """探测内置核心引擎与可选外部增强引擎的可用状态。"""
    soffice = _find_executable(
        ["soffice", "soffice.exe", "libreoffice"],
        extra_win_paths=[
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ],
    )
    gs = _find_executable(
        ["gswin64c", "gswin64c.exe", "gswin32c", "gs"],
        extra_win_paths=[],
    )
    mineru = _find_executable(["mineru", "mineru.exe"])
    rapidocr_available = importlib.util.find_spec("rapidocr_onnxruntime") is not None
    webview_available = importlib.util.find_spec("webview") is not None
    vlm_cfg = load_config().effective_vlm()

    return {
        "pymupdf": {"available": True, "bundled": True, "role": "PDF 渲染、图片压缩、文本提取、水印检测"},
        "pikepdf": {"available": True, "bundled": True, "role": "内置 libqpdf：无损压缩、合并拆分、加解密"},
        "pdfplumber": {"available": True, "bundled": True, "role": "电子版 PDF 表格精准提取"},
        "office_python": {"available": True, "bundled": True, "role": "Word / Excel / PPT 读写与模板套版"},
        "rapidocr": {
            "available": rapidocr_available,
            "bundled": False,
            "role": "轻量纯 CPU 中文扫描件 OCR（可选）",
            "install_hint": "uv pip install rapidocr-onnxruntime",
        },
        "libreoffice": {
            "available": bool(soffice),
            "path": soffice,
            "bundled": False,
            "role": "Office 文档转高保真 PDF（可选增强）",
            "install_hint": "winget install TheDocumentFoundation.LibreOffice",
        },
        "ghostscript": {
            "available": bool(gs),
            "path": gs,
            "bundled": False,
            "role": "PDF 极限深度再蒸馏压缩（可选增强）",
            "install_hint": "winget install ArtifexSoftware.Ghostscript",
        },
        "mineru": {
            "available": bool(mineru),
            "path": mineru,
            "bundled": False,
            "role": "复杂公式/多栏中文扫描件本地重型解析（可选增强）",
            "install_hint": "uv pip install mineru",
        },
        "vlm_byok": {
            "available": vlm_cfg.is_configured(),
            "model": vlm_cfg.model,
            "base_url": vlm_cfg.base_url,
            "bundled": False,
            "role": "自定义视觉大模型看图还原（OpenAI 兼容接口，可选）",
        },
        "pywebview": {
            "available": webview_available,
            "bundled": False,
            "role": "Win11 原生 WebView2 桌面窗口壳（未装时自动退回浏览器）",
            "install_hint": "uv pip install pywebview",
        },
    }
