# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller onedir multi-executable spec for 格式文档 (gsdoc).

Builds 3 executables sharing a single `_internal/` runtime directory via COLLECT:
  - gsdoc.exe     (console=True)  -> gsdoc.cli.main:app_entry
  - gsdoc-mcp.exe (console=True)  -> gsdoc.mcp.server:run_stdio
  - gsdoc-gui.exe (console=False) -> gsdoc.gui.launcher:main

Sharing one `_internal/` directory avoids 3x duplicating native libraries
(PyMuPDF, pikepdf/qpdf, lxml, Pillow, Python runtime), keeping the Windows
portable bundle compact (~60-90MB).
"""

from __future__ import annotations

import importlib.util
from pathlib import Path

from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

# SPECPATH points to <repo>/packaging
SPEC_DIR = Path(SPECPATH).resolve()
REPO_ROOT = SPEC_DIR.parent
SRC_DIR = REPO_ROOT / "src"
STATIC_DIR = SRC_DIR / "gsdoc" / "gui" / "static"

# Generate tiny entry-point shims in PyInstaller's build workpath so we bind
# directly to the exact pyproject.toml entry points without touching src/.
ENTRY_DIR = Path(workpath).resolve() / "_entrypoints"
ENTRY_DIR.mkdir(parents=True, exist_ok=True)

ENTRY_CLI = ENTRY_DIR / "entry_gsdoc_cli.py"
ENTRY_MCP = ENTRY_DIR / "entry_gsdoc_mcp.py"
ENTRY_GUI = ENTRY_DIR / "entry_gsdoc_gui.py"
RTHOOK_STDIO = ENTRY_DIR / "rthook_stdio.py"

ENTRY_CLI.write_text(
    "from gsdoc.cli.main import app_entry\n\nif __name__ == '__main__':\n    app_entry()\n",
    encoding="utf-8",
)
ENTRY_MCP.write_text(
    "from gsdoc.mcp.server import run_stdio\n\nif __name__ == '__main__':\n    run_stdio()\n",
    encoding="utf-8",
)
ENTRY_GUI.write_text(
    "from gsdoc.gui.launcher import main\n\nif __name__ == '__main__':\n    main()\n",
    encoding="utf-8",
)
RTHOOK_STDIO.write_text(
    "import os\n"
    "import sys\n"
    "from pathlib import Path\n"
    "\n"
    "if sys.stdout is None or sys.stderr is None:\n"
    "    try:\n"
    "        _home = os.environ.get('GSDOC_HOME', '').strip()\n"
    "        _log_dir = Path(_home) if _home else (Path.home() / '.gsdoc')\n"
    "        _log_dir.mkdir(parents=True, exist_ok=True)\n"
    "        _stream = open(_log_dir / 'gui.log', 'a', encoding='utf-8', errors='replace', buffering=1)\n"
    "    except OSError:\n"
    "        _stream = open(os.devnull, 'w', encoding='utf-8', errors='replace')\n"
    "    if sys.stdout is None:\n"
    "        sys.stdout = _stream\n"
    "    if sys.stderr is None:\n"
    "        sys.stderr = _stream\n",
    encoding="utf-8",
)


def _optional_collect_all(pkg_name: str) -> tuple[list, list, list]:
    """Collect data/binaries/hiddenimports only if the optional package is installed."""
    if importlib.util.find_spec(pkg_name) is None:
        return [], [], []
    return collect_all(pkg_name)


def _dedup_toc(items: list) -> list:
    """Deduplicate PyInstaller TOC entries by normalized destination path."""
    seen: set[str] = set()
    result: list = []
    for entry in items:
        dest = str(entry[0]).replace("\\", "/").lower()
        if dest not in seen:
            seen.add(dest)
            result.append(entry)
    return result


# Shared data files & binaries across all executables
shared_datas: list = []
shared_binaries: list = []
shared_hiddenimports: list[str] = [
    *collect_submodules("gsdoc"),
    "fitz",
    "pymupdf",
    "pikepdf",
    "pikepdf._core",
    "pdfplumber",
    "pdfminer",
    "pdfminer.high_level",
    "PIL",
    "docx",
    "openpyxl",
    "pptx",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
    "click",
    "pydantic",
    "pydantic_core",
    "multipart",
    "python_multipart",
    "fastapi",
    "starlette",
    "uvicorn",
    "uvicorn.logging",
    "uvicorn.loops",
    "uvicorn.loops.auto",
    "uvicorn.loops.asyncio",
    "uvicorn.protocols",
    "uvicorn.protocols.http",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.http.h11_impl",
    "uvicorn.protocols.websockets",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan",
    "uvicorn.lifespan.on",
    "uvicorn.lifespan.off",
    "anyio._backends._asyncio",
    "h11",
    "clr",
    "proxy_tools",
    "bottle",
    "cffi",
]

# Bundle GUI static assets so Path(__file__).parent / "static" resolves in _internal/gsdoc/gui/static
if STATIC_DIR.exists():
    shared_datas.append((str(STATIC_DIR), "gsdoc/gui/static"))

# python-docx & python-pptx require their built-in XML templates to create new documents
shared_datas += collect_data_files("docx")
shared_datas += collect_data_files("pptx")

# pdfminer requires bundled CJK CMaps (e.g. Adobe-GB1/CNS1/Japan1) for Chinese PDF extraction
shared_datas += collect_data_files("pdfminer")

# Guarantee core native PDF engine DLLs (mupdfcpp, qpdf) and metadata are bundled
for _core_pkg in ("pikepdf", "pymupdf"):
    _d, _b, _h = collect_all(_core_pkg)
    shared_datas += _d
    shared_binaries += _b
    shared_hiddenimports += _h

# Collect charset_normalizer (compiled C extensions + charsets used by pdfminer)
cn_d, cn_b, cn_h = _optional_collect_all("charset_normalizer")
shared_datas += cn_d
shared_binaries += cn_b
shared_hiddenimports += cn_h

# Include pywebview + WebView2/.NET bindings and PDFium/OCR runtimes when installed
for _opt_pkg in (
    "fitz",
    "webview",
    "pythonnet",
    "clr_loader",
    "pypdfium2_raw",
    "pypdfium2",
    "rapidocr_onnxruntime",
    "onnxruntime",
):
    _d, _b, _h = _optional_collect_all(_opt_pkg)
    shared_datas += _d
    shared_binaries += _b
    shared_hiddenimports += _h

# Deduplicate hiddenimports while preserving order
shared_hiddenimports = list(dict.fromkeys(shared_hiddenimports))

# Exclude dev/test and unused heavy scientific toolkits to keep portable zip small
EXCLUDES = [
    "pytest",
    "ruff",
    "tkinter",
    "_tkinter",
    "matplotlib",
    "scipy",
    "torch",
    "tensorflow",
    "IPython",
    "notebook",
]

COMMON_ANALYSIS_KWARGS = dict(
    pathex=[str(SRC_DIR)],
    binaries=shared_binaries,
    datas=shared_datas,
    hiddenimports=shared_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[str(RTHOOK_STDIO)],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=0,
)

# 1. CLI executable: gsdoc.exe
a_cli = Analysis([str(ENTRY_CLI)], **COMMON_ANALYSIS_KWARGS)
pyz_cli = PYZ(a_cli.pure)
exe_cli = EXE(
    pyz_cli,
    a_cli.scripts,
    [],
    exclude_binaries=True,
    name="gsdoc",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
)

# 2. MCP stdio server executable: gsdoc-mcp.exe (MUST keep console=True for stdio JSON-RPC)
a_mcp = Analysis([str(ENTRY_MCP)], **COMMON_ANALYSIS_KWARGS)
pyz_mcp = PYZ(a_mcp.pure)
exe_mcp = EXE(
    pyz_mcp,
    a_mcp.scripts,
    [],
    exclude_binaries=True,
    name="gsdoc-mcp",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
)

# 3. Desktop GUI executable: gsdoc-gui.exe (windowed, no black console window)
a_gui = Analysis([str(ENTRY_GUI)], **COMMON_ANALYSIS_KWARGS)
pyz_gui = PYZ(a_gui.pure)
exe_gui = EXE(
    pyz_gui,
    a_gui.scripts,
    [],
    exclude_binaries=True,
    name="gsdoc-gui",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
)

# Combine all 3 EXEs + deduplicated binaries & datas into ONE shared onedir folder (dist/gsdoc/)
all_binaries = _dedup_toc(list(a_cli.binaries) + list(a_mcp.binaries) + list(a_gui.binaries))
all_datas = _dedup_toc(list(a_cli.datas) + list(a_mcp.datas) + list(a_gui.datas))

coll = COLLECT(
    exe_cli,
    exe_mcp,
    exe_gui,
    all_binaries,
    all_datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="gsdoc",
)
