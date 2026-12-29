---
name: gsdoc
description: Local, zero-ad PDF and Office (Word/Excel/PPT) processing via gsdoc MCP tools or gsdoc CLI. Use for PDF compression/merge/split/rotate/decrypt/text/table extraction, safe watermark removal, Office editing/template filling, and PDF/Office format conversion.
---

# gsdoc (格式文档)

Local-only PDF & Office toolbox. Prefer **MCP tools** when available; fall back to `gsdoc --json ...` CLI if MCP is unavailable or the user explicitly authorizes a path outside `GSDOC_ALLOWED_ROOTS`.

## Mandatory Safety Rules

1. **Watermark removal: ALWAYS dry-run first.** Call `watermark_remove` with `dry_run=true` (or `gsdoc pdf watermark ... --dry-run`) to inspect matched text/image/annotation objects and confirm with the user before executing removal.
2. **Never overwrite originals without explicit user consent.** Omit `output_path` (auto-generates `*_out` / `*_2` suffix) or write to a new filename. Only pass `force=true` / `--force` if the user explicitly asks to overwrite an existing file.
3. **Check optional engines first.** Before running OCR, Office->PDF conversion, deep Ghostscript compression, or VLM-assisted layout recovery, call `gsdoc_status` (or `gsdoc --json status`) to verify whether `rapidocr`, `libreoffice`, `ghostscript`, `mineru`, or `vlm_byok` is available. Do not guess or blindly invoke missing engines.
4. **Respect path guardrails.** MCP mode enforces `GSDOC_ALLOWED_ROOTS` (e.g. `AI-Office-Workspace`). On Windows, use full paths with uppercase drive letters (`C:\...`, `G:\...`).

## 9 MCP Tools (`gsdoc-mcp`)

| Tool | Use When |
| --- | --- |
| `gsdoc_status` | Check bundled/optional engines (`rapidocr`, `libreoffice`, `ghostscript`, `mineru`, `vlm_byok`), config, and allowed roots. |
| `workspace_inspect` | List/inspect files or document metadata inside allowed workspace roots before editing. |
| `pdf_process` | Compress (lossless/balanced/extreme), merge, split, rotate, reorder, encrypt/decrypt, or inspect PDFs. |
| `pdf_convert` | Extract text/tables/images, render pages, or convert PDF to Markdown/Word/Excel/images (uses OCR/VLM only if needed & available). |
| `watermark_remove` | Detect (`dry_run=true` FIRST) and remove text, image, or annotation watermarks from PDFs. |
| `docx_edit` | Read, search/replace, fill templates, or update paragraphs/tables in `.docx`. |
| `xlsx_edit` | Read sheets, update cells/ranges, append rows, or export structured data in `.xlsx`. |
| `pptx_edit` | Inspect slides, replace text/placeholders, or update tables in `.pptx`. |
| `office_convert` | Convert Office documents (`.docx`/`.xlsx`/`.pptx`) to PDF or other supported formats (check `libreoffice` via `gsdoc_status` first). |

## CLI Fallback (`gsdoc`)

Always pass `--json` when invoking `gsdoc` from an agent so output parses cleanly as `ActionResult` JSON (`ok`, `outputs`, `saved_percent`, `warnings`, `error`):

```bash
gsdoc --help
gsdoc --json status
```

## Workflow Pattern

1. Inspect: `workspace_inspect` or `gsdoc_status` (when optional engines might be needed).
2. Preview destructive/ambiguous edits: `watermark_remove(..., dry_run=true)`.
3. Execute non-destructively (new output file by default) and report output path, size delta (`saved_percent`), and any `warnings`.
