# 格式文档 `gsdoc`

> **彻底摆脱 WPS 广告与会员墙**：一款 **100% 独立、零广告、纯本地离线、不依赖任何上游办公软件更新** 的 Windows 11 PDF 与 AI Office 工具箱。

---

## 一句话说明白它能干什么

- **平时看和写 Word / Excel**：装一个免费开源编辑器（如 ONLYOFFICE 或 LibreOffice），爱更新不更新，完全解耦。
- **WPS 收费最狠的 PDF 工具 + 让 AI 帮你批量改文件**：全部交给 `gsdoc`——双击就能拖文件用的干净桌面小软件，同时自带统一命令行（CLI）与极省额度的 AI 工具接口（MCP + Skill），一键接入 **Antigravity、Claude Code、Codex**。

### 核心能力清单

| 模块 | 能帮你干什么 | 说明 |
| :--- | :--- | :--- |
| **PDF 压缩瘦身** | 轻度无损 / 中度 150 DPI / 强力 96 DPI 三档瘦身 | 内置引擎开箱即用，压完比原图大时自动保留更小文件 |
| **PDF 页面工具** | 合并、按页码拆分、抽页、旋转、加密/解密、批量转高清图片 | 纯本地离线，毫秒级完成 |
| **一键去水印** | 同时支持 **PDF 水印** 与 **Word (`.docx`) 页眉水印** | 强制「**先扫描预览 → 你确认再清理**」，防误删正文 |
| **PDF 万能转档** | PDF → Word / Excel 表格 / Markdown / 纯文本 | 电子版秒转；扫描件支持轻量离线中文 OCR 或接你自己的 AI 视觉网关 |
| **Word 自动化** | 读取文档结构、批量套模板填字（保留原格式）、一键规范排版（通用/公文/论文）、Markdown 互转 | 专为中文排版优化字体与行距 |
| **Excel 自动化** | 读取与预览、保留公式更新单元格、多文件上下拼接或分 Sheet 合并、CSV 互转 | CSV 默认 UTF-8 BOM，Windows Excel 打开不乱码 |
| **PPT 自动化** | 提取文字大纲与备注、按模板批量填字、从 Markdown/JSON 大纲生成 PPT | 支持复用已有母版 |
| **三道安全保险** | 默认永远另存为新文件（不覆盖原件）、去水印先预览、AI 调用强制限制在白名单目录并记审计日志 | 人工界面自由拖文件，AI 自动化严格管住手 |

---

## 快速上手（Windows 11）

### 方式 A：免安装便携版（推荐，换电脑直接带走）

1. 前往本仓库 **Releases** 页面（或在 Actions 中运行 `Release Windows Portable`），下载 `gsdoc-windows-portable.zip`。
2. 解压到任意目录（例如 `C:\Tools\gsdoc`）。
3. **直接双击 `gsdoc-gui.exe`** 即可打开干净的桌面窗口，拖入文件就能用。
4. 想接入 AI 客户端（Antigravity / Claude Code / Codex）：右键 `configure-ai.ps1` →「使用 PowerShell 运行」（写入前会自动备份你的原配置并展示预览等你确认）。

### 方式 B：从源码一键安装

在 PowerShell 中进入本仓库目录，执行：

```powershell
# 1. 一键安装环境、自动探测 AI-Office-Workspace 并可选创建桌面快捷方式
.\scripts\install.ps1

# 如需顺带装轻量本地中文扫描件 OCR（可选）
.\scripts\install.ps1 -WithOcr

# 2. 启动桌面界面
.\scripts\launch-gui.ps1

# 3. 安全配置 Antigravity / Claude Code / Codex（自动备份原配置）
.\scripts\configure-ai.ps1 -DryRun   # 先预览将写入什么
.\scripts\configure-ai.ps1           # 确认后写入
```

---

## 常用命令行示例（支持 `--json`）

```powershell
# 查看本机引擎状态与白名单目录
gsdoc status

# PDF 中度压缩（自动生成 xxx_compressed.pdf，绝不覆盖原文件）
gsdoc pdf compress "G:\My Drive\AI-Office-Workspace\合同.pdf" --level balanced

# PDF 合并 / 拆分 / 批量转图片
gsdoc pdf merge a.pdf b.pdf -o merged.pdf
gsdoc pdf split report.pdf --ranges "1-3;4-8"
gsdoc pdf to-images slides.pdf --dpi 150

# 去水印：第一步先预览命中项，确认无误再加 --apply 执行
gsdoc watermark report.pdf
gsdoc watermark report.pdf --apply

# PDF 转 Excel 表格 / Word / Markdown
gsdoc pdf convert 财务报表.pdf --to xlsx
gsdoc pdf convert 扫描件.pdf --to md --mode ocr

# Word 一键规范排版（standard_cn / official_cn / academic_cn）
gsdoc docx normalize 报告草稿.docx --preset official_cn

# Word 按模板批量填字
gsdoc docx fill 合同模板.docx --data '{"客户名称":"星河科技","签约日期":"2026-12-29"}'

# 多份 Excel 表格上下合并
gsdoc xlsx merge 1月.xlsx 2月.xlsx -o 季度汇总.xlsx --mode append_rows
```

---

## 接入 AI（极简 9 工具低 Token MCP + Skill）

`gsdoc-mcp` 采用纯 Python 标准库实现 MCP 协议（不依赖易变的上游 SDK），仅暴露 **9 个高内聚复合工具**，大幅节省上下文 Token：

- `gsdoc_status`：查看版本、白名单目录与本地引擎就绪状态
- `workspace_inspect`：列出白名单目录文件或体检单个 PDF/Word/Excel/PPT
- `pdf_process`：PDF 体检、压缩、合并、拆分、抽页、旋转、加解密、转图片
- `pdf_convert`：PDF 转 Markdown / Word / Excel / 纯文本（支持 `auto` / `fast` / `ocr` / `mineru` / `vlm`）
- `watermark_remove`：PDF 与 Word 去水印（默认 `dry_run=true` 先预览）
- `docx_edit`：Word 体检、模板填字、样式规范化、Markdown 互转
- `xlsx_edit`：Excel 体检、保公式改单元格、追加行、多表合并、CSV 互转
- `pptx_edit`：PPT 体检、模板填字、大纲生成
- `office_convert`：跨格式统一转换路由

Skill 文件位于 [`skills/gsdoc/SKILL.md`](skills/gsdoc/SKILL.md)，运行 `scripts/configure-ai.ps1` 会自动同时配置好三大 AI 客户端的 MCP 与 Skill。

---

## 可选增强引擎（按需安装，永不强迫）

核心功能（PDF 压缩、合并拆分、转图、去水印、电子版 PDF 转 Word/Excel/MD、Word/Excel/PPT 自动化）全部内置，**零外部软件依赖**。如需以下增强能力可按需选装：

- **Office 转高保真 PDF**：`winget install TheDocumentFoundation.LibreOffice`
- **PDF 极限再蒸馏压缩**：`winget install ArtifexSoftware.Ghostscript`
- **轻量本地中文 OCR（纯 CPU）**：`uv sync --extra ocr`（权重首次使用时缓存到 `%USERPROFILE%\.gsdoc\models`，之后永久离线）
- **复杂公式/多栏扫描件**：安装本地 `mineru`，或在桌面端「工作区与 AI 设置」中填入你自己的 OpenAI 兼容视觉接口（如本地网关 `http://127.0.0.1:3425/v1` / Gemini / DeepSeek，密钥只存本机 `~/.gsdoc/config.json`，永不提交到仓库）。

---

## 开发与测试

```bash
uv sync --extra dev
uv run ruff check src tests
uv run pytest -v
```