<#
.SYNOPSIS
    Installs gsdoc on Windows 11 using uv, checks optional engines, configures workspace, and creates a Desktop shortcut.
.DESCRIPTION
    Native Windows 11 PowerShell setup script for 格式文档 (gsdoc):
    1. Checks/installs Astral uv if missing.
    2. Runs `uv sync --extra desktop` (and `--extra ocr` with -WithOcr).
    3. Probes optional external tools (soffice, gswin64c, mineru) without forcing installs.
    4. Auto-detects AI-Office-Workspace and offers to save ~/.gsdoc/config.json.
    5. Optionally creates Desktop shortcut `格式文档 gsdoc.lnk` launching launch-gui.ps1 silently.
#>

[CmdletBinding()]
param(
    [switch]$WithOcr,
    [switch]$SkipShortcut,
    [switch]$Yes,
    [string]$WorkspacePath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

try {
    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
} catch {
    # Ignore in non-console hosts (e.g. Desktop shortcut / redirected handles).
}

function Normalize-WinPath {
    param([Parameter(Mandatory = $true)][string]$PathText)
    $trimmed = $PathText.Trim().Trim('"').Trim("'")
    if ($trimmed.Length -ge 2 -and $trimmed[1] -eq ':' -and [char]::IsLetter($trimmed[0])) {
        $trimmed = $trimmed.Substring(0, 1).ToUpperInvariant() + $trimmed.Substring(1)
    }
    while ($trimmed.Length -gt 3 -and ($trimmed.EndsWith('\') -or $trimmed.EndsWith('/'))) {
        $trimmed = $trimmed.Substring(0, $trimmed.Length - 1)
    }
    return $trimmed
}

function Write-Utf8NoBom {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Content
    )
    $parent = Split-Path -Parent $Path
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($Path, $Content, $utf8NoBom)
}

function Confirm-Action {
    param(
        [Parameter(Mandatory = $true)][string]$Prompt,
        [bool]$DefaultYes = $true
    )
    if ($Yes) {
        return $true
    }
    $suffix = if ($DefaultYes) { "[Y/n]" } else { "[y/N]" }
    $reply = Read-Host "$Prompt $suffix"
    if ([string]::IsNullOrWhiteSpace($reply)) {
        return $DefaultYes
    }
    return ($reply.Trim() -match '^(y|yes)$')
}

function Refresh-UserPath {
    $extraDirs = @(
        (Join-Path $env:USERPROFILE ".local\bin"),
        (Join-Path $env:USERPROFILE ".cargo\bin")
    )
    foreach ($dir in $extraDirs) {
        if ((Test-Path -LiteralPath $dir) -and ($env:Path -notlike "*$dir*")) {
            $env:Path = "$dir;$env:Path"
        }
    }
}

function Ensure-UvInstalled {
    Refresh-UserPath
    $uvCmd = Get-Command -Name "uv" -ErrorAction SilentlyContinue
    if ($uvCmd) {
        $ver = (& $uvCmd.Source --version) 2>&1
        Write-Host "[OK] 检测到 uv: $ver ($($uvCmd.Source))" -ForegroundColor Green
        return $uvCmd.Source
    }

    Write-Host ""
    Write-Host "[!] 未检测到 Python 环境管理工具 uv。" -ForegroundColor Yellow
    Write-Host "    官方安装命令: irm https://astral.sh/uv/install.ps1 | iex"
    if (-not (Confirm-Action -Prompt "是否现在通过官方 Astral 脚本自动安装 uv?" -DefaultYes $true)) {
        throw "未安装 uv，无法继续。请先安装 uv 后重新运行 scripts\install.ps1。"
    }

    Write-Host "正在安装 uv..." -ForegroundColor Cyan
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $installScript = Invoke-RestMethod -Uri "https://astral.sh/uv/install.ps1"
    Invoke-Expression $installScript
    Refresh-UserPath

    $uvCmd = Get-Command -Name "uv" -ErrorAction SilentlyContinue
    if (-not $uvCmd) {
        throw "uv 安装完成但当前终端尚未识别到 PATH，请重新打开 PowerShell 后再次运行 scripts\install.ps1。"
    }
    Write-Host "[OK] uv 安装成功: $($uvCmd.Source)" -ForegroundColor Green
    return $uvCmd.Source
}

function Find-OptionalExecutable {
    param(
        [Parameter(Mandatory = $true)][string[]]$Names,
        [string[]]$ExtraPaths = @()
    )
    foreach ($name in $Names) {
        $cmd = Get-Command -Name $name -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source -and (Test-Path -LiteralPath $cmd.Source -PathType Leaf)) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $cmd.Source).Path)
        }
    }
    foreach ($p in $ExtraPaths) {
        if (Test-Path -LiteralPath $p -PathType Leaf) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $p).Path)
        }
    }
    return $null
}

function Detect-AiOfficeWorkspace {
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($drive in @("G", "D", "E", "F", "C")) {
        $root = "${drive}:\"
        if (-not (Test-Path -LiteralPath $root)) {
            continue
        }
        foreach ($sub in @(
            "AI-Office-Workspace",
            "My Drive\AI-Office-Workspace",
            "我的云端硬盘\AI-Office-Workspace",
            "Shared drives\AI-Office-Workspace"
        )) {
            $candidates.Add((Join-Path $root $sub))
        }
    }

    $candidates.Add((Join-Path $env:USERPROFILE "AI-Office-Workspace"))
    $candidates.Add((Join-Path $env:USERPROFILE "Documents\AI-Office-Workspace"))
    $candidates.Add((Join-Path $env:USERPROFILE "Desktop\AI-Office-Workspace"))

    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Container) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $cand).Path)
        }
    }
    return $null
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  格式文档 gsdoc — Windows 11 本地安装向导" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

$scriptDir = Normalize-WinPath $PSScriptRoot
$repoRoot = Normalize-WinPath (Split-Path -Parent $scriptDir)
$pyprojectPath = Join-Path $repoRoot "pyproject.toml"
if (-not (Test-Path -LiteralPath $pyprojectPath -PathType Leaf)) {
    throw "未找到 $pyprojectPath，请在 gsdoc 项目目录内运行 scripts\install.ps1。"
}

# 1. Check / install uv
$uvExe = Ensure-UvInstalled

# 2. Sync virtual environment
Write-Host ""
$syncArgs = @("sync", "--extra", "desktop")
if ($WithOcr) {
    $syncArgs += @("--extra", "ocr")
    Write-Host "[1/4] 正在同步环境（含桌面端 + 本地中文 OCR rapidocr）..." -ForegroundColor Cyan
} else {
    Write-Host "[1/4] 正在同步环境（含 Win11 桌面端 WebView2）..." -ForegroundColor Cyan
}

Push-Location -LiteralPath $repoRoot
try {
    & $uvExe @syncArgs
    if ($LASTEXITCODE -ne 0) {
        throw "uv sync 执行失败（退出码 $LASTEXITCODE）。"
    }
} finally {
    Pop-Location
}
Write-Host "[OK] Python 依赖同步完成。" -ForegroundColor Green

# 3. Probe optional external engines (non-blocking)
Write-Host ""
Write-Host "[2/4] 检测可选外部增强引擎（未安装不影响核心 PDF/Office 功能）：" -ForegroundColor Cyan

$sofficePath = Find-OptionalExecutable -Names @("soffice", "soffice.exe", "libreoffice") -ExtraPaths @(
    "C:\Program Files\LibreOffice\program\soffice.exe",
    "C:\Program Files (x86)\LibreOffice\program\soffice.exe"
)
$gsPath = Find-OptionalExecutable -Names @("gswin64c", "gswin64c.exe", "gswin32c")
if (-not $gsPath) {
    $gsMatches = @(Get-ChildItem -Path "C:\Program Files\gs\*\bin\gswin64c.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
    if ($gsMatches.Count -gt 0) {
        $gsPath = Normalize-WinPath $gsMatches[0].FullName
    }
}
$mineruPath = Find-OptionalExecutable -Names @("mineru", "mineru.exe")

$engineRows = @(
    [PSCustomObject]@{
        引擎     = "LibreOffice (soffice)"
        状态     = if ($sofficePath) { "已安装" } else { "未安装（可选）" }
        用途     = "Word/Excel/PPT 转高保真 PDF"
        参考命令 = if ($sofficePath) { $sofficePath } else { "winget install TheDocumentFoundation.LibreOffice" }
    },
    [PSCustomObject]@{
        引擎     = "Ghostscript (gswin64c)"
        状态     = if ($gsPath) { "已安装" } else { "未安装（可选）" }
        用途     = "PDF 极限深度再蒸馏压缩"
        参考命令 = if ($gsPath) { $gsPath } else { "winget install ArtifexSoftware.Ghostscript" }
    },
    [PSCustomObject]@{
        引擎     = "MinerU (mineru)"
        状态     = if ($mineruPath) { "已安装" } else { "未安装（可选）" }
        用途     = "复杂公式/多栏中文扫描件解析"
        参考命令 = if ($mineruPath) { $mineruPath } else { "uv pip install mineru" }
    }
)
$engineRows | Format-Table -AutoSize | Out-String | Write-Host

# 4. Detect AI-Office-Workspace and offer to save ~/.gsdoc/config.json
Write-Host "[3/4] 检测 AI-Office-Workspace 工作目录..." -ForegroundColor Cyan

function Get-JsonProp {
    param(
        [AllowNull()]$Obj,
        [Parameter(Mandatory = $true)][string]$Name,
        [AllowNull()]$Default = $null
    )
    if ($null -eq $Obj) { return $Default }
    $prop = $Obj.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) { return $Default }
    return $prop.Value
}

$resolvedWorkspace = $null
if (-not [string]::IsNullOrWhiteSpace($WorkspacePath)) {
    $resolvedWorkspace = Normalize-WinPath $WorkspacePath
} else {
    $resolvedWorkspace = Detect-AiOfficeWorkspace
}

$gsdocHome = Normalize-WinPath (Join-Path $env:USERPROFILE ".gsdoc")
if (-not [string]::IsNullOrWhiteSpace($env:GSDOC_HOME)) {
    $gsdocHome = Normalize-WinPath $env:GSDOC_HOME
}
$configFile = Join-Path $gsdocHome "config.json"

if ($resolvedWorkspace) {
    Write-Host "[OK] 发现工作目录: $resolvedWorkspace" -ForegroundColor Green
    if (Confirm-Action -Prompt "是否将其保存为默认安全工作区到 $configFile ?" -DefaultYes $true) {
        $existingVlm = [ordered]@{
            base_url        = ""
            api_key         = ""
            model           = ""
            timeout_seconds = 120
        }
        $existingRoots = New-Object System.Collections.Generic.List[string]
        $enforceMcpRoots = $true

        if (Test-Path -LiteralPath $configFile -PathType Leaf) {
            try {
                $oldCfg = Get-Content -LiteralPath $configFile -Raw -Encoding UTF8 | ConvertFrom-Json
                $enforceVal = Get-JsonProp -Obj $oldCfg -Name "enforce_mcp_roots" -Default $null
                if ($null -ne $enforceVal) {
                    $enforceMcpRoots = [bool]$enforceVal
                }
                $oldRoots = Get-JsonProp -Obj $oldCfg -Name "allowed_roots" -Default @()
                foreach ($r in @($oldRoots)) {
                    if (-not [string]::IsNullOrWhiteSpace([string]$r)) {
                        $nr = Normalize-WinPath ([string]$r)
                        if (-not ($existingRoots -contains $nr)) {
                            $existingRoots.Add($nr)
                        }
                    }
                }
                $oldVlm = Get-JsonProp -Obj $oldCfg -Name "vlm" -Default $null
                if ($null -ne $oldVlm) {
                    $existingVlm.base_url = [string](Get-JsonProp -Obj $oldVlm -Name "base_url" -Default "")
                    $existingVlm.api_key = [string](Get-JsonProp -Obj $oldVlm -Name "api_key" -Default "")
                    $existingVlm.model = [string](Get-JsonProp -Obj $oldVlm -Name "model" -Default "")
                    $existingVlm.timeout_seconds = [int](Get-JsonProp -Obj $oldVlm -Name "timeout_seconds" -Default 120)
                }
            } catch {
                Write-Warning "读取现有 config.json 失败，将使用新配置覆盖（先创建备份）。"
                $bak = "$configFile.bak.$(Get-Date -Format 'yyyyMMdd-HHmmss')"
                Copy-Item -LiteralPath $configFile -Destination $bak -Force
            }
        }

        if (-not ($existingRoots -contains $resolvedWorkspace)) {
            $existingRoots.Insert(0, $resolvedWorkspace)
        }

        $cfgPayload = [ordered]@{
            default_workspace = $resolvedWorkspace
            allowed_roots     = @($existingRoots)
            enforce_mcp_roots = $enforceMcpRoots
            vlm               = $existingVlm
        }
        $jsonText = ($cfgPayload | ConvertTo-Json -Depth 10) + "`n"
        Write-Utf8NoBom -Path $configFile -Content $jsonText
        Write-Host "[OK] 已写入配置: $configFile" -ForegroundColor Green
    }
} else {
    Write-Host "[!] 未在常见盘符（G:\、D:\、C:\、用户目录）自动发现 AI-Office-Workspace。" -ForegroundColor Yellow
    Write-Host "    后续可在桌面端设置或通过 scripts\configure-ai.ps1 -WorkspacePath <路径> 指定。"
}

# 5. Optional Desktop shortcut
Write-Host ""
Write-Host "[4/4] 创建桌面快捷方式..." -ForegroundColor Cyan
if (-not $SkipShortcut) {
    $desktopDir = Normalize-WinPath ([Environment]::GetFolderPath("Desktop"))
    $shortcutPath = Join-Path $desktopDir "格式文档 gsdoc.lnk"
    $venvGuiExe = Normalize-WinPath (Join-Path $repoRoot ".venv\Scripts\gsdoc-gui.exe")
    $launchScript = Normalize-WinPath (Join-Path $repoRoot "scripts\launch-gui.ps1")

    if (Confirm-Action -Prompt "是否在桌面创建快捷方式「格式文档 gsdoc.lnk」?" -DefaultYes $true) {
        $shell = New-Object -ComObject WScript.Shell
        $shortcut = $shell.CreateShortcut($shortcutPath)
        if (Test-Path -LiteralPath $venvGuiExe -PathType Leaf) {
            $shortcut.TargetPath = $venvGuiExe
            $shortcut.Arguments = ""
        } else {
            $shortcut.TargetPath = "powershell.exe"
            $shortcut.Arguments = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$launchScript`""
        }
        $shortcut.WorkingDirectory = $repoRoot
        $shortcut.Description = "格式文档 gsdoc — 独立零广告的本地 PDF 与 Office 工具箱"
        $shortcut.Save()
        Write-Host "[OK] 已创建桌面快捷方式: $shortcutPath" -ForegroundColor Green
    }
} else {
    Write-Host "[跳过] 已指定 -SkipShortcut。"
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  安装完成！常用命令：" -ForegroundColor Green
Write-Host "  - 启动桌面界面: .\scripts\launch-gui.ps1"
Write-Host "  - 命令行使用:   .\.venv\Scripts\gsdoc.exe status --json"
Write-Host "  - 接入 AI 工具: .\scripts\configure-ai.ps1 -DryRun"
Write-Host "============================================================" -ForegroundColor Green
