<#
.SYNOPSIS
    Builds the Windows 11 portable distribution zip (dist/gsdoc-windows-portable.zip).
.DESCRIPTION
    Runs PyInstaller against packaging/gsdoc.spec to produce a compact shared-_internal
    onedir bundle containing gsdoc.exe, gsdoc-mcp.exe, and gsdoc-gui.exe, then copies
    skills/gsdoc/SKILL.md, scripts/configure-ai.ps1, and packaging/README-portable.txt
    into dist/gsdoc/ and compresses everything into dist/gsdoc-windows-portable.zip.
#>

[CmdletBinding()]
param(
    [switch]$WithOcr,
    [switch]$SkipSync,
    [string]$OutputZip = ""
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

$scriptDir = Normalize-WinPath $PSScriptRoot
$repoRoot = Normalize-WinPath (Split-Path -Parent $scriptDir)
$specPath = Join-Path $repoRoot "packaging\gsdoc.spec"
$distDir = Join-Path $repoRoot "dist"
$bundleDir = Join-Path $distDir "gsdoc"
$zipPath = if ([string]::IsNullOrWhiteSpace($OutputZip)) {
    Join-Path $distDir "gsdoc-windows-portable.zip"
} else {
    Normalize-WinPath $OutputZip
}

if (-not (Test-Path -LiteralPath $specPath -PathType Leaf)) {
    throw "未找到 PyInstaller spec 文件: $specPath"
}

$uvCmd = Get-Command -Name "uv" -ErrorAction SilentlyContinue
if (-not $uvCmd) {
    throw "未找到 uv，请先安装 uv 或运行 scripts\install.ps1。"
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  格式文档 gsdoc — Windows 便携版打包 (PyInstaller onedir)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

Push-Location -LiteralPath $repoRoot
try {
    if (-not $SkipSync) {
        $syncArgs = @("sync", "--extra", "desktop", "--extra", "build")
        if ($WithOcr) {
            $syncArgs += @("--extra", "ocr")
        }
        Write-Host "[1/4] 同步构建依赖: uv $($syncArgs -join ' ')" -ForegroundColor Cyan
        & $uvCmd.Source @syncArgs
        if ($LASTEXITCODE -ne 0) {
            throw "uv sync 失败（退出码 $LASTEXITCODE）。"
        }
    } else {
        Write-Host "[1/4] 跳过 uv sync (-SkipSync)。" -ForegroundColor DarkGray
    }

    # Ensure PyInstaller is installed directly inside .venv (avoid ephemeral --with overlays
    # so PyInstaller hooks see the exact .venv packages and native DLLs).
    Write-Host "[2/4] 检查/准备 PyInstaller..." -ForegroundColor Cyan
    $hasPyInstaller = $false
    try {
        & $uvCmd.Source run --no-sync python -c "import PyInstaller" 2>$null
        if ($LASTEXITCODE -eq 0) {
            $hasPyInstaller = $true
        }
    } catch {
        $hasPyInstaller = $false
    }

    if (-not $hasPyInstaller) {
        if ($SkipSync) {
            Write-Host "      .venv 中未检测到 PyInstaller，正在安装 pyinstaller>=6.10,<7..." -ForegroundColor Cyan
            & $uvCmd.Source pip install "pyinstaller>=6.10,<7"
        } else {
            $buildSyncArgs = @("sync", "--extra", "desktop", "--extra", "build")
            if ($WithOcr) {
                $buildSyncArgs += @("--extra", "ocr")
            }
            Write-Host "      .venv 中未检测到 PyInstaller，正在同步 build 依赖: uv $($buildSyncArgs -join ' ')" -ForegroundColor Cyan
            & $uvCmd.Source @buildSyncArgs
        }
        if ($LASTEXITCODE -ne 0) {
            throw "安装 PyInstaller 到 .venv 失败（退出码 $LASTEXITCODE）。"
        }
    }

    $pyiArgs = @("--noconfirm", "--clean", $specPath)
    Write-Host "      使用当前虚拟环境中的 PyInstaller 构建..." -ForegroundColor Cyan
    & $uvCmd.Source run --no-sync pyinstaller @pyiArgs
    if ($LASTEXITCODE -ne 0) {
        throw "PyInstaller 构建失败（退出码 $LASTEXITCODE）。"
    }

    # Verify expected outputs
    Write-Host "[3/4] 校验打包产物并附加便携版脚本与说明..." -ForegroundColor Cyan
    foreach ($req in @("gsdoc.exe", "gsdoc-mcp.exe", "gsdoc-gui.exe", "_internal")) {
        $p = Join-Path $bundleDir $req
        if (-not (Test-Path -LiteralPath $p)) {
            throw "打包产物缺失预期文件/目录: $p"
        }
    }

    # Copy Skill, AI configuration script, launcher script, and plain-language README
    $skillDstDir = Join-Path $bundleDir "skills\gsdoc"
    New-Item -ItemType Directory -Path $skillDstDir -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $repoRoot "skills\gsdoc\SKILL.md") -Destination (Join-Path $skillDstDir "SKILL.md") -Force
    Copy-Item -LiteralPath (Join-Path $repoRoot "scripts\configure-ai.ps1") -Destination (Join-Path $bundleDir "configure-ai.ps1") -Force
    Copy-Item -LiteralPath (Join-Path $repoRoot "scripts\launch-gui.ps1") -Destination (Join-Path $bundleDir "launch-gui.ps1") -Force
    Copy-Item -LiteralPath (Join-Path $repoRoot "packaging\README-portable.txt") -Destination (Join-Path $bundleDir "README-portable.txt") -Force

    # Create portable zip
    Write-Host "[4/4] 压缩便携版压缩包: $zipPath" -ForegroundColor Cyan
    if (Test-Path -LiteralPath $zipPath) {
        Remove-Item -LiteralPath $zipPath -Force
    }
    $zipParent = Split-Path -Parent $zipPath
    if ($zipParent -and -not (Test-Path -LiteralPath $zipParent)) {
        New-Item -ItemType Directory -Path $zipParent -Force | Out-Null
    }
    Compress-Archive -Path (Join-Path $bundleDir "*") -DestinationPath $zipPath -CompressionLevel Optimal -Force

    $folderBytes = (Get-ChildItem -LiteralPath $bundleDir -Recurse -File | Measure-Object -Property Length -Sum).Sum
    $zipBytes = (Get-Item -LiteralPath $zipPath).Length
    $folderMb = [Math]::Round($folderBytes / 1MB, 2)
    $zipMb = [Math]::Round($zipBytes / 1MB, 2)

    Write-Host ""
    Write-Host "============================================================" -ForegroundColor Green
    Write-Host "  便携版构建完成！" -ForegroundColor Green
    Write-Host "  解压目录 : $bundleDir ($folderMb MB)"
    Write-Host "  压缩包   : $zipPath ($zipMb MB)"
    Write-Host "============================================================" -ForegroundColor Green
} finally {
    Pop-Location
}
