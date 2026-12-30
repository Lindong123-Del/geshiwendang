<#
.SYNOPSIS
    Launches the gsdoc Windows 11 desktop GUI cleanly without leaving a lingering terminal window.
.DESCRIPTION
    Resolves gsdoc-gui.exe from either a portable bundle directory or the local .venv,
    normalizes Windows paths to uppercase drive letters, and launches the GUI detached.
#>

[CmdletBinding()]
param(
    [switch]$Browser,
    [string]$HostAddress = "",
    [int]$Port = 0,
    [string[]]$ExtraArgs = @()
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

function Show-GuiError {
    param([string]$Message)
    Write-Error $Message
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
        [System.Windows.Forms.MessageBox]::Show(
            $Message,
            "格式文档 gsdoc 启动失败",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } catch {
        # Ignore UI dialog errors in headless/CI shells.
    }
}

function Resolve-GuiExecutable {
    $scriptDir = Normalize-WinPath $PSScriptRoot
    $parentDir = Normalize-WinPath (Split-Path -Parent $scriptDir)

    $candidates = @(
        (Join-Path $scriptDir "gsdoc-gui.exe"),
        (Join-Path $parentDir "gsdoc-gui.exe"),
        (Join-Path $parentDir ".venv\Scripts\gsdoc-gui.exe"),
        (Join-Path $scriptDir ".venv\Scripts\gsdoc-gui.exe")
    )

    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $cand).Path)
        }
    }

    $cmd = Get-Command -Name "gsdoc-gui.exe" -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -and (Test-Path -LiteralPath $cmd.Source -PathType Leaf)) {
        return Normalize-WinPath ((Resolve-Path -LiteralPath $cmd.Source).Path)
    }

    return $null
}

$guiExe = Resolve-GuiExecutable
if (-not $guiExe) {
    Show-GuiError (
        "未找到 gsdoc-gui.exe。`n" +
        "如果你是源码目录，请先运行 scripts\install.ps1 安装依赖；`n" +
        "如果你是便携版，请确认已完整解压压缩包（保留 _internal 文件夹）。"
    )
    exit 1
}

$workDir = Normalize-WinPath (Split-Path -Parent $guiExe)
if ((Split-Path -Leaf $workDir) -ieq "Scripts") {
    $venvDir = Split-Path -Parent $workDir
    $repoDir = Split-Path -Parent $venvDir
    if (Test-Path -LiteralPath (Join-Path $repoDir "pyproject.toml")) {
        $workDir = Normalize-WinPath $repoDir
    }
}

$argList = New-Object System.Collections.Generic.List[string]
if ($Browser) {
    $argList.Add("--browser")
}
if (-not [string]::IsNullOrWhiteSpace($HostAddress)) {
    $argList.Add("--host")
    $argList.Add($HostAddress)
}
if ($Port -gt 0) {
    $argList.Add("--port")
    $argList.Add($Port.ToString())
}
foreach ($item in $ExtraArgs) {
    if (-not [string]::IsNullOrWhiteSpace($item)) {
        $argList.Add($item)
    }
}

$startParams = @{
    FilePath         = $guiExe
    WorkingDirectory = $workDir
}
if ($argList.Count -gt 0) {
    $startParams["ArgumentList"] = $argList.ToArray()
}

Start-Process @startParams
exit 0
