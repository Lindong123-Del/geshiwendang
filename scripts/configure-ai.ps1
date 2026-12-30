<#
.SYNOPSIS
    Safely configures Antigravity, Claude Code, and Codex to use gsdoc MCP server and Agent Skill.
.DESCRIPTION
    Registers the absolute path of gsdoc-mcp.exe (portable or .venv) in:
      - Antigravity: %USERPROFILE%\.gemini\config\mcp_config.json
      - Claude Code: %USERPROFILE%\.claude.json
      - Codex:       %USERPROFILE%\.codex\config.toml
    and copies skills/gsdoc/SKILL.md to:
      - %USERPROFILE%\.gemini\skills\gsdoc\SKILL.md
      - %USERPROFILE%\.claude\skills\gsdoc\SKILL.md
      - %USERPROFILE%\.codex\skills\gsdoc\SKILL.md

    Safety guarantees:
      - Always normalizes Windows paths to UPPERCASE drive letters (C:\..., G:\...).
      - Never writes bare npx or relative paths; requires verified absolute gsdoc-mcp.exe path.
      - Sets GSDOC_ALLOWED_ROOTS in MCP env to the detected or user-supplied AI-Office-Workspace.
      - Prints exact proposed JSON/TOML preview before any write.
      - Creates timestamped backup <file>.bak.<yyyyMMdd-HHmmss> before modifying any existing config file.
      - Requires explicit confirmation unless -Yes is passed; supports -DryRun for zero-write preview.
#>

[CmdletBinding()]
param(
    [string]$WorkspacePath = "",
    [string]$McpExePath = "",
    [ValidateSet("all", "antigravity", "claude", "codex")]
    [string[]]$Targets = @("all"),
    [switch]$DryRun,
    [switch]$Yes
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

function ConvertFrom-JsonSafe {
    param([Parameter(Mandatory = $true)][string]$JsonText)
    try {
        return ($JsonText | ConvertFrom-Json)
    } catch {
        $origErr = $_
        $errMsg = if ($null -ne $_.Exception) { [string]$_.Exception.Message } else { "" }
        # Windows PowerShell 5.1 ConvertFrom-Json enforces a 2 MB maxJsonLength limit;
        # fall back to JavaScriptSerializer with MaxJsonLength = [int]::MaxValue for large .claude.json files.
        if ($PSVersionTable.PSVersion.Major -lt 6 -and ($JsonText.Length -ge 1048576 -or $errMsg -match 'maxJsonLength|length exceeds')) {
            Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
            $serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
            $serializer.MaxJsonLength = [int]::MaxValue
            $serializer.RecursionLimit = 100
            return $serializer.DeserializeObject($JsonText)
        }
        throw $origErr
    }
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

function ConvertTo-OrderedMap {
    param([AllowNull()]$InputObject)
    if ($null -eq $InputObject) {
        return $null
    }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $map = [ordered]@{}
        foreach ($key in $InputObject.Keys) {
            $map[$key] = ConvertTo-OrderedMap $InputObject[$key]
        }
        return $map
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $map = [ordered]@{}
        foreach ($prop in $InputObject.PSObject.Properties) {
            $map[$prop.Name] = ConvertTo-OrderedMap $prop.Value
        }
        return $map
    }
    if ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string])) {
        $list = New-Object System.Collections.Generic.List[object]
        foreach ($item in $InputObject) {
            $list.Add((ConvertTo-OrderedMap $item))
        }
        return ,($list.ToArray())
    }
    return $InputObject
}

function Format-TomlString {
    param([Parameter(Mandatory = $true)][string]$Value)
    # Prefer TOML literal string for Windows paths (no backslash escaping needed) unless value contains ' or newline.
    if (($Value -notmatch "['`r`n]")) {
        return "'$Value'"
    }
    $escaped = $Value.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n')
    return "`"$escaped`""
}

function Resolve-McpExecutable {
    param([string]$ExplicitPath)

    if (-not [string]::IsNullOrWhiteSpace($ExplicitPath)) {
        if (-not (Test-Path -LiteralPath $ExplicitPath -PathType Leaf)) {
            throw "指定的 gsdoc-mcp.exe 不存在: $ExplicitPath"
        }
        $resolved = Normalize-WinPath ((Resolve-Path -LiteralPath $ExplicitPath).Path)
        if (-not [System.IO.Path]::IsPathRooted($resolved)) {
            throw "gsdoc-mcp.exe 必须是绝对路径: $resolved"
        }
        return $resolved
    }

    $scriptDir = Normalize-WinPath $PSScriptRoot
    $parentDir = Normalize-WinPath (Split-Path -Parent $scriptDir)

    $candidates = @(
        # Portable zip layout (configure-ai.ps1 alongside gsdoc-mcp.exe or in scripts/)
        (Join-Path $scriptDir "gsdoc-mcp.exe"),
        (Join-Path $parentDir "gsdoc-mcp.exe"),
        # Source/dev uv venv layout
        (Join-Path $parentDir ".venv\Scripts\gsdoc-mcp.exe"),
        (Join-Path $scriptDir ".venv\Scripts\gsdoc-mcp.exe")
    )

    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $cand).Path)
        }
    }

    $cmd = Get-Command -Name "gsdoc-mcp.exe" -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -and (Test-Path -LiteralPath $cmd.Source -PathType Leaf)) {
        return Normalize-WinPath ((Resolve-Path -LiteralPath $cmd.Source).Path)
    }

    throw (
        "未找到 gsdoc-mcp.exe 绝对路径。`n" +
        "如果你是源码目录，请先运行 .\scripts\install.ps1；`n" +
        "如果你是便携版，请确认已在完整解压目录内运行 configure-ai.ps1。"
    )
}

function Resolve-SkillSource {
    $scriptDir = Normalize-WinPath $PSScriptRoot
    $parentDir = Normalize-WinPath (Split-Path -Parent $scriptDir)

    $candidates = @(
        (Join-Path $scriptDir "skills\gsdoc\SKILL.md"),
        (Join-Path $parentDir "skills\gsdoc\SKILL.md"),
        (Join-Path $scriptDir "SKILL.md")
    )

    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $cand).Path)
        }
    }
    return $null
}

function Detect-WorkspacePath {
    param([string]$ExplicitPath)

    if (-not [string]::IsNullOrWhiteSpace($ExplicitPath)) {
        $norm = Normalize-WinPath $ExplicitPath
        if (Test-Path -LiteralPath $norm) {
            return Normalize-WinPath ((Resolve-Path -LiteralPath $norm).Path)
        }
        return $norm
    }

    # Check ~/.gsdoc/config.json first
    $gsdocHome = if (-not [string]::IsNullOrWhiteSpace($env:GSDOC_HOME)) {
        Normalize-WinPath $env:GSDOC_HOME
    } else {
        Normalize-WinPath (Join-Path $env:USERPROFILE ".gsdoc")
    }
    $cfgPath = Join-Path $gsdocHome "config.json"
    if (Test-Path -LiteralPath $cfgPath -PathType Leaf) {
        try {
            $cfg = Get-Content -LiteralPath $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
            $wsProp = $cfg.PSObject.Properties["default_workspace"]
            if ($wsProp -and -not [string]::IsNullOrWhiteSpace([string]$wsProp.Value)) {
                return Normalize-WinPath ([string]$wsProp.Value)
            }
            $rootsProp = $cfg.PSObject.Properties["allowed_roots"]
            if ($rootsProp -and $rootsProp.Value -and @($rootsProp.Value).Count -gt 0) {
                $firstRoot = [string](@($rootsProp.Value)[0])
                if (-not [string]::IsNullOrWhiteSpace($firstRoot)) {
                    return Normalize-WinPath $firstRoot
                }
            }
        } catch {
            Write-Warning "读取 $cfgPath 失败，将自动探测 AI-Office-Workspace。"
        }
    }

    # Auto-detect across Windows drives + user profile (mirrors src/gsdoc/config.py)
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

function Build-UpdatedJsonConfig {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$McpExe,
        [Parameter(Mandatory = $true)][string]$AllowedRoot,
        [bool]$IncludeTypeStdio = $false
    )

    $rootObj = [ordered]@{}
    if (Test-Path -LiteralPath $FilePath -PathType Leaf) {
        $raw = Get-Content -LiteralPath $FilePath -Raw -Encoding UTF8
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $parsed = ConvertTo-OrderedMap (ConvertFrom-JsonSafe -JsonText $raw)
            if ($parsed -is [System.Collections.IDictionary]) {
                $rootObj = $parsed
            } else {
                throw "配置文件 $FilePath 根节点不是 JSON 对象，已中止写入以防损坏。"
            }
        }
    }

    if (-not $rootObj.Contains("mcpServers") -or -not ($rootObj["mcpServers"] -is [System.Collections.IDictionary])) {
        $rootObj["mcpServers"] = [ordered]@{}
    }

    $serverEntry = [ordered]@{}
    if ($IncludeTypeStdio) {
        $serverEntry["type"] = "stdio"
    }
    $serverEntry["command"] = $McpExe
    $serverEntry["args"] = @()
    $serverEntry["env"] = [ordered]@{
        GSDOC_ALLOWED_ROOTS = $AllowedRoot
    }

    $rootObj["mcpServers"]["gsdoc"] = $serverEntry

    $previewObj = [ordered]@{
        mcpServers = [ordered]@{
            gsdoc = $serverEntry
        }
    }

    return [PSCustomObject]@{
        FullContent = ($rootObj | ConvertTo-Json -Depth 20) + "`n"
        Preview     = ($previewObj | ConvertTo-Json -Depth 10)
    }
}

function Get-TomlHeaderSegments {
    param([Parameter(Mandatory = $true)][string]$TrimmedLine)

    if (-not $TrimmedLine.StartsWith('[')) {
        return $null
    }

    $isArray = $TrimmedLine.StartsWith('[[')
    $startIdx = if ($isArray) { 2 } else { 1 }
    $len = $TrimmedLine.Length
    $inQuote = [char]0
    $escaped = $false
    $endIdx = -1
    $afterIdx = $len

    for ($i = $startIdx; $i -lt $len; $i++) {
        $ch = $TrimmedLine[$i]
        if ($inQuote -ne [char]0) {
            if ($inQuote -eq '"' -and $escaped) {
                $escaped = $false
                continue
            }
            if ($inQuote -eq '"' -and $ch -eq '\') {
                $escaped = $true
                continue
            }
            if ($ch -eq $inQuote) {
                $inQuote = [char]0
            }
            continue
        }
        if ($ch -eq '"' -or $ch -eq "'") {
            $inQuote = $ch
            continue
        }
        if ($ch -eq ']') {
            if ($isArray) {
                if (($i + 1) -lt $len -and $TrimmedLine[$i + 1] -eq ']') {
                    $endIdx = $i
                    $afterIdx = $i + 2
                    break
                }
                return $null
            } else {
                $endIdx = $i
                $afterIdx = $i + 1
                break
            }
        }
    }

    if ($endIdx -lt 0) {
        return $null
    }

    $tail = if ($afterIdx -lt $len) { $TrimmedLine.Substring($afterIdx).Trim() } else { "" }
    if ($tail.Length -gt 0 -and -not $tail.StartsWith('#')) {
        return $null
    }

    $headerBody = $TrimmedLine.Substring($startIdx, $endIdx - $startIdx)
    $segments = New-Object System.Collections.Generic.List[string]
    $buf = New-Object System.Text.StringBuilder
    $inQuote = [char]0
    $escaped = $false

    for ($i = 0; $i -lt $headerBody.Length; $i++) {
        $ch = $headerBody[$i]
        if ($inQuote -ne [char]0) {
            if ($inQuote -eq '"' -and $escaped) {
                [void]$buf.Append($ch)
                $escaped = $false
                continue
            }
            if ($inQuote -eq '"' -and $ch -eq '\') {
                [void]$buf.Append($ch)
                $escaped = $true
                continue
            }
            if ($ch -eq $inQuote) {
                $inQuote = [char]0
                [void]$buf.Append($ch)
                continue
            }
            [void]$buf.Append($ch)
            continue
        }
        if ($ch -eq '"' -or $ch -eq "'") {
            $inQuote = $ch
            [void]$buf.Append($ch)
            continue
        }
        if ($ch -eq '.') {
            $seg = $buf.ToString().Trim()
            if ($seg.Length -ge 2 -and (($seg.StartsWith('"') -and $seg.EndsWith('"')) -or ($seg.StartsWith("'") -and $seg.EndsWith("'")))) {
                $seg = $seg.Substring(1, $seg.Length - 2).Trim()
            }
            $segments.Add($seg)
            [void]$buf.Clear()
            continue
        }
        [void]$buf.Append($ch)
    }

    $lastSeg = $buf.ToString().Trim()
    if ($lastSeg.Length -ge 2 -and (($lastSeg.StartsWith('"') -and $lastSeg.EndsWith('"')) -or ($lastSeg.StartsWith("'") -and $lastSeg.EndsWith("'")))) {
        $lastSeg = $lastSeg.Substring(1, $lastSeg.Length - 2).Trim()
    }
    $segments.Add($lastSeg)

    return ,($segments.ToArray())
}

function Update-TomlMultilineState {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Line,
        [AllowNull()][string]$CurrentDelim
    )

    $delim = $CurrentDelim
    $inSingleLine = [char]0
    $escaped = $false
    $len = $Line.Length
    $i = 0

    while ($i -lt $len) {
        if ($null -ne $delim) {
            $qChar = $delim[0]
            $ch = $Line[$i]
            if ($qChar -eq '"' -and $escaped) {
                $escaped = $false
                $i++
                continue
            }
            if ($qChar -eq '"' -and $ch -eq '\') {
                $escaped = $true
                $i++
                continue
            }
            if (($i + 2) -lt $len -and $Line.Substring($i, 3) -eq $delim) {
                $extra = 0
                while ($extra -lt 2 -and ($i + 3 + $extra) -lt $len -and $Line[$i + 3 + $extra] -eq $qChar) {
                    $extra++
                }
                $delim = $null
                $escaped = $false
                $i += 3 + $extra
                continue
            }
            $i++
            continue
        }

        $ch = $Line[$i]
        if ($inSingleLine -ne [char]0) {
            if ($inSingleLine -eq '"' -and $escaped) {
                $escaped = $false
                $i++
                continue
            }
            if ($inSingleLine -eq '"' -and $ch -eq '\') {
                $escaped = $true
                $i++
                continue
            }
            if ($ch -eq $inSingleLine) {
                $inSingleLine = [char]0
            }
            $i++
            continue
        }

        if ($ch -eq '#') {
            break
        }
        if (($i + 2) -lt $len) {
            $tri = $Line.Substring($i, 3)
            if ($tri -eq '"""' -or $tri -eq "'''") {
                $delim = $tri
                $escaped = $false
                $i += 3
                continue
            }
        }
        if ($ch -eq '"' -or $ch -eq "'") {
            $inSingleLine = $ch
            $escaped = $false
            $i++
            continue
        }
        $i++
    }

    return $delim
}

function Build-UpdatedCodexToml {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$McpExe,
        [Parameter(Mandatory = $true)][string]$AllowedRoot
    )

    $cmdToml = Format-TomlString -Value $McpExe
    $rootToml = Format-TomlString -Value $AllowedRoot

    $block = @(
        "[mcp_servers.gsdoc]"
        "command = $cmdToml"
        "args = []"
        ""
        "[mcp_servers.gsdoc.env]"
        "GSDOC_ALLOWED_ROOTS = $rootToml"
    ) -join "`n"

    $existingLines = @()
    if (Test-Path -LiteralPath $FilePath -PathType Leaf) {
        $raw = Get-Content -LiteralPath $FilePath -Raw -Encoding UTF8
        if ($null -ne $raw) {
            $normalized = $raw -replace "`r`n", "`n"
            $existingLines = $normalized -split "`n"
        }
    }

    # Remove any prior [mcp_servers.gsdoc] or [mcp_servers.gsdoc.*] sections cleanly (idempotent),
    # tracking multi-line """ / ''' strings so bracketed text inside strings is never modified.
    $keptLines = New-Object System.Collections.Generic.List[string]
    $skipping = $false
    $multilineDelim = $null
    foreach ($line in $existingLines) {
        if ($null -eq $multilineDelim) {
            $trimmed = $line.Trim()
            $headerSegs = Get-TomlHeaderSegments -TrimmedLine $trimmed
            if ($null -ne $headerSegs) {
                if ($headerSegs.Count -ge 2 -and $headerSegs[0] -eq "mcp_servers" -and $headerSegs[1] -eq "gsdoc") {
                    $skipping = $true
                    continue
                } else {
                    $skipping = $false
                }
            } else {
                $multilineDelim = Update-TomlMultilineState -Line $line -CurrentDelim $multilineDelim
            }
        } else {
            $multilineDelim = Update-TomlMultilineState -Line $line -CurrentDelim $multilineDelim
        }

        if (-not $skipping) {
            $keptLines.Add($line)
        }
    }

    # Trim trailing blank lines before appending cleanly
    while ($keptLines.Count -gt 0 -and [string]::IsNullOrWhiteSpace($keptLines[$keptLines.Count - 1])) {
        $keptLines.RemoveAt($keptLines.Count - 1)
    }

    $fullContent = if ($keptLines.Count -gt 0) {
        ($keptLines -join "`n") + "`n`n" + $block + "`n"
    } else {
        $block + "`n"
    }

    return [PSCustomObject]@{
        FullContent = $fullContent
        Preview     = $block
    }
}

function Apply-SafeFileWrite {
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [Parameter(Mandatory = $true)][string]$TargetPath,
        [Parameter(Mandatory = $true)][string]$PreviewText,
        [Parameter(Mandatory = $true)][string]$FullContent
    )

    $exists = Test-Path -LiteralPath $TargetPath -PathType Leaf
    $actionText = if ($exists) { "更新现有配置" } else { "创建新配置" }

    Write-Host ""
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkCyan
    Write-Host "[$Label] $actionText -> $TargetPath" -ForegroundColor Cyan
    Write-Host "拟写入的 gsdoc 配置片段预览：" -ForegroundColor Yellow
    Write-Host $PreviewText
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkCyan

    if ($DryRun) {
        Write-Host "[DryRun] 仅预览，未修改任何文件。" -ForegroundColor DarkYellow
        return
    }

    if (-not $Yes) {
        $reply = Read-Host "确认写入 $TargetPath ? [y/N]"
        if ([string]::IsNullOrWhiteSpace($reply) -or ($reply.Trim() -notmatch '^(y|yes)$')) {
            Write-Host "[跳过] 用户取消了 $Label 配置修改。" -ForegroundColor Yellow
            return
        }
    }

    if ($exists) {
        $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
        $backupPath = "$TargetPath.bak.$timestamp"
        Copy-Item -LiteralPath $TargetPath -Destination $backupPath -Force
        Write-Host "[备份] 已创建原配置备份: $backupPath" -ForegroundColor Green
    }

    Write-Utf8NoBom -Path $TargetPath -Content $FullContent
    Write-Host "[OK] 已安全写入: $TargetPath" -ForegroundColor Green
}

function Apply-SafeSkillCopy {
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$TargetPath
    )

    $exists = Test-Path -LiteralPath $TargetPath -PathType Leaf
    Write-Host ""
    Write-Host "[$Label Skill] 复制 $SourcePath -> $TargetPath" -ForegroundColor Cyan

    if ($DryRun) {
        Write-Host "[DryRun] 仅预览，未复制 SKILL.md。" -ForegroundColor DarkYellow
        return
    }

    if (-not $Yes) {
        $prompt = if ($exists) { "目标 SKILL.md 已存在，是否备份并覆盖 $TargetPath ?" } else { "确认安装 Skill 到 $TargetPath ?" }
        $reply = Read-Host "$prompt [y/N]"
        if ([string]::IsNullOrWhiteSpace($reply) -or ($reply.Trim() -notmatch '^(y|yes)$')) {
            Write-Host "[跳过] 用户取消了 $Label Skill 安装。" -ForegroundColor Yellow
            return
        }
    }

    if ($exists) {
        $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
        $backupPath = "$TargetPath.bak.$timestamp"
        Copy-Item -LiteralPath $TargetPath -Destination $backupPath -Force
        Write-Host "[备份] 已备份原有 Skill: $backupPath" -ForegroundColor Green
    }

    $parent = Split-Path -Parent $TargetPath
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    Copy-Item -LiteralPath $SourcePath -Destination $TargetPath -Force
    Write-Host "[OK] 已安装 Skill: $TargetPath" -ForegroundColor Green
}

# ============================================================
# Main Flow
# ============================================================
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  格式文档 gsdoc — AI 工具安全接入配置 (MCP + Agent Skill)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
if ($DryRun) {
    Write-Host "[模式] DryRun 预览模式：不会修改或备份任何文件。" -ForegroundColor Yellow
}

$mcpExe = Resolve-McpExecutable -ExplicitPath $McpExePath
$skillSource = Resolve-SkillSource
$workspace = Detect-WorkspacePath -ExplicitPath $WorkspacePath

if (-not $workspace) {
    $fallbackWs = Normalize-WinPath (Join-Path $env:USERPROFILE "AI-Office-Workspace")
    if (-not $Yes -and -not $DryRun) {
        Write-Host ""
        Write-Host "[!] 未自动检测到 AI-Office-Workspace 目录。" -ForegroundColor Yellow
        $inputWs = Read-Host "请输入允许 AI 访问的工作目录路径（留空则默认 $fallbackWs）"
        $workspace = if ([string]::IsNullOrWhiteSpace($inputWs)) { $fallbackWs } else { Normalize-WinPath $inputWs }
    } else {
        $workspace = $fallbackWs
        Write-Warning "未检测到 AI-Office-Workspace，将使用默认路径 $workspace（可通过 -WorkspacePath 指定实际目录）。"
    }
}

$userHome = Normalize-WinPath $env:USERPROFILE

Write-Host ""
Write-Host "已解析绝对配置参数：" -ForegroundColor Green
Write-Host "  gsdoc-mcp.exe       : $mcpExe"
Write-Host "  GSDOC_ALLOWED_ROOTS : $workspace"
Write-Host "  SKILL.md 源文件     : $(if ($skillSource) { $skillSource } else { '未找到（仅配置 MCP）' })"

$enableAll = $Targets -contains "all"
$doAntigravity = $enableAll -or ($Targets -contains "antigravity")
$doClaude = $enableAll -or ($Targets -contains "claude")
$doCodex = $enableAll -or ($Targets -contains "codex")

# 1. Antigravity
if ($doAntigravity) {
    $agConfigPath = Normalize-WinPath (Join-Path $userHome ".gemini\config\mcp_config.json")
    $agRes = Build-UpdatedJsonConfig -FilePath $agConfigPath -McpExe $mcpExe -AllowedRoot $workspace -IncludeTypeStdio:$false
    Apply-SafeFileWrite -Label "Antigravity MCP" -TargetPath $agConfigPath -PreviewText $agRes.Preview -FullContent $agRes.FullContent

    if ($skillSource) {
        $agSkillDst = Normalize-WinPath (Join-Path $userHome ".gemini\skills\gsdoc\SKILL.md")
        Apply-SafeSkillCopy -Label "Antigravity" -SourcePath $skillSource -TargetPath $agSkillDst
    }
}

# 2. Claude Code
if ($doClaude) {
    $claudeConfigPath = Normalize-WinPath (Join-Path $userHome ".claude.json")
    $claudeRes = Build-UpdatedJsonConfig -FilePath $claudeConfigPath -McpExe $mcpExe -AllowedRoot $workspace -IncludeTypeStdio:$true
    Apply-SafeFileWrite -Label "Claude Code MCP" -TargetPath $claudeConfigPath -PreviewText $claudeRes.Preview -FullContent $claudeRes.FullContent

    if ($skillSource) {
        $claudeSkillDst = Normalize-WinPath (Join-Path $userHome ".claude\skills\gsdoc\SKILL.md")
        Apply-SafeSkillCopy -Label "Claude Code" -SourcePath $skillSource -TargetPath $claudeSkillDst
    }
}

# 3. Codex
if ($doCodex) {
    $codexConfigPath = Normalize-WinPath (Join-Path $userHome ".codex\config.toml")
    $codexRes = Build-UpdatedCodexToml -FilePath $codexConfigPath -McpExe $mcpExe -AllowedRoot $workspace
    Apply-SafeFileWrite -Label "Codex MCP" -TargetPath $codexConfigPath -PreviewText $codexRes.Preview -FullContent $codexRes.FullContent

    if ($skillSource) {
        $codexSkillDst = Normalize-WinPath (Join-Path $userHome ".codex\skills\gsdoc\SKILL.md")
        Apply-SafeSkillCopy -Label "Codex" -SourcePath $skillSource -TargetPath $codexSkillDst
    }
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
if ($DryRun) {
    Write-Host "  DryRun 预览完成。确认无误后去掉 -DryRun 即可执行写入。" -ForegroundColor Green
} else {
    Write-Host "  AI 工具接入流程完成！请重启对应 AI 客户端使 MCP 生效。" -ForegroundColor Green
}
Write-Host "============================================================" -ForegroundColor Green
