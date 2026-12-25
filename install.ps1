<#
.SYNOPSIS
    One-click installer for CorelKit GeoPlot (Way-A) Antigravity Plugin on Windows.
.DESCRIPTION
    Copies the plugin into %USERPROFILE%\.gemini\config\plugins\corelkit-geoplot
    and pre-syncs the uv Python environment for the MCP server.
#>
param(
    [string]$TargetDir = "$env:USERPROFILE\.gemini\config\plugins\corelkit-geoplot",
    [switch]$SkipSync
)

$ErrorActionPreference = "Stop"
$SourceDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "=== CorelKit GeoPlot (Way-A) Plugin Installer ===" -ForegroundColor Cyan
Write-Host "Source: $SourceDir"
Write-Host "Target: $TargetDir"

if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Warning "未检测到 uv。请先运行: winget install astral-sh.uv 或 powershell -ExecutionPolicy ByPass -c `"irm https://astral.sh/uv/install.ps1 | iex`""
    exit 1
}

if (Test-Path $TargetDir) {
    Write-Host "Updating existing plugin directory..." -ForegroundColor Yellow
} else {
    New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
}

# Copy plugin files excluding .venv, __pycache__, and .pytest_cache
$excludeDirs = @(".venv", "__pycache__", ".pytest_cache", ".git")
Get-ChildItem -Path $SourceDir -Recurse -Force | ForEach-Object {
    $rel = $_.FullName.Substring($SourceDir.Length).TrimStart('\', '/')
    $parts = $rel -split '[\\/]'
    foreach ($ex in $excludeDirs) {
        if ($parts -contains $ex) { return }
    }
    $dest = Join-Path $TargetDir $rel
    if ($_.PSIsContainer) {
        if (-not (Test-Path $dest)) {
            New-Item -ItemType Directory -Path $dest -Force | Out-Null
        }
    } else {
        $destParent = Split-Path -Parent $dest
        if (-not (Test-Path $destParent)) {
            New-Item -ItemType Directory -Path $destParent -Force | Out-Null
        }
        Copy-Item -Path $_.FullName -Destination $dest -Force
    }
}

if (-not $SkipSync) {
    Write-Host "Syncing MCP server Python dependencies via uv..." -ForegroundColor Cyan
    Push-Location (Join-Path $TargetDir "mcp_server")
    try {
        uv sync
        if ($LASTEXITCODE -ne 0) {
            throw "uv sync failed with exit code $LASTEXITCODE"
        }
    } finally {
        Pop-Location
    }
}

Write-Host "`n安装完成！插件目录: $TargetDir" -ForegroundColor Green
Write-Host "提示：可在 Antigravity 的 Customizations -> Plugins 中查看或管理 corelkit-geoplot。" -ForegroundColor Green
