# SessionStart: make sure uv exists and pre-provision Python and packages, so the
# MCP server's first start does not run past the client's connection timeout.
# Once this plugin version has succeeded, later runs only check the marker file.
param([string]$Root, [string]$Data)

[Console]::OutputEncoding = [Text.Encoding]::UTF8
$version = (Get-Content (Join-Path $Root '.claude-plugin/plugin.json') -Raw -Encoding UTF8 | ConvertFrom-Json).version
$marker = Join-Path $Data "ready-$version"
if (Test-Path $marker) { exit 0 }
New-Item -ItemType Directory -Force $Data | Out-Null

$bin = Join-Path $Data 'bin'
if (-not (Get-Command uv -ErrorAction SilentlyContinue) -and -not (Test-Path (Join-Path $bin 'uv.exe'))) {
    # Leave the user's PATH alone: install into the plugin data dir, which is
    # removed together with the plugin
    $env:UV_INSTALL_DIR = $bin
    $env:UV_NO_MODIFY_PATH = '1'
    powershell -NoProfile -ExecutionPolicy Bypass -Command "irm https://astral.sh/uv/install.ps1 | iex" *> $null
    if (-not (Test-Path (Join-Path $bin 'uv.exe'))) {
        Write-Output "notes-mcp: uv is not installed and installing it automatically failed (needs access to astral.sh and github.com). Install uv by hand, then start a new session."
        exit 0
    }
    Write-Output "notes-mcp: uv was not installed; installed a private copy for this plugin at $bin."
}

$env:NOTES_PLUGIN_ROOT = $Root
$env:NOTES_PLUGIN_DATA = $Data
$log = Join-Path $Data 'setup.log'
cmd /c "`"$(Join-Path $Root 'scripts\launch.cmd')`" --warm" *> $log
if ($LASTEXITCODE -ne 0) {
    Write-Output "notes-mcp: preparing the Python environment failed, so the Notes tools are unavailable this session. Details: $log"
    exit 0
}
New-Item -ItemType File -Force $marker | Out-Null
