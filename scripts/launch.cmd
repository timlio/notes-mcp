@echo off
rem Starts the MCP server for any plugin host (Claude Code, Antigravity, ...).
rem stdout is the JSON-RPC channel: nothing else may print to it.
rem   launch.cmd          start the server
rem   launch.cmd --warm   only provision Python and packages (SessionStart pre-warm)
setlocal

rem The plugin root is this script's parent folder, whoever launched it
for %%I in ("%~dp0..") do set "ROOT=%%~fI"

rem Writable per-plugin folder: whatever the host provides, else a fixed one
set "DATA=%NOTES_PLUGIN_DATA%"
if not defined DATA set "DATA=%PLUGIN_DATA%"
if not defined DATA set "DATA=%LOCALAPPDATA%\notes-mcp"

rem COM needs the caller to match the Notes Client bitness: Notes under WOW6432Node means 32-bit
set "ARCH=x86_64"
reg query "HKLM\SOFTWARE\WOW6432Node\Lotus\Notes" >nul 2>&1 && set "ARCH=x86"

rem Prefer the system uv; else a private copy in the data folder, installed on first
rem use without touching the user's PATH (setup.ps1 does the same at SessionStart)
set "UV=uv"
where uv >nul 2>&1 && goto :run
set "UV=%DATA%\bin\uv.exe"
if exist "%UV%" goto :run
set "UV_INSTALL_DIR=%DATA%\bin"
set "UV_NO_MODIFY_PATH=1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm https://astral.sh/uv/install.ps1 | iex" 1>&2
if not exist "%UV%" (
  echo notes-mcp: uv is not installed and installing it automatically failed. Install uv by hand. 1>&2
  exit /b 1
)

:run
set "RUN="%UV%" run --quiet --no-project --python cpython-3.13-windows-%ARCH%-none --with-editable "%ROOT%" python"
if "%~1"=="--warm" (
  %RUN% -c "import notes_mcp.server" 1>&2
) else (
  %RUN% -m notes_mcp.server
)
