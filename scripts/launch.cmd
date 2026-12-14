@echo off
rem Starts the MCP server. stdout is the JSON-RPC channel: nothing else may print to it.
rem   launch.cmd          start the server
rem   launch.cmd --warm   only provision Python and packages (SessionStart pre-warm)
setlocal

rem COM needs the caller to match the Notes Client bitness: Notes under WOW6432Node means 32-bit
set "ARCH=x86_64"
reg query "HKLM\SOFTWARE\WOW6432Node\Lotus\Notes" >nul 2>&1 && set "ARCH=x86"

rem Prefer the system uv; fall back to the copy setup.ps1 installs into the plugin data dir
set "UV=uv"
where uv >nul 2>&1 || set "UV=%NOTES_PLUGIN_DATA%\bin\uv.exe"

set "RUN="%UV%" run --quiet --no-project --python cpython-3.13-windows-%ARCH%-none --with-editable "%NOTES_PLUGIN_ROOT%" python"
if "%~1"=="--warm" (
  %RUN% -c "import notes_mcp.server" 1>&2
) else (
  %RUN% -m notes_mcp.server
)
