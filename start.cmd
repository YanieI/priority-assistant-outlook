@echo off
setlocal
cd /d "%~dp0"
set "PRIORITY_NODE=node"
where node >nul 2>nul
if errorlevel 1 set "PRIORITY_NODE=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"
if not "%PRIORITY_NODE%"=="node" if not exist "%PRIORITY_NODE%" (
  echo Node.js 22 or newer is required. Install Node.js, then run this file again.
  pause
  exit /b 1
)
"%PRIORITY_NODE%" --input-type=module -e "if (Number(process.versions.node.split('.')[0]) < 22) { console.error('Node.js 22 or newer is required.'); process.exit(1); }"
if errorlevel 1 (
  pause
  exit /b 1
)
if exist ".env" (
  "%PRIORITY_NODE%" --env-file=.env server.mjs
) else (
  "%PRIORITY_NODE%" server.mjs
)
if errorlevel 1 pause
