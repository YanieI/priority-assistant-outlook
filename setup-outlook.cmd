@echo off
setlocal
cd /d "%~dp0"
set "PRIORITY_PWSH=pwsh"
where pwsh >nul 2>nul
if errorlevel 1 set "PRIORITY_PWSH=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\native\powershell\pwsh.exe"
if not "%PRIORITY_PWSH%"=="pwsh" if not exist "%PRIORITY_PWSH%" (
  echo PowerShell 7 or newer is required. No certificate store changes were made.
  pause
  exit /b 1
)
"%PRIORITY_PWSH%" -NoProfile -File "%~dp0scripts\prepare-outlook.ps1"
if errorlevel 1 (
  pause
  exit /b 1
)
echo.
echo HTTPS files are ready. This setup does not install trust or an Outlook add-in.
echo Review certs\certificate-info.json and the README for the final approval and installation steps.
pause
