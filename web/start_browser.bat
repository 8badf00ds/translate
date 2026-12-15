@echo off
setlocal
cd /d "%~dp0"
echo Starting ExcelTranslator Web...
echo Keep this window open while using the page. Close it to stop the local server.
echo Do NOT double-click index.html directly.
echo.
where powershell >nul 2>nul
if errorlevel 1 (
  echo [ERROR] PowerShell was not found on this computer.
  echo Please use Windows 10/11 with PowerShell 5.1 or later.
  echo.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0serve.ps1"
if errorlevel 1 (
  echo.
  echo [ERROR] The local server exited with an error. See messages above.
)
echo.
pause
endlocal
