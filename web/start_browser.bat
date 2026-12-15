@echo off
setlocal
cd /d "%~dp0"
echo Starting ExcelTranslator Web...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0serve.ps1"
echo.
echo Local server stopped.
pause
endlocal
