@echo off
setlocal
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
cd /d "%~dp0"

echo ExcelTranslator launcher
echo.
"%~dp0ExcelTranslator.exe" --no-pause %*
set "RC=%ERRORLEVEL%"

echo.
echo ExitCode=%RC%
echo Press any key to close...
pause >nul
endlocal
