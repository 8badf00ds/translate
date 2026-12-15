@echo off
setlocal
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
cd /d "%~dp0"
set "OUT=%~dp0diagnose_console.txt"

echo Running ExcelTranslator diagnostics...
echo.
"%~dp0ExcelTranslator.exe" --no-pause --diagnose > "%OUT%" 2>&1
set "RC=%ERRORLEVEL%"

echo ExitCode=%RC%
echo.
if exist "%OUT%" type "%OUT%"
echo.
echo Saved console output: %OUT%
echo Also check: %~dp0diagnose.log
echo.
echo Press any key to close...
pause >nul
endlocal
