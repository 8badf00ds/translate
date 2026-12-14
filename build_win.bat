@echo off
setlocal EnableExtensions
cd /d "%~dp0"

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "VENV=.venv-build"
set "PY=%VENV%\Scripts\python.exe"

if exist "%PY%" goto :deps

echo [1/4] Creating isolated virtual environment in %VENV% ...
py -3.11 -m venv "%VENV%" >nul 2>&1
if exist "%PY%" goto :deps
py -3 -m venv "%VENV%" >nul 2>&1
if exist "%PY%" goto :deps
python -m venv "%VENV%" >nul 2>&1
if not exist "%PY%" goto :no_python

:deps
echo [2/4] Installing build dependencies ...
"%PY%" -m pip install --upgrade pip
if errorlevel 1 goto :fail

echo Installing CPU-only PyTorch ...
"%PY%" -m pip install torch==2.15.0 --index-url https://download.pytorch.org/whl/cpu
if errorlevel 1 goto :fail

"%PY%" -m pip install -r requirements-build.txt
if errorlevel 1 goto :fail

echo [3/4] Preparing model, running tests and packaging ...
"%PY%" scripts\build.py %*
if errorlevel 1 goto :fail

echo.
echo [4/4] Build completed successfully.
echo Portable folder: dist\ExcelTranslator\
echo Zip package:     dist\ExcelTranslator-win-x64.zip
echo.
pause
exit /b 0

:no_python
echo.
echo [ERROR] Python 3.11 x64 was not found.
echo Install it from https://www.python.org/downloads/windows/ and enable "Add python.exe to PATH".
echo.
pause
exit /b 1

:fail
echo.
echo [ERROR] Build failed. See the messages above.
echo.
pause
exit /b 1
