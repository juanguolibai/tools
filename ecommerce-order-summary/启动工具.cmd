@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0" || goto failed
set "PYTHONUTF8=1"
set "PYTHONUNBUFFERED=1"
echo [1/3] Checking Python environment...
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 goto failed
)
echo [2/3] Checking Flask and openpyxl...
".venv\Scripts\python.exe" -c "import flask, openpyxl" >nul 2>&1
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m ensurepip --upgrade
    if errorlevel 1 goto failed
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto failed
)
echo [3/3] Starting the local server on port 5001...
if /i "%~1"=="--no-browser" (
    ".venv\Scripts\python.exe" app.py
) else (
    ".venv\Scripts\python.exe" app.py --open-browser
)
if errorlevel 1 goto failed
exit /b 0

:failed
echo Startup failed. See the error above and startup.log if created.
pause
exit /b 1
