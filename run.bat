@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON=py -3"
) else (
    set "PYTHON=python"
)

if not exist ".venv\Scripts\python.exe" (
    echo Creating a local Python environment...
    %PYTHON% -m venv .venv
    if errorlevel 1 goto :error
)

echo Checking dependencies...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 goto :error

start "" ".venv\Scripts\pythonw.exe" "app.py"
exit /b 0

:error
echo.
echo Failed to start. Make sure Python 3.11 or newer is installed and added to PATH.
pause
exit /b 1
