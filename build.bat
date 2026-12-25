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

echo Installing build dependencies...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements-dev.txt
if errorlevel 1 goto :error

echo Building the executable...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --windowed ^
    --name "kontur-set-aggregator" ^
    --collect-all tkinterdnd2 ^
    app.py
if errorlevel 1 goto :error

echo.
echo Done. The program is in dist\kontur-set-aggregator\
echo Copy the whole folder and run kontur-set-aggregator.exe inside it.
exit /b 0

:error
echo.
echo Build failed. See messages above.
pause
exit /b 1
