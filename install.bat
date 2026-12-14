@echo off
setlocal
cd /d "%~dp0"
title SOLIDWORKS AI MCP - One-Click Installer

echo ============================================================
echo   SOLIDWORKS AI MCP Assistant - Automatic Windows Installer
echo ============================================================
echo.

if not exist "sw_bot.py" (
    echo [ERROR] sw_bot.py not found in this folder.
    echo Please extract the entire ZIP archive before running install.bat.
    goto :fail
)

echo [1/4] Checking Python 3.10+...
set "PY_CMD="

py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=py -3"
    goto :found_python
)

python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=python"
    goto :found_python
)

echo [ERROR] Python 3.10 or newer was not found on PATH.
echo Please download Python from: https://www.python.org/downloads/
echo IMPORTANT: Check "Add python.exe to PATH" during installation, then re-run install.bat.
goto :fail

:found_python
for /f "delims=" %%v in ('%PY_CMD% --version') do echo       Found: %%v

echo.
echo [2/4] Preparing virtual environment (.venv)...
if not exist ".venv\Scripts\python.exe" (
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Failed to create virtual environment.
        goto :fail
    )
) else (
    echo       Existing .venv found, reusing it.
)

echo.
echo [3/4] Installing dependencies (fastmcp, pywin32, pillow)...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul 2>&1
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] Failed to install required Python packages.
    goto :fail
)

echo.
echo [4/4] Configuring Claude Desktop...
".venv\Scripts\python.exe" setup_claude.py %*
if errorlevel 1 (
    echo [ERROR] Failed to configure Claude Desktop.
    goto :fail
)

echo.
echo ============================================================
echo   INSTALLATION COMPLETE!
echo ============================================================
echo.
tasklist /FI "IMAGENAME eq claude.exe" 2>nul | find /I "claude.exe" >nul
if not errorlevel 1 (
    choice /C YN /N /M "Claude Desktop is currently running. Close it now to reload tools? [Y/N]: "
    if not errorlevel 2 (
        taskkill /F /IM claude.exe >nul 2>&1
        echo [OK] Claude Desktop closed. Reopen it from the Start menu.
    )
)

echo.
echo Next steps:
echo   1. Open SOLIDWORKS (enable Tools -^> Add-Ins -^> SOLIDWORKS Simulation for FEA).
echo   2. Open Claude Desktop and verify "solidworks-bot" appears in the tools menu.
echo.
pause
exit /b 0

:fail
echo.
echo Installation failed. Review the error message above.
pause
exit /b 1
