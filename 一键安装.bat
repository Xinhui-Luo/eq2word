@echo off
chcp 65001 >nul
title eq2word One-Click Setup
cd /d "%~dp0"
setlocal EnableDelayedExpansion

echo ========================================================
echo   eq2word One-Click Setup (Windows)
echo ========================================================
echo.

REM Verify a real Python 3.8+ runtime (not the 0-byte Microsoft Store WindowsApps alias)
set "PY_CMD="
python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>nul
if !errorlevel! equ 0 (
    set "PY_CMD=python"
) else (
    py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>nul
    if !errorlevel! equ 0 (
        set "PY_CMD=py -3"
    )
)

if "!PY_CMD!"=="" (
    echo [INFO] Python 3.8+ not found. Trying to install via winget...
    where winget >nul 2>nul
    if !errorlevel! equ 0 (
        winget install --id Python.Python.3.12 -e --accept-source-agreements --accept-package-agreements
        if !errorlevel! equ 0 (
            echo.
            echo [OK] Python installed. Please CLOSE this window and double-click this script again.
            pause
            exit /b 0
        ) else (
            set "WINGET_ERR=!errorlevel!"
            echo.
            echo [X] winget failed to install Python automatically ^(exit code: !WINGET_ERR!^).
            echo [X] Please install Python 3 from https://www.python.org/downloads/ ^(check "Add python.exe to PATH"^), then double-click again.
            pause
            exit /b 1
        )
    ) else (
        echo [X] Please install Python 3 from https://www.python.org/downloads/ ^(check "Add python.exe to PATH"^), then double-click again.
        pause
        exit /b 1
    )
)

!PY_CMD! "%~dp0scripts\auto_setup.py" %*

echo.
pause
