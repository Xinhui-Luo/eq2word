@echo off
chcp 65001 >nul
title eq2word One-Click Setup
cd /d "%~dp0"

echo ========================================================
echo   eq2word One-Click Setup (Windows)
echo ========================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    where py >nul 2>nul
    if %errorlevel% neq 0 (
        echo [!] Python 3 not found. Trying to install via winget...
        where winget >nul 2>nul
        if %errorlevel% equ 0 (
            winget install --id Python.Python.3.12 -e --accept-source-agreements --accept-package-agreements
            echo.
            echo [!] Python installed. Please CLOSE this window and double-click this script again!
            pause
            exit /b 0
        ) else (
            echo [X] Please install Python 3 from https://www.python.org/downloads/ (check "Add python.exe to PATH"), then double-click again.
            pause
            exit /b 1
        )
    ) else (
        py -3 "%~dp0scripts\auto_setup.py" %*
    )
) else (
    python "%~dp0scripts\auto_setup.py" %*
)

echo.
pause
