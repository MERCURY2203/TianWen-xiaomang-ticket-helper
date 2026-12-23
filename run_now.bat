@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
color 0A
title TIANWEN - Xiaomang Ticket Helper

if not exist ".venv\Scripts\python.exe" (
    echo [TIANWEN] First-time setup: creating .venv and installing dependencies...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Python not found. Please install Python 3.10-3.13 and check "Add python.exe to PATH".
        pause
        exit /b 1
    )
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Failed to install dependencies. Please check your network and retry.
        pause
        exit /b 1
    )
)

if not "%~1"=="" (
    ".venv\Scripts\python.exe" main.py %*
    pause
    exit /b %ERRORLEVEL%
)

".venv\Scripts\python.exe" matrix_ui.py
endlocal
