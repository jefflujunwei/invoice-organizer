@echo off
setlocal
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Python .venv not found.
    pause
    exit /b 1
)
title Reimbursement Tool
echo Starting local server, please wait...
".venv\Scripts\python.exe" run.py %*
if errorlevel 1 (
    echo.
    echo [ERROR] Program exited abnormally.
    pause
)
