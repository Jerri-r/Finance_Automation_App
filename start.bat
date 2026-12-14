@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHONPATH=%~dp0;%PYTHONPATH%"

set "PYTHON_CMD="
where python >nul 2>&1 && set "PYTHON_CMD=python"
if not defined PYTHON_CMD (
    where py >nul 2>&1 && set "PYTHON_CMD=py -3"
)

if not defined PYTHON_CMD (
    echo [ERROR] Python 3 was not found. Please install Python 3 and check "Add Python to PATH".
    pause
    exit /b 1
)

echo Starting Finance Reconciliation Studio...
%PYTHON_CMD% main_gui.py
if errorlevel 1 (
    echo.
    echo [ERROR] The application exited unexpectedly. Please check the messages above.
    pause
)