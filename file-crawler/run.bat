@echo off
setlocal enabledelayedexpansion

REM Check if venv exists
if not exist venv (
    echo.
    echo [ERROR] Virtual environment not found!
    echo.
    echo Please run setup.bat first:
    echo   1. Double-click setup.bat
    echo   2. Wait for setup to complete
    echo   3. Then run this file again
    echo.
    pause
    exit /b 1
)

REM Run app with pythonw (no console window)
start "" venv\Scripts\pythonw.exe main.py
exit /b 0
