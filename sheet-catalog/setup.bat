@echo off
setlocal enabledelayedexpansion

echo.
echo ============================================
echo   Sheet Catalog - Setup
echo ============================================
echo.

REM Check if Python is installed
echo [CHECK] Looking for Python 3.12 or newer...
py -3.12 --version >nul 2>&1
if errorlevel 1 (
    py --version >nul 2>&1
    if errorlevel 1 (
        python --version >nul 2>&1
        if errorlevel 1 (
            echo [ERROR] Python not found!
            echo.
            echo Download Python 3.12.0 from:
            echo https://www.python.org/downloads/release/python-3120/
            echo.
            echo Or search Microsoft Store for: Python 3.12
            echo https://apps.microsoft.com/search?query=python%%203.12
            echo.
            echo After installation, make sure to CHECK "Add Python to PATH"
            echo Then run this setup.bat again.
            echo.
            pause
            exit /b 1
        ) else (
            set "PYTHON=python"
        )
    ) else (
        set "PYTHON=py"
    )
) else (
    set "PYTHON=py -3.12"
)

echo [OK] Python found: %PYTHON%
%PYTHON% --version
echo.

REM Check if pip is available
echo [CHECK] Checking pip availability...
%PYTHON% -m pip --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] pip not found. Please reinstall Python with pip enabled.
    pause
    exit /b 1
)
echo [OK] pip found
echo.

REM Create virtual environment
echo [SETUP] Creating virtual environment...
if exist .venv (
    echo [SKIP] .venv already exists
) else (
    %PYTHON% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Failed to create virtual environment
        pause
        exit /b 1
    )
    echo [OK] .venv created
)
echo.

REM Activate virtual environment
echo [SETUP] Activating virtual environment...
call .venv\Scripts\activate.bat
if errorlevel 1 (
    echo [ERROR] Failed to activate .venv
    pause
    exit /b 1
)
echo [OK] .venv activated
echo.

REM Install requirements
echo [SETUP] Installing packages from requirements.txt...
python -m pip install --upgrade pip >nul 2>&1
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] Failed to install requirements
    pause
    exit /b 1
)
echo [OK] All packages installed
echo.

REM Verify installation
echo [VERIFY] Testing imports...
python -c "import openpyxl; import tkinter; print('[OK] All imports successful')" 2>nul
if errorlevel 1 (
    echo [WARNING] Could not verify imports
) else (
    echo [OK] All libraries verified
)
echo.

REM Success message
echo ============================================
echo   Setup Complete!
echo ============================================
echo.
echo You can now run the application:
echo   - Double-click: run.bat
echo   - Or from command line: run.bat
echo.
pause
exit /b 0
