@echo off
setlocal
cd /d "%~dp0"

echo.
echo ============================================
echo   File Crawler - Build EXE
echo ============================================
echo.

if not exist "venv\Scripts\python.exe" (
    echo [ERROR] venv not found.
    echo Run setup.bat first.
    echo.
    pause
    exit /b 1
)

echo [SETUP] Installing build dependencies in venv...
"venv\Scripts\python.exe" -m pip install --upgrade pip >nul
"venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [ERROR] Failed to install build dependencies.
    echo.
    pause
    exit /b 1
)

echo.
echo [CLEAN] Removing old build artifacts...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist FileCrawler.spec del /q FileCrawler.spec

echo.
echo [BUILD] Creating portable EXE...
"venv\Scripts\pyinstaller.exe" ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name "FileCrawler" ^
  --collect-all customtkinter ^
  --hidden-import pandas ^
  --hidden-import openpyxl ^
  --hidden-import et_xmlfile ^
  main.py

if errorlevel 1 (
    echo.
    echo [ERROR] EXE build failed.
    echo.
    pause
    exit /b 1
)

echo.
echo [OK] Build complete.
echo EXE: %CD%\dist\FileCrawler.exe
echo.
echo Note: Unsigned EXEs may trigger Windows Defender false positives.
echo If flagged, keep using run.bat (venv mode) or sign the EXE.
echo.
pause
exit /b 0

