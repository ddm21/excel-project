@echo off
setlocal
cd /d "%~dp0"

echo === Build EXE (PyInstaller) ===
echo.

if not exist ".venv\Scripts\python.exe" (
  echo [ERROR] .venv not found.
  echo Run setup.bat first.
  pause
  exit /b 1
)

echo Installing/updating build tools in .venv ...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
  echo [ERROR] Failed to install build dependencies.
  pause
  exit /b 1
)

echo.
echo Cleaning old build artifacts ...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist SheetCatalog.spec del /q SheetCatalog.spec

echo.
echo Building Windows EXE (one-file, windowed) ...
".venv\Scripts\pyinstaller.exe" ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name "SheetCatalog" ^
  --hidden-import openpyxl ^
  --hidden-import et_xmlfile ^
  app.py

if errorlevel 1 (
  echo.
  echo [ERROR] Build failed.
  pause
  exit /b 1
)

echo.
echo Build success.
echo EXE path: %CD%\dist\SheetCatalog.exe
echo.
echo Note: Unsigned EXEs can trigger Windows Defender false positives.
echo If this happens, use run.bat or sign the EXE with a code-signing certificate.
pause
exit /b 0
