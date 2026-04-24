@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  echo [ERROR] Virtual environment missing.
  echo.
  echo Run setup.bat first. It will:
  echo - check Python installation
  echo - create .venv
  echo - install requirements
  echo.
  pause
  exit /b 1
)

".venv\Scripts\python.exe" -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Required dependencies are not installed in .venv.
  echo.
  echo Run setup.bat first. It will install all requirements.
  echo.
  pause
  exit /b 1
)

REM Run app with pythonw (no console window)
start "" ".venv\Scripts\pythonw.exe" app.py
endlocal
exit /b 0
