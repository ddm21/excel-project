# Setup Instructions

Choose the setup method based on your situation:

## Option 1: Simple Setup (setup.bat) - Recommended for most users

**Requirements:** Python 3.9+ already installed on your computer

**Steps:**
1. Download/extract this folder
2. Double-click `setup.bat`
3. Wait for setup to complete
4. Done! Double-click `run.bat` to start the app

**What it does:**
- Checks if Python is installed
- Creates a virtual environment (venv)
- Installs all required packages
- Verifies everything works

**If it fails:**
- Make sure Python is installed: https://www.python.org/downloads
- Make sure "Add Python to PATH" was checked during Python installation
- Try again

---

## Option 2: Advanced Setup (setup.ps1) - For users without Python

**Requirements:** Windows 10+ with PowerShell

**Steps:**
1. Download/extract this folder
2. Right-click `setup.ps1`
3. Select "Run with PowerShell"
4. Click "Yes" if prompted about running scripts
5. Wait for setup to complete (may download Python, ~2 mins)
6. Done! Double-click `run.bat` to start the app

**What it does:**
- Automatically detects if Python is installed
- If not found, downloads and installs Python 3.12
- Creates a virtual environment (venv)
- Installs all required packages
- Verifies everything works

**If you get PowerShell execution error:**
1. Open PowerShell as Administrator
2. Run: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
3. Type `Y` and press Enter
4. Try again

---

## Manual Setup (if both scripts fail)

1. Install Python from https://www.python.org/downloads/
   - Download Python 3.9 or newer
   - **IMPORTANT:** Check "Add Python to PATH" during installation

2. Open Command Prompt/PowerShell in this folder

3. Run these commands:
   ```bash
   python -m venv venv
   venv\Scripts\activate.bat
   python -m pip install -r requirements.txt
   ```

4. Done! Run `run.bat` to start

---

## Troubleshooting

**"Python not found"**
- Install Python: https://www.python.org/downloads
- Make sure "Add Python to PATH" is checked

**"pip not found"**
- Reinstall Python with "pip" option enabled

**"Permission denied" on setup.ps1**
- Right-click setup.ps1 → "Run with PowerShell"
- Or enable script execution (see "If you get PowerShell execution error" above)

**"Requirements installation failed"**
- Make sure you have internet connection
- Try running setup again
- Check that requirements.txt is in the folder

**Application won't start after setup**
- Try double-clicking `run.bat` again
- Make sure the venv folder exists
- Try running manual setup (see above)

---

## After Setup

Once setup is complete:
- **To run app:** Double-click `run.bat`
- **To update packages:** Delete `venv` folder and run setup again
- **To troubleshoot:** Run setup again to verify everything

---

## What Gets Installed

The setup installs these Python packages:
- `customtkinter` - Modern GUI framework
- `pandas` - Data handling
- `openpyxl` - Excel file generation
- `pyinstaller` - (Optional, for .exe creation)

All packages are isolated in the `venv` folder and don't affect your system.

---

## System Requirements

- **OS:** Windows 10 or newer
- **RAM:** 512 MB minimum (1 GB recommended)
- **Disk Space:** 500 MB for Python + packages
- **Internet:** Required for initial setup

## Questions?

If setup still fails:
1. Make sure Python is installed and "Add Python to PATH" was checked
2. Try deleting `venv` folder and running setup again
3. Try the manual setup method
4. Check that you're in the correct folder
