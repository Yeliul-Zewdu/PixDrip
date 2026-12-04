@echo off
setlocal
cd /d "%~dp0"

REM Build PixDrip into a Windows executable
set "PYTHON_EXE=python"
if exist ".venv\Scripts\python.exe" set "PYTHON_EXE=.venv\Scripts\python.exe"

"%PYTHON_EXE%" -m pip install --upgrade pip
if exist "requirements.txt" "%PYTHON_EXE%" -m pip install -r requirements.txt
"%PYTHON_EXE%" -m pip install pyinstaller

"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean PixDrip.spec
if errorlevel 1 (
    echo Build failed.
    exit /b 1
)

echo Build complete. EXE available in dist\PixDrip.exe
endlocal
