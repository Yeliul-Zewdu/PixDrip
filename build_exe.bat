@echo off
REM Build PixDrip into a Windows executable
REM Optional: replace assets\app_icon.ico with your own icon

python -m pip install -r requirements.txt
python -m pip install pyinstaller

pyinstaller --noconfirm --onefile --windowed --name PixDrip --icon assets\Ylogo.png pixdrip.py

echo Build complete. EXE available in dist\PixDrip.exe
