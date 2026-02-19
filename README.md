# PixDrip

PixDrip is a clean, modern Python desktop app for image format conversion:

- PNG ⇄ JPEG
- JPEG ⇄ WEBP
- PNG/JPEG/WEBP/BMP/TIFF/GIF/ICO conversions

## Features

- Modern dark UI using Tkinter + ttk styling.
- Batch conversion with file list preview.
- Output folder selector.
- Adjustable quality for JPEG/WEBP.
- Logo placeholder panel in header for branding.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python pixdrip.py
```

## Build as an EXE (Windows)

### Option 1: one command
Run:

```bat
build_exe.bat
```

### Option 2: manual PyInstaller

```bash
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name PixDrip --icon assets/Ylogo.png pixdrip.py
```

The built executable will be in `dist/PixDrip.exe`.

## Logo customization

Drop your logo at `assets/logo.png` and the app will render it in the header automatically.

If that file is missing (or unreadable), PixDrip shows a `LOGO PLACEHOLDER` fallback block.
