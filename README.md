# PixDrip

PixDrip is a clean, modern Python desktop app for image format conversion:

- PNG <-> JPEG
- JPEG <-> WEBP
- PNG/JPEG/WEBP/BMP/TIFF/GIF/ICO conversions

## Features

- Modern dark UI using Tkinter + ttk styling.
- Batch conversion with file list preview.
- Output folder selector.
- Adjustable quality for JPEG/WEBP.
- Logo panel in header for branding with placeholder fallback.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python PixDrip.py
```

## Build as an EXE (Windows)

### Option 1: one command
Run:

```bat
build_exe.bat
```

### Option 2: manual PyInstaller

```bash
pip install pyinstaller pillow
pyinstaller --noconfirm --onefile --windowed --name PixDrip --icon assets/Ylogo.png --add-data "assets;assets" PixDrip.py
```

The built executable will be in `dist/PixDrip.exe`.

## GitHub push checklist

Before pushing, keep the repository source-only:

- Do not commit generated output directories (`build/`, `dist/`) or Python cache files.
- Use `.gitignore` to exclude local/temporary files (already included in this repo).
- Publish `dist/PixDrip.exe` through a GitHub Release if you want to distribute binaries.

## Logo customization

Drop your logo at `assets/logo.png` (or keep `assets/Ylogo.png`) and the app will render it in the header automatically.

If neither file is available (or unreadable), PixDrip shows a `LOGO PLACEHOLDER` fallback block.
