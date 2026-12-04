# PixDrip

PixDrip is a clean, local-first desktop converter for images and documents. It runs
entirely on your computer — files are never uploaded to a server.

![PixDrip](assets/Ylogo.png)

## Features

### Images

- PNG, JPEG, WEBP, BMP, TIFF, GIF and ICO output.
- Batch conversion with a live file list and thumbnail/PDF preview.
- Adjustable JPEG/WebP quality, metadata stripping and transparency backgrounds.
- Optional max-dimension resizing.
- Combine images into a single PDF.
- Add whole folders (including subfolders) and reorder files before converting.
- Auto-rename, overwrite or skip conflicting output files.

### Documents

- **PDF → Word (.docx)** — text, headings and detected tables; scanned pages are
  embedded as page images so the result still looks right.
- **PDF → Excel (.xlsx)** — table extraction with one worksheet per table, or text
  fallback for pages without tables.
- **PDF → PowerPoint (.pptx)** — one slide per PDF page, with the page text in
  speaker notes.
- **PDF → Images** — PNG, JPEG, WEBP or TIFF at 72–600 DPI.
- **PDF → Text (.txt)** — selectable text extraction.
- **Merge PDFs** — combine files in the order shown.
- **Split PDF** — one file per page, equal chunks of N pages, or custom page
  ranges where each range becomes its own PDF.
- **Extract PDF pages** — keep a page range in one new PDF.
- **Rotate PDF** — 90°, 180° or 270° for all or selected pages.
- **Compress PDF** — lossless structure optimisation or strong page rasterisation.
- **Protect PDF** — AES-256 password encryption.
- **Unlock PDF** — remove password protection from PDFs you own.
- **Images → PDF** — original, A4 or Letter pages with optional margins.
- **Office → PDF** — Word, Excel and PowerPoint via LibreOffice when installed.

### UI/UX

- Refined warm-charcoal interface with an amber accent, serif headings, rounded
  cards and a responsive layout.
- Custom accent sliders, dark dropdown menus, rounded checkboxes and a grouped
  document-tool menu.
- Live preview for images, PDFs and Office metadata.
- Progress bar, per-file status, cancellation and result summaries.
- Output folder shortcuts ("Use source folder", "Open folder", "Open when finished").
- Page ranges are remembered per tool, so a range from one tool never leaks into another.
- Settings persist between launches in `%APPDATA%\PixDrip\settings.json`.
- Keyboard shortcuts: `Ctrl+O` add files, `Ctrl+Shift+O` add folder,
  `Ctrl+Enter` convert, `Ctrl+L` clear, `Delete` remove, `Esc` cancel.

## Supported conversions

| Input | Output |
| --- | --- |
| PNG / JPEG / WEBP / BMP / TIFF / GIF | PNG, JPEG, WEBP, BMP, TIFF, GIF, ICO, PDF |
| PDF | DOCX, XLSX, PPTX, PNG, JPEG, WEBP, TIFF, TXT |
| Multiple PDFs | Merged PDF, one PDF per page, extracted page range, rotated PDF, compressed PDF, protected/unlocked PDF |
| Images | One multi-page PDF |
| DOCX / XLSX / PPTX / ODT / ODS / ODP / RTF / TXT / CSV / HTML | PDF (requires LibreOffice) |

## Run locally

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
python PixDrip.py
```

Requires Python 3.10+ (tested on Windows with Python 3.14).

## Build the Windows EXE

### One command

```bat
build_exe.bat
```

### Manual PyInstaller

```bash
pip install pyinstaller
pyinstaller --noconfirm --clean PixDrip.spec
```

The executable is written to `dist/PixDrip.exe` (one-file, windowed).

## Notes and limitations

- **Scanned PDFs are not OCR'd.** PDF → Word/Excel/PPT uses the text layer. Scanned
  pages are embedded as images in Word and as slide images + notes in PowerPoint.
  For searchable text, run OCR first with another tool.
- **Office → PDF requires LibreOffice.** PixDrip detects `soffice` in `PATH` and the
  usual install locations. Get it free at <https://www.libreoffice.org/download/>.
- **PDF → Word preserves headings, text and tables, not pixel-perfect layout.**
  The goal is an editable document, not a visual clone.
- **PDF → Excel works best on ruled, born-digital tables.** Text-only pages become a
  single column so nothing is silently dropped.
- **Strong PDF compression rasterises pages.** Text becomes an image and is no longer
  selectable; use lossless mode when that matters.
- **PDF → PowerPoint is visual.** Pages become slide images; speaker notes keep the
  text searchable.

## Project structure

```text
PixDrip.py              Entry point
pixdrip/
  app.py                Tkinter UI
  converters.py         Image/PDF/Office conversion engine
  settings.py           JSON settings store
assets/                 Logo and icon assets
PixDrip.spec            PyInstaller configuration
build_exe.bat           One-command Windows build
```

## Privacy

PixDrip performs conversions locally with open-source Python libraries. It does not
send your files anywhere. The only network action is opening the LibreOffice or
GitHub page in your browser when you click those links.

## Acknowledgements

Pillow, pypdf, pdfplumber, pypdfium2, cryptography, python-docx, openpyxl,
python-pptx and LibreOffice (optional).
