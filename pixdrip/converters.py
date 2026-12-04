"""Conversion engine for PixDrip.

The image pipeline is built on Pillow. Document tools use permissively
licensed libraries only:

* pypdfium2  - render PDF pages to images
* pdfplumber - extract text and tables from born-digital PDFs
* pypdf      - merge, split, rotate, compress, protect and unlock PDFs
* python-docx / openpyxl / python-pptx - write Office documents
"""

from __future__ import annotations

import math
import re
import shutil
import statistics
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable, Sequence

import pdfplumber
import pypdfium2 as pdfium
from PIL import Image, ImageColor, ImageOps, UnidentifiedImageError
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.util import Inches as PptxInches
from pypdf import PdfReader, PdfWriter

IMAGE_EXTENSIONS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".bmp",
    ".tif",
    ".tiff",
    ".gif",
    ".ico",
}
PDF_EXTENSIONS = {".pdf"}
OFFICE_EXTENSIONS = {
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".odt",
    ".ods",
    ".odp",
    ".rtf",
    ".txt",
    ".csv",
    ".html",
    ".htm",
}
DOCUMENT_EXTENSIONS = PDF_EXTENSIONS | OFFICE_EXTENSIONS | IMAGE_EXTENSIONS

IMAGE_FORMATS = ["JPEG", "PNG", "WEBP", "BMP", "TIFF", "GIF", "ICO", "PDF"]
FORMAT_EXTENSIONS = {
    "JPEG": ".jpg",
    "PNG": ".png",
    "WEBP": ".webp",
    "BMP": ".bmp",
    "TIFF": ".tiff",
    "GIF": ".gif",
    "ICO": ".ico",
    "PDF": ".pdf",
}
OVERWRITE_POLICIES = {
    "Auto-rename": "rename",
    "Overwrite": "overwrite",
    "Skip existing": "skip",
}
PDF_IMAGE_FORMATS = ["PNG", "JPEG", "WEBP", "TIFF"]
PAGE_SIZES = ["Original", "A4", "Letter"]
COMPRESSION_MODES = ["Lossless", "Strong (smaller, raster)"]
ROTATION_ANGLES = ["90", "180", "270"]


class ConversionError(Exception):
    """A user-facing conversion error."""


class ConversionCancelled(Exception):
    """Raised internally when the user cancels a running job."""


@dataclass
class ProgressEvent:
    done: int
    total: int
    message: str = ""
    current: Path | None = None
    status: str = ""
    detail: str = ""


@dataclass
class JobResult:
    outputs: list[Path] = field(default_factory=list)
    failures: list[tuple[Path, str]] = field(default_factory=list)
    messages: list[str] = field(default_factory=list)
    output_dir: Path | None = None
    cancelled: bool = False


ProgressCallback = Callable[[ProgressEvent], None]
CancelCallback = Callable[[], bool]


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------


def _check_cancel(cancelled: CancelCallback | None) -> None:
    if cancelled is not None and cancelled():
        raise ConversionCancelled()


def _emit(
    progress: ProgressCallback | None,
    done: int,
    total: int,
    message: str = "",
    *,
    current: Path | None = None,
    status: str = "",
    detail: str = "",
) -> None:
    if progress is not None:
        progress(
            ProgressEvent(
                done=done,
                total=max(1, total),
                message=message,
                current=current,
                status=status,
                detail=detail,
            )
        )


def _unique_path(
    path: Path,
    policy: str = "rename",
    reserved: set[Path] | None = None,
) -> Path | None:
    """Return a writable destination path, or None when the file should be skipped."""
    reserved = reserved if reserved is not None else set()
    path = path.resolve() if path.is_absolute() else path

    if path in reserved:
        # Two inputs produced the same name in this batch. Never silently
        # overwrite an output from the same run.
        policy = "rename"
    elif policy == "skip" and path.exists():
        return None
    elif policy == "overwrite":
        reserved.add(path)
        return path
    elif not path.exists():
        reserved.add(path)
        return path

    stem, suffix = path.stem, path.suffix
    counter = 2
    while True:
        candidate = path.with_name(f"{stem}_{counter}{suffix}")
        if candidate not in reserved and not candidate.exists():
            reserved.add(candidate)
            return candidate
        counter += 1


def _open_pdf_reader(path: Path) -> PdfReader:
    try:
        reader = PdfReader(str(path))
    except Exception as exc:  # pypdf raises a variety of parser errors.
        raise ConversionError(f"Could not open PDF: {exc}") from exc

    if reader.is_encrypted:
        try:
            unlocked = reader.decrypt("")
        except Exception as exc:
            raise ConversionError(
                "This PDF is password-protected. Use the Unlock PDF tool first."
            ) from exc
        if not unlocked:
            raise ConversionError(
                "This PDF is password-protected. Use the Unlock PDF tool first."
            )
    return reader


def _open_pdfium(path: Path) -> pdfium.PdfDocument:
    try:
        return pdfium.PdfDocument(str(path))
    except Exception as exc:
        raise ConversionError(f"Could not open PDF: {exc}") from exc


def _render_pdf_page(document: pdfium.PdfDocument, index: int, dpi: int) -> Image.Image:
    page = document[index]
    try:
        bitmap = page.render(scale=max(0.1, dpi / 72.0))
        try:
            return bitmap.to_pil()
        finally:
            bitmap.close()
    finally:
        page.close()


def parse_page_range(expression: str, page_count: int) -> list[int]:
    """Parse a friendly 1-based page range such as ``1-3, 5, 8-``."""
    expression = (expression or "").strip()
    if not expression or expression.lower() in {"all", "*"}:
        return list(range(page_count))

    pages: set[int] = set()
    for part in expression.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_text, end_text = part.split("-", 1)
            try:
                start = int(start_text) if start_text.strip() else 1
                end = int(end_text) if end_text.strip() else page_count
            except ValueError as exc:
                raise ConversionError(f"Invalid page range: {part!r}") from exc
            if start > end:
                start, end = end, start
            pages.update(range(start, end + 1))
        else:
            try:
                pages.add(int(part))
            except ValueError as exc:
                raise ConversionError(f"Invalid page number: {part!r}") from exc

    if not pages:
        raise ConversionError("No pages selected.")
    invalid = sorted(page for page in pages if page < 1 or page > page_count)
    if invalid:
        raise ConversionError(
            f"Page {invalid[0]} is outside this PDF (1-{page_count})."
        )
    return sorted(page - 1 for page in pages)


def _selected_pages(expression: str, page_count: int) -> list[int]:
    return parse_page_range(expression, page_count)


def _human_error(exc: BaseException) -> str:
    text = str(exc).strip()
    return text or exc.__class__.__name__


def _parse_color(value: str, fallback: str = "#ffffff") -> tuple[int, int, int]:
    try:
        return ImageColor.getrgb(value or fallback)[:3]
    except (ValueError, AttributeError):
        return ImageColor.getrgb(fallback)[:3]


def _flatten(image: Image.Image, background: str = "#ffffff") -> Image.Image:
    rgba = image.convert("RGBA")
    try:
        canvas = Image.new("RGB", rgba.size, _parse_color(background))
        canvas.paste(rgba, mask=rgba.getchannel("A"))
        return canvas
    finally:
        rgba.close()


def _resize_to_fit(image: Image.Image, max_dimension: int) -> Image.Image:
    if max_dimension <= 0:
        return image
    if max(image.size) <= max_dimension:
        return image
    resized = image.copy()
    resized.thumbnail((max_dimension, max_dimension), Image.Resampling.LANCZOS)
    return resized


def _square_icon(image: Image.Image) -> Image.Image:
    image = image.convert("RGBA")
    side = max(image.size)
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(image, ((side - image.width) // 2, (side - image.height) // 2))
    return canvas


def _save_image(
    image: Image.Image,
    destination: Path,
    target: str,
    quality: int,
    strip_metadata: bool,
) -> None:
    kwargs: dict[str, object] = {}
    if target == "JPEG":
        kwargs.update(quality=quality, optimize=True, progressive=True)
        if strip_metadata:
            kwargs["exif"] = b""
    elif target == "WEBP":
        kwargs.update(quality=quality, method=6)
        if strip_metadata:
            kwargs["exif"] = b""
    elif target == "PNG":
        kwargs.update(optimize=True, compress_level=9)
        if strip_metadata:
            kwargs["pnginfo"] = None
    elif target == "TIFF":
        kwargs.update(compression="tiff_lzw")
    elif target == "GIF":
        kwargs.update(optimize=True)
    elif target == "ICO":
        side = max(image.size)
        sizes = [(s, s) for s in (16, 32, 48, 64, 128, 256) if s <= side]
        kwargs.update(sizes=sizes or [(side, side)])

    image.save(destination, target, **kwargs)


# ---------------------------------------------------------------------------
# Image tools
# ---------------------------------------------------------------------------


def convert_images(
    files: Sequence[Path],
    output_dir: Path,
    target: str,
    *,
    quality: int = 92,
    keep_name: bool = True,
    max_dimension: int = 0,
    background: str = "#ffffff",
    strip_metadata: bool = False,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    target = target.upper()
    if target == "PDF":
        return images_to_pdf(
            files,
            output_dir,
            page_size="Original",
            margin=0,
            quality=quality,
            max_dimension=max_dimension,
            background=background,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if target not in FORMAT_EXTENSIONS:
        raise ConversionError(f"Unsupported image format: {target}")

    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    reserved: set[Path] = set()

    _emit(progress, 0, total, "Preparing image conversion...")
    for index, source in enumerate(files, start=1):
        _check_cancel(cancelled)
        source = Path(source)
        _emit(
            progress,
            index - 1,
            total,
            f"Converting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            with Image.open(source) as opened:
                try:
                    opened.seek(0)
                except EOFError:
                    pass
                transposed = ImageOps.exif_transpose(opened)
                if transposed is None:
                    image = opened.copy()
                else:
                    image = transposed.copy()
                    if transposed is not opened:
                        transposed.close()

            try:
                image = _resize_to_fit(image, max_dimension)

                if target in {"JPEG", "BMP"}:
                    image = _flatten(image, background)
                elif target == "ICO":
                    image = _square_icon(image)
                elif target == "GIF":
                    image = image.convert(
                        "P", palette=Image.Palette.ADAPTIVE
                    )
                elif target in {"WEBP", "PNG", "TIFF"} and image.mode == "P":
                    image = image.convert("RGBA")

                suffix = FORMAT_EXTENSIONS[target]
                stem = source.stem if keep_name else f"{source.stem}_{target.lower()}"
                destination = _unique_path(
                    output_dir / f"{stem}{suffix}", overwrite, reserved
                )
                if destination is None:
                    _emit(
                        progress,
                        index,
                        total,
                        f"Skipped {source.name} (destination exists).",
                        current=source,
                        status="skipped",
                        detail="Destination already exists.",
                    )
                    continue

                _save_image(image, destination, target, quality, strip_metadata)
                result.outputs.append(destination)
                _emit(
                    progress,
                    index,
                    total,
                    f"Converted {source.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                image.close()
        except (
            OSError,
            UnidentifiedImageError,
            ValueError,
            MemoryError,
            Image.DecompressionBombError,
        ) as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )
        except Exception as exc:  # Pillow format plugins can raise custom errors.
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, total, total, "Image conversion complete.")
    return result


def images_to_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_size: str = "Original",
    margin: int = 0,
    quality: int = 92,
    max_dimension: int = 0,
    background: str = "#ffffff",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    if not total:
        return result

    prepared: list[Image.Image] = []
    _emit(progress, 0, total, "Preparing images for PDF...")
    try:
        for index, source in enumerate(files, start=1):
            _check_cancel(cancelled)
            source = Path(source)
            _emit(
                progress,
                index - 1,
                total,
                f"Adding {source.name}...",
                current=source,
                status="converting",
            )
            try:
                with Image.open(source) as opened:
                    try:
                        opened.seek(0)
                    except EOFError:
                        pass
                    transposed = ImageOps.exif_transpose(opened)
                    if transposed is None:
                        image = opened.copy()
                    else:
                        image = transposed.copy()
                        if transposed is not opened:
                            transposed.close()
                try:
                    image = _resize_to_fit(image, max_dimension)
                    prepared_image = _prepare_pdf_page(
                        image, page_size, margin, background
                    )
                    if prepared_image is not image:
                        image.close()
                    prepared.append(prepared_image)
                    _emit(
                        progress,
                        index,
                        total,
                        f"Added {source.name}.",
                        current=source,
                        status="done",
                    )
                except Exception:
                    image.close()
                    raise
            except Exception as exc:
                message = _human_error(exc)
                result.failures.append((source, message))
                _emit(
                    progress,
                    index,
                    total,
                    f"Failed: {source.name}",
                    current=source,
                    status="failed",
                    detail=message,
                )

        if not prepared:
            return result

        first_stem = Path(files[0]).stem
        output_name = (
            f"{first_stem}.pdf"
            if len(files) == 1
            else f"{first_stem}_images.pdf"
        )
        destination = _unique_path(output_dir / output_name, overwrite, set())
        if destination is None:
            result.messages.append("Output PDF already exists; nothing was written.")
            return result

        resolution = 150.0 if page_size != "Original" else 96.0
        prepared[0].save(
            destination,
            "PDF",
            save_all=True,
            append_images=prepared[1:],
            resolution=resolution,
            quality=max(30, min(100, quality)),
        )
        result.outputs.append(destination)
        _emit(progress, total, total, "PDF created.")
    finally:
        for image in prepared:
            image.close()
    return result


def _prepare_pdf_page(
    image: Image.Image,
    page_size: str,
    margin: int,
    background: str = "#ffffff",
) -> Image.Image:
    rgb = _flatten(image, background)
    margin = max(0, int(margin))
    if page_size == "Original":
        if margin:
            canvas = Image.new(
                "RGB",
                (rgb.width + margin * 2, rgb.height + margin * 2),
                background,
            )
            canvas.paste(rgb, (margin, margin))
            rgb.close()
            return canvas
        return rgb

    sizes = {"A4": (1240, 1754), "Letter": (1275, 1650)}
    width, height = sizes.get(page_size, sizes["A4"])
    inner_width = max(1, width - margin * 2)
    inner_height = max(1, height - margin * 2)
    rgb.thumbnail((inner_width, inner_height), Image.Resampling.LANCZOS)
    canvas = Image.new("RGB", (width, height), background)
    canvas.paste(
        rgb,
        ((width - rgb.width) // 2, (height - rgb.height) // 2),
    )
    rgb.close()
    return canvas


# ---------------------------------------------------------------------------
# PDF preview helpers (also used by the UI)
# ---------------------------------------------------------------------------


def render_pdf_preview(
    path: Path,
    max_size: tuple[int, int] = (280, 180),
    page_index: int = 0,
) -> tuple[Image.Image, int, tuple[float, float]]:
    document = _open_pdfium(Path(path))
    try:
        if len(document) == 0:
            raise ConversionError("This PDF has no pages.")
        index = max(0, min(page_index, len(document) - 1))
        page = document[index]
        try:
            page_width, page_height = page.get_size()
        finally:
            page.close()
        image = _render_pdf_page(document, index, 144)
        image.thumbnail(max_size, Image.Resampling.LANCZOS)
        return image, len(document), (page_width, page_height)
    finally:
        document.close()


def pdf_page_count(path: Path) -> int:
    reader = _open_pdf_reader(Path(path))
    return len(reader.pages)


# ---------------------------------------------------------------------------
# PDF -> Office / text / images
# ---------------------------------------------------------------------------


def _clean_table_rows(rows: Sequence[Sequence[object]] | None) -> list[list[str]]:
    cleaned: list[list[str]] = []
    for row in rows or []:
        cleaned_row = ["" if cell is None else str(cell).strip() for cell in row]
        while cleaned_row and not cleaned_row[-1]:
            cleaned_row.pop()
        if cleaned_row:
            cleaned.append(cleaned_row)
    return cleaned


def _extract_tables(page: pdfplumber.page.Page) -> list[list[list[str]]]:
    tables: list[list[list[str]]] = []
    try:
        found = page.find_tables()
    except Exception:
        return tables
    for table in found:
        try:
            rows = table.extract()
        except Exception:
            continue
        cleaned = _clean_table_rows(rows)
        if cleaned:
            tables.append(cleaned)
    return tables


def _inside_box(x: float, y: float, box: Sequence[float], pad: float = 1.5) -> bool:
    x0, top, x1, bottom = box
    return (x0 - pad) <= x <= (x1 + pad) and (top - pad) <= y <= (bottom + pad)


def _dominant_font(chars: Sequence[dict]) -> tuple[float, str, bool]:
    if not chars:
        return 0.0, "", False
    sizes = [float(char.get("size", 0) or 0) for char in chars]
    size = statistics.median(sizes) if sizes else 0.0
    names = [str(char.get("fontname", "") or "") for char in chars]
    name = max(set(names), key=names.count) if names else ""
    bold = any("bold" in item.lower() for item in names)
    return size, name, bold


def _add_docx_table(document: Document, rows: list[list[str]]) -> None:
    if not rows:
        return
    max_columns = max((len(row) for row in rows), default=0)
    if max_columns == 0:
        return
    table = document.add_table(rows=len(rows), cols=max_columns)
    try:
        table.style = "Table Grid"
    except KeyError:
        pass
    for row_index, row in enumerate(rows):
        for column_index in range(max_columns):
            value = row[column_index] if column_index < len(row) else ""
            cell = table.cell(row_index, column_index)
            cell.text = value
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(9)
                    if row_index == 0:
                        run.bold = True


def _add_docx_line(
    document: Document,
    text: str,
    size: float,
    font_name: str,
    bold: bool,
    body_size: float,
) -> None:
    text = text.strip()
    if not text:
        return
    heading_level = 0
    if body_size > 0 and size > body_size * 1.28 and len(text) < 140:
        heading_level = 1
    elif body_size > 0 and size > body_size * 1.1 and len(text) < 160:
        heading_level = 2

    if heading_level:
        document.add_heading(text, level=heading_level)
        return

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run(text)
    if bold:
        run.bold = True
    if font_name:
        run.font.name = re.sub(r"^[A-Z]{6}\+", "", font_name)
    if size:
        run.font.size = Pt(max(6.0, min(18.0, round(size, 1))))


def _page_layout(
    page: pdfplumber.page.Page,
) -> tuple[float, list[tuple[float, str, object]]]:
    try:
        lines = page.extract_text_lines()
    except Exception:
        lines = []

    elements: list[tuple[float, str, object]] = []
    boxes: list[tuple[float, float, float, float]] = []
    try:
        found_tables = page.find_tables()
    except Exception:
        found_tables = []
    for table in found_tables:
        try:
            bbox = tuple(float(value) for value in table.bbox)
            rows = _clean_table_rows(table.extract())
        except Exception:
            continue
        if not rows:
            continue
        boxes.append(bbox)
        elements.append((bbox[1], "table", rows))

    line_sizes: dict[float, int] = {}
    for line in lines:
        text = str(line.get("text", "") or "").strip()
        if not text:
            continue
        x0 = float(line.get("x0", 0) or 0)
        top = float(line.get("top", 0) or 0)
        x1 = float(line.get("x1", 0) or 0)
        bottom = float(line.get("bottom", top) or top)
        center_x = (x0 + x1) / 2
        center_y = (top + bottom) / 2
        if any(_inside_box(center_x, center_y, box) for box in boxes):
            continue
        chars = line.get("chars") or []
        size, font_name, bold = _dominant_font(chars)
        if size:
            bucket = round(size * 2) / 2
            line_sizes[bucket] = line_sizes.get(bucket, 0) + max(1, len(text))
        elements.append((top, "line", (text, size, font_name, bold)))

    elements.sort(key=lambda item: (item[0], 0 if item[1] == "table" else 1))
    body_size = max(line_sizes, key=line_sizes.get) if line_sizes else 11.0
    return body_size, elements


def pdf_to_docx(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(page_map[source])
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Preparing Word document...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        pages = page_map.get(source)
        if pages is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Converting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            with pdfplumber.open(source) as pdf:
                document = Document()
                section = document.sections[0]
                first_page = pdf.pages[0]
                section.page_width = Pt(float(first_page.width))
                section.page_height = Pt(float(first_page.height))
                section.left_margin = Inches(0.5)
                section.right_margin = Inches(0.5)
                section.top_margin = Inches(0.5)
                section.bottom_margin = Inches(0.5)
                document.core_properties.title = source.stem
                document.core_properties.comments = "Converted with PixDrip"

                with tempfile.TemporaryDirectory(prefix="pixdrip-docx-") as temp_dir:
                    for position, page_index in enumerate(pages):
                        _check_cancel(cancelled)
                        page = pdf.pages[page_index]
                        try:
                            text = page.extract_text() or ""
                        except Exception:
                            text = ""
                        if len(text.strip()) < 15 and page.images:
                            image = _render_pdf_page_from_path(
                                source, page_index, 150
                            )
                            image_path = Path(temp_dir) / f"page-{page_index}.png"
                            image.save(image_path, "PNG")
                            image.close()
                            width = (
                                section.page_width
                                - section.left_margin
                                - section.right_margin
                            )
                            document.add_picture(str(image_path), width=width)
                            document.paragraphs[-1].alignment = (
                                WD_ALIGN_PARAGRAPH.CENTER
                            )
                        else:
                            body_size, elements = _page_layout(page)
                            for _, kind, payload in elements:
                                if kind == "table":
                                    _add_docx_table(document, payload)  # type: ignore[arg-type]
                                else:
                                    text_value, size, font_name, bold = payload  # type: ignore[misc]
                                    _add_docx_line(
                                        document,
                                        text_value,
                                        size,
                                        font_name,
                                        bold,
                                        body_size,
                                    )
                        done += 1
                        _emit(
                            progress,
                            done,
                            total,
                            f"Page {page_index + 1}/{len(pdf.pages)} of {source.name}",
                            current=source,
                            status="converting",
                        )
                        if position < len(pages) - 1:
                            document.add_page_break()

                destination = _unique_path(
                    output_dir / f"{source.stem}.docx", overwrite, reserved
                )
                if destination is None:
                    _emit(
                        progress,
                        done,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                document.save(destination)
                result.outputs.append(destination)
                _emit(
                    progress,
                    done,
                    total,
                    f"Created {destination.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "PDF to Word complete.")
    return result


def _render_pdf_page_from_path(path: Path, index: int, dpi: int) -> Image.Image:
    document = _open_pdfium(path)
    try:
        return _render_pdf_page(document, index, dpi)
    finally:
        document.close()


def _safe_sheet_title(title: str, existing: set[str]) -> str:
    title = re.sub(r"[\[\]:*?/\\]", " ", title).strip() or "Sheet"
    title = title[:31]
    candidate = title
    counter = 2
    while candidate in existing:
        suffix = f" {counter}"
        candidate = f"{title[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate)
    return candidate


def _write_sheet_rows(
    worksheet,
    rows: list[list[str]],
    *,
    header: bool = True,
) -> None:
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            cell = worksheet.cell(
                row=row_index,
                column=column_index,
                value="" if value is None else str(value),
            )
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if header and row_index == 1:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")

    if not rows:
        return
    for column_index in range(1, max(len(row) for row in rows) + 1):
        width = max(
            (
                len(str(row[column_index - 1]))
                for row in rows
                if column_index - 1 < len(row)
            ),
            default=0,
        )
        worksheet.column_dimensions[get_column_letter(column_index)].width = min(
            max(10, width + 2), 60
        )
    if header:
        worksheet.freeze_panes = "A2"


def pdf_to_xlsx(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_range: str = "",
    one_sheet_per_table: bool = True,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(page_map[source])
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Preparing spreadsheet...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        pages = page_map.get(source)
        if pages is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Reading {source.name}...",
            current=source,
            status="converting",
        )
        try:
            workbook = Workbook()
            default_sheet = workbook.active
            workbook.remove(default_sheet)
            sheet_names: set[str] = set()
            wrote_any = False

            with pdfplumber.open(source) as pdf:
                for page_index in pages:
                    _check_cancel(cancelled)
                    page = pdf.pages[page_index]
                    tables = _extract_tables(page)
                    if tables:
                        if one_sheet_per_table:
                            for table_index, rows in enumerate(tables, start=1):
                                title = _safe_sheet_title(
                                    f"P{page_index + 1} T{table_index}",
                                    sheet_names,
                                )
                                worksheet = workbook.create_sheet(title)
                                _write_sheet_rows(worksheet, rows)
                                wrote_any = True
                        else:
                            title = _safe_sheet_title(
                                f"Page {page_index + 1}", sheet_names
                            )
                            worksheet = workbook.create_sheet(title)
                            row_offset = 0
                            for table_index, rows in enumerate(tables):
                                for row in rows:
                                    for column_index, value in enumerate(row, start=1):
                                        cell = worksheet.cell(
                                            row=row_offset + 1,
                                            column=column_index,
                                            value="" if value is None else str(value),
                                        )
                                        cell.alignment = Alignment(
                                            vertical="top", wrap_text=True
                                        )
                                        if table_index == 0 and row_offset == 0:
                                            cell.font = Font(
                                                bold=True, color="FFFFFF"
                                            )
                                            cell.fill = PatternFill(
                                                "solid", fgColor="1F4E78"
                                            )
                                    row_offset += 1
                                row_offset += 2
                            for column_index in range(
                                1, max((len(row) for row in tables[0]), default=1) + 1
                            ):
                                width = max(
                                    (
                                        len(str(row[column_index - 1]))
                                        for row in tables[0]
                                        if column_index - 1 < len(row)
                                    ),
                                    default=0,
                                )
                                worksheet.column_dimensions[
                                    get_column_letter(column_index)
                                ].width = min(max(10, width + 2), 60)
                            wrote_any = True
                    else:
                        try:
                            text = page.extract_text() or ""
                        except Exception:
                            text = ""
                        if text.strip():
                            title = _safe_sheet_title(
                                f"Page {page_index + 1}", sheet_names
                            )
                            worksheet = workbook.create_sheet(title)
                            rows = [[line] for line in text.splitlines() if line.strip()]
                            _write_sheet_rows(worksheet, rows, header=False)
                            wrote_any = True
                    done += 1
                    _emit(
                        progress,
                        done,
                        total,
                        f"Page {page_index + 1}/{len(pdf.pages)} of {source.name}",
                        current=source,
                        status="converting",
                    )

            if not wrote_any:
                worksheet = workbook.create_sheet("No data")
                worksheet["A1"] = "No extractable tables or text were found."
                result.messages.append(
                    f"{source.name}: no tables or text found (scanned PDF?)."
                )

            destination = _unique_path(
                output_dir / f"{source.stem}.xlsx", overwrite, reserved
            )
            if destination is None:
                _emit(
                    progress,
                    done,
                    total,
                    f"Skipped {source.name}.",
                    current=source,
                    status="skipped",
                )
                continue
            workbook.save(destination)
            result.outputs.append(destination)
            _emit(
                progress,
                done,
                total,
                f"Created {destination.name}.",
                current=source,
                status="done",
                detail=destination.name,
            )
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "PDF to Excel complete.")
    return result


def pdf_to_pptx(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_range: str = "",
    dpi: int = 150,
    add_notes: bool = True,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(page_map[source])
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Preparing presentation...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        pages = page_map.get(source)
        if pages is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Rendering {source.name}...",
            current=source,
            status="converting",
        )
        try:
            document = _open_pdfium(source)
            try:
                presentation = Presentation()
                first_page = document[0]
                try:
                    first_width, first_height = first_page.get_size()
                finally:
                    first_page.close()
                if first_width >= first_height:
                    slide_width = 13.333
                    slide_height = slide_width * (first_height / first_width)
                else:
                    slide_height = 7.5
                    slide_width = slide_height * (first_width / first_height)
                presentation.slide_width = PptxInches(slide_width)
                presentation.slide_height = PptxInches(slide_height)
                blank_layout = presentation.slide_layouts[6]

                with tempfile.TemporaryDirectory(prefix="pixdrip-pptx-") as temp_dir:
                    for page_index in pages:
                        _check_cancel(cancelled)
                        image = _render_pdf_page(document, page_index, dpi)
                        image_path = Path(temp_dir) / f"page-{page_index}.png"
                        image.save(image_path, "PNG")
                        slide = presentation.slides.add_slide(blank_layout)
                        margin = PptxInches(0.06)
                        max_width = presentation.slide_width - margin * 2
                        max_height = presentation.slide_height - margin * 2
                        scale = min(
                            max_width / image.width,
                            max_height / image.height,
                        )
                        width = int(image.width * scale)
                        height = int(image.height * scale)
                        left = int((presentation.slide_width - width) / 2)
                        top = int((presentation.slide_height - height) / 2)
                        slide.shapes.add_picture(
                            str(image_path),
                            left,
                            top,
                            width=width,
                            height=height,
                        )
                        if add_notes:
                            try:
                                notes_page = document[page_index]
                                try:
                                    textpage = notes_page.get_textpage()
                                    try:
                                        notes = textpage.get_text_range()
                                    finally:
                                        textpage.close()
                                finally:
                                    notes_page.close()
                                if notes.strip():
                                    notes = notes.replace("\r\n", "\n").replace("\r", "\n")
                                    slide.notes_slide.notes_text_frame.text = notes[:20000]
                            except Exception:
                                pass
                        image.close()
                        done += 1
                        _emit(
                            progress,
                            done,
                            total,
                            f"Page {page_index + 1}/{len(document)} of {source.name}",
                            current=source,
                            status="converting",
                        )

                destination = _unique_path(
                    output_dir / f"{source.stem}.pptx", overwrite, reserved
                )
                if destination is None:
                    _emit(
                        progress,
                        done,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                presentation.save(destination)
                result.outputs.append(destination)
                _emit(
                    progress,
                    done,
                    total,
                    f"Created {destination.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                document.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "PDF to PowerPoint complete.")
    return result


def pdf_to_images(
    files: Sequence[Path],
    output_dir: Path,
    *,
    image_format: str = "PNG",
    dpi: int = 150,
    quality: int = 90,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    image_format = image_format.upper()
    if image_format not in PDF_IMAGE_FORMATS:
        raise ConversionError(f"Unsupported image format: {image_format}")
    suffix = FORMAT_EXTENSIONS[image_format]
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(page_map[source])
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Preparing PDF pages...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        pages = page_map.get(source)
        if pages is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Rendering {source.name}...",
            current=source,
            status="converting",
        )
        try:
            document = _open_pdfium(source)
            try:
                created = 0
                for page_index in pages:
                    _check_cancel(cancelled)
                    image = _render_pdf_page(document, page_index, dpi)
                    try:
                        if image_format == "JPEG" and image.mode != "RGB":
                            converted = image.convert("RGB")
                            image.close()
                            image = converted
                        destination = _unique_path(
                            output_dir
                            / f"{source.stem}_page_{page_index + 1:03d}{suffix}",
                            overwrite,
                            reserved,
                        )
                        if destination is None:
                            done += 1
                            _emit(
                                progress,
                                done,
                                total,
                                f"Skipped page {page_index + 1}.",
                                current=source,
                                status="converting",
                            )
                            continue
                        kwargs = {}
                        if image_format in {"JPEG", "WEBP"}:
                            kwargs["quality"] = max(30, min(100, quality))
                        if image_format == "PNG":
                            kwargs["optimize"] = True
                        image.save(destination, image_format, **kwargs)
                        result.outputs.append(destination)
                        created += 1
                    finally:
                        image.close()
                    done += 1
                    _emit(
                        progress,
                        done,
                        total,
                        f"Page {page_index + 1}/{len(document)} of {source.name}",
                        current=source,
                        status="converting",
                    )
                _emit(
                    progress,
                    done,
                    total,
                    f"Rendered {created} page(s) from {source.name}.",
                    current=source,
                    status="done",
                    detail=f"{created} image(s)",
                )
            finally:
                document.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "PDF to images complete.")
    return result


def pdf_to_txt(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(page_map[source])
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Extracting text...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        pages = page_map.get(source)
        if pages is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Reading {source.name}...",
            current=source,
            status="converting",
        )
        try:
            chunks: list[str] = []
            with pdfplumber.open(source) as pdf:
                for page_index in pages:
                    _check_cancel(cancelled)
                    page = pdf.pages[page_index]
                    try:
                        text = page.extract_text() or ""
                    except Exception:
                        text = ""
                    chunks.append(text)
                    done += 1
                    _emit(
                        progress,
                        done,
                        total,
                        f"Page {page_index + 1}/{len(pdf.pages)} of {source.name}",
                        current=source,
                        status="converting",
                    )
            content = "\f".join(chunks)
            if not content.strip():
                result.messages.append(
                    f"{source.name}: no extractable text (scanned PDF?)."
                )
            destination = _unique_path(
                output_dir / f"{source.stem}.txt", overwrite, reserved
            )
            if destination is None:
                _emit(
                    progress,
                    done,
                    total,
                    f"Skipped {source.name}.",
                    current=source,
                    status="skipped",
                )
                continue
            destination.write_text(content, encoding="utf-8")
            result.outputs.append(destination)
            _emit(
                progress,
                done,
                total,
                f"Created {destination.name}.",
                current=source,
                status="done",
                detail=destination.name,
            )
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "Text extraction complete.")
    return result


# ---------------------------------------------------------------------------
# PDF utilities
# ---------------------------------------------------------------------------


def merge_pdfs(
    files: Sequence[Path],
    output_dir: Path,
    *,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    if not total:
        return result

    writer = PdfWriter()
    _emit(progress, 0, total, "Merging PDFs...")
    try:
        for index, source in enumerate(files, start=1):
            _check_cancel(cancelled)
            source = Path(source)
            _emit(
                progress,
                index - 1,
                total,
                f"Adding {source.name}...",
                current=source,
                status="converting",
            )
            try:
                reader = _open_pdf_reader(source)
                for page in reader.pages:
                    writer.add_page(page)
                _emit(
                    progress,
                    index,
                    total,
                    f"Added {source.name}.",
                    current=source,
                    status="done",
                )
            except ConversionCancelled:
                raise
            except Exception as exc:
                message = _human_error(exc)
                result.failures.append((source, message))
                _emit(
                    progress,
                    index,
                    total,
                    f"Failed: {source.name}",
                    current=source,
                    status="failed",
                    detail=message,
                )

        if len(writer.pages) == 0:
            raise ConversionError("No pages could be read from the selected PDFs.")

        destination = _unique_path(
            output_dir / f"{Path(files[0]).stem}_merged.pdf", overwrite, set()
        )
        if destination is None:
            result.messages.append("Merged PDF already exists; nothing was written.")
            return result
        writer.add_metadata(
            {"/Title": destination.stem, "/Creator": "PixDrip"}
        )
        with destination.open("wb") as handle:
            writer.write(handle)
        result.outputs.append(destination)
        _emit(progress, total, total, "PDFs merged.")
    finally:
        writer.close()
    return result


def _split_groups(expression: str, page_count: int) -> list[list[int]]:
    """Parse ``1-3, 4-6, 8-`` into one page-index group per comma part."""
    expression = (expression or "").strip()
    if not expression or expression.lower() in {"all", "*"}:
        return [list(range(page_count))]

    groups: list[list[int]] = []
    for part in expression.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_text, end_text = part.split("-", 1)
            try:
                start = int(start_text) if start_text.strip() else 1
                end = int(end_text) if end_text.strip() else page_count
            except ValueError as exc:
                raise ConversionError(f"Invalid page range: {part!r}") from exc
            if start > end:
                start, end = end, start
            indices = list(range(start - 1, end))
        else:
            try:
                indices = [int(part) - 1]
            except ValueError as exc:
                raise ConversionError(f"Invalid page number: {part!r}") from exc
        if not indices:
            continue
        low, high = min(indices), max(indices)
        if low < 0 or high >= page_count:
            page = low + 1 if low < 0 else high + 1
            raise ConversionError(
                f"Page {page} is outside this PDF (1-{page_count})."
            )
        groups.append(indices)
    if not groups:
        raise ConversionError("No pages selected.")
    return groups


def split_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    mode: str = "page",
    pages_per_file: int = 1,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    plan: dict[Path, list[list[int]]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_count = len(reader.pages)
            if mode == "every_n":
                step = max(1, int(pages_per_file or 1))
                groups = [
                    list(range(index, min(index + step, page_count)))
                    for index in range(0, page_count, step)
                ]
                groups = [group for group in groups if group]
            elif mode == "ranges":
                if not (page_range or "").strip():
                    raise ConversionError(
                        "Enter page ranges, for example 1-3, 4-6."
                    )
                groups = _split_groups(page_range, page_count)
            else:
                groups = [[index] for index in range(page_count)]
            plan[source] = groups
            total += len(groups)
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Splitting PDFs...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        groups = plan.get(source)
        if groups is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Splitting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            reader = _open_pdf_reader(source)
            created = 0
            for group in groups:
                _check_cancel(cancelled)
                writer = PdfWriter()
                try:
                    for page_index in group:
                        writer.add_page(reader.pages[page_index])
                    first = group[0] + 1
                    last = group[-1] + 1
                    if first == last:
                        filename = f"{source.stem}_page_{first:03d}.pdf"
                    else:
                        filename = (
                            f"{source.stem}_pages_{first:03d}-{last:03d}.pdf"
                        )
                    destination = _unique_path(
                        output_dir / filename,
                        overwrite,
                        reserved,
                    )
                    if destination is not None:
                        with destination.open("wb") as handle:
                            writer.write(handle)
                        result.outputs.append(destination)
                        created += 1
                finally:
                    writer.close()
                done += 1
                _emit(
                    progress,
                    done,
                    total,
                    f"Saved {len(group)} page(s) from {source.name}.",
                    current=source,
                    status="converting",
                )
            _emit(
                progress,
                done,
                total,
                f"Created {created} PDF(s) from {source.name}.",
                current=source,
                status="done",
                detail=f"{created} file(s)",
            )
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "Split complete.")
    return result


def extract_pdf_pages(
    files: Sequence[Path],
    output_dir: Path,
    *,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    _emit(progress, 0, total, "Extracting pages...")
    reserved: set[Path] = set()
    for index, source in enumerate(files, start=1):
        _check_cancel(cancelled)
        source = Path(source)
        _emit(
            progress,
            index - 1,
            total,
            f"Extracting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            reader = _open_pdf_reader(source)
            pages = _selected_pages(page_range, len(reader.pages))
            writer = PdfWriter()
            try:
                for page_index in pages:
                    writer.add_page(reader.pages[page_index])
                destination = _unique_path(
                    output_dir / f"{source.stem}_extracted.pdf",
                    overwrite,
                    reserved,
                )
                if destination is None:
                    _emit(
                        progress,
                        index,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                with destination.open("wb") as handle:
                    writer.write(handle)
                result.outputs.append(destination)
                _emit(
                    progress,
                    index,
                    total,
                    f"Created {destination.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                writer.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, total, total, "Page extraction complete.")
    return result


def rotate_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    angle: int = 90,
    page_range: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    angle = int(angle)
    if angle % 90 != 0:
        raise ConversionError("Rotation must be 90, 180 or 270 degrees.")
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = 0
    page_map: dict[Path, list[int]] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = _selected_pages(page_range, len(reader.pages))
            total += len(reader.pages)
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Rotating PDFs...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        selected = page_map.get(source)
        if selected is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Rotating {source.name}...",
            current=source,
            status="converting",
        )
        try:
            reader = _open_pdf_reader(source)
            writer = PdfWriter()
            selected_set = set(selected)
            try:
                for page_index, page in enumerate(reader.pages):
                    if page_index in selected_set:
                        page.rotate(angle)
                    writer.add_page(page)
                    done += 1
                    _emit(
                        progress,
                        done,
                        total,
                        f"Page {page_index + 1}/{len(reader.pages)} of {source.name}",
                        current=source,
                        status="converting",
                    )
                destination = _unique_path(
                    output_dir / f"{source.stem}_rotated.pdf",
                    overwrite,
                    reserved,
                )
                if destination is None:
                    _emit(
                        progress,
                        done,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                with destination.open("wb") as handle:
                    writer.write(handle)
                result.outputs.append(destination)
                _emit(
                    progress,
                    done,
                    total,
                    f"Created {destination.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                writer.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "Rotation complete.")
    return result


def compress_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    mode: str = "Lossless",
    dpi: int = 120,
    quality: int = 65,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    strong = mode.lower().startswith("strong")
    total = 0
    page_map: dict[Path, int] = {}
    for source in files:
        source = Path(source)
        try:
            reader = _open_pdf_reader(source)
            page_map[source] = len(reader.pages)
            total += len(reader.pages)
        except Exception as exc:
            result.failures.append((source, _human_error(exc)))

    _emit(progress, 0, total, "Compressing PDFs...")
    done = 0
    reserved: set[Path] = set()
    for source in files:
        source = Path(source)
        page_count = page_map.get(source)
        if page_count is None:
            continue
        _check_cancel(cancelled)
        _emit(
            progress,
            done,
            total,
            f"Compressing {source.name}...",
            current=source,
            status="converting",
        )
        try:
            destination = _unique_path(
                output_dir / f"{source.stem}_compressed.pdf",
                overwrite,
                reserved,
            )
            if destination is None:
                _emit(
                    progress,
                    done,
                    total,
                    f"Skipped {source.name}.",
                    current=source,
                    status="skipped",
                )
                continue

            if strong:
                document = _open_pdfium(source)
                images: list[Image.Image] = []
                try:
                    for page_index in range(page_count):
                        _check_cancel(cancelled)
                        image = _render_pdf_page(document, page_index, dpi)
                        images.append(image.convert("RGB"))
                        image.close()
                        done += 1
                        _emit(
                            progress,
                            done,
                            total,
                            f"Page {page_index + 1}/{page_count} of {source.name}",
                            current=source,
                            status="converting",
                        )
                finally:
                    document.close()
                try:
                    if not images:
                        raise ConversionError("This PDF has no pages.")
                    images[0].save(
                        destination,
                        "PDF",
                        save_all=True,
                        append_images=images[1:],
                        resolution=float(dpi),
                        quality=max(30, min(95, quality)),
                    )
                finally:
                    for image in images:
                        image.close()
            else:
                reader = _open_pdf_reader(source)
                if len(reader.pages) == 0:
                    raise ConversionError("This PDF has no pages.")
                writer = PdfWriter()
                try:
                    for page_index, page in enumerate(reader.pages):
                        _check_cancel(cancelled)
                        try:
                            page.compress_content_streams()
                        except Exception:
                            pass
                        writer.add_page(page)
                        done += 1
                        _emit(
                            progress,
                            done,
                            total,
                            f"Page {page_index + 1}/{page_count} of {source.name}",
                            current=source,
                            status="converting",
                        )
                    writer.compress_identical_objects()
                    with destination.open("wb") as handle:
                        writer.write(handle)
                finally:
                    writer.close()

            result.outputs.append(destination)
            original_size = source.stat().st_size
            new_size = destination.stat().st_size
            if new_size < original_size:
                saved = 100 * (1 - new_size / original_size)
                detail = f"{saved:.0f}% smaller"
            else:
                detail = "already optimized"
            _emit(
                progress,
                done,
                total,
                f"Compressed {source.name}.",
                current=source,
                status="done",
                detail=detail,
            )
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                done,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, done, total, "Compression complete.")
    return result


def protect_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    password: str,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    if not password:
        raise ConversionError("Enter a password to protect the PDF.")
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    _emit(progress, 0, total, "Protecting PDFs...")
    reserved: set[Path] = set()
    for index, source in enumerate(files, start=1):
        _check_cancel(cancelled)
        source = Path(source)
        _emit(
            progress,
            index - 1,
            total,
            f"Protecting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            reader = _open_pdf_reader(source)
            writer = PdfWriter()
            try:
                for page in reader.pages:
                    writer.add_page(page)
                writer.encrypt(password, algorithm="AES-256")
                destination = _unique_path(
                    output_dir / f"{source.stem}_protected.pdf",
                    overwrite,
                    reserved,
                )
                if destination is None:
                    _emit(
                        progress,
                        index,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                with destination.open("wb") as handle:
                    writer.write(handle)
                result.outputs.append(destination)
                _emit(
                    progress,
                    index,
                    total,
                    f"Protected {source.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                writer.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, total, total, "Protection complete.")
    return result


def unlock_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    password: str = "",
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    total = len(files)
    _emit(progress, 0, total, "Unlocking PDFs...")
    reserved: set[Path] = set()
    for index, source in enumerate(files, start=1):
        _check_cancel(cancelled)
        source = Path(source)
        _emit(
            progress,
            index - 1,
            total,
            f"Unlocking {source.name}...",
            current=source,
            status="converting",
        )
        try:
            try:
                reader = PdfReader(str(source))
            except Exception as exc:
                raise ConversionError(f"Could not open PDF: {exc}") from exc
            if reader.is_encrypted:
                try:
                    unlocked = reader.decrypt(password or "")
                except Exception as exc:
                    raise ConversionError(
                        "Could not decrypt this PDF. Check the password."
                    ) from exc
                if not unlocked:
                    raise ConversionError("Incorrect password for this PDF.")
            writer = PdfWriter()
            try:
                for page in reader.pages:
                    writer.add_page(page)
                destination = _unique_path(
                    output_dir / f"{source.stem}_unlocked.pdf",
                    overwrite,
                    reserved,
                )
                if destination is None:
                    _emit(
                        progress,
                        index,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                with destination.open("wb") as handle:
                    writer.write(handle)
                result.outputs.append(destination)
                _emit(
                    progress,
                    index,
                    total,
                    f"Unlocked {source.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
            finally:
                writer.close()
        except ConversionCancelled:
            raise
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, total, total, "Unlock complete.")
    return result


# ---------------------------------------------------------------------------
# Office -> PDF (uses LibreOffice when available)
# ---------------------------------------------------------------------------


def find_libreoffice() -> Path | None:
    env_path = shutil.which("soffice") or shutil.which("libreoffice")
    if env_path:
        return Path(env_path)
    candidates = [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/usr/bin/libreoffice"),
        Path("/usr/bin/soffice"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def office_to_pdf(
    files: Sequence[Path],
    output_dir: Path,
    *,
    overwrite: str = "rename",
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    result = JobResult(output_dir=output_dir)
    soffice = find_libreoffice()
    if soffice is None:
        raise ConversionError(
            "Office to PDF needs LibreOffice. Install it from "
            "https://www.libreoffice.org/download/ and try again."
        )

    total = len(files)
    _emit(progress, 0, total, "Preparing Office documents...")
    reserved: set[Path] = set()
    for index, source in enumerate(files, start=1):
        _check_cancel(cancelled)
        source = Path(source)
        _emit(
            progress,
            index - 1,
            total,
            f"Converting {source.name}...",
            current=source,
            status="converting",
        )
        try:
            with tempfile.TemporaryDirectory(prefix="pixdrip-office-") as temp_dir:
                command = [
                    str(soffice),
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    temp_dir,
                    str(source),
                ]
                creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
                completed = subprocess.run(
                    command,
                    capture_output=True,
                    text=True,
                    timeout=300,
                    creationflags=creationflags,
                )
                produced = Path(temp_dir) / f"{source.stem}.pdf"
                if not produced.exists():
                    error = (completed.stderr or completed.stdout or "").strip()
                    raise ConversionError(
                        error[-400:] or "LibreOffice did not produce a PDF."
                    )
                destination = _unique_path(
                    output_dir / produced.name, overwrite, reserved
                )
                if destination is None:
                    _emit(
                        progress,
                        index,
                        total,
                        f"Skipped {source.name}.",
                        current=source,
                        status="skipped",
                    )
                    continue
                shutil.move(str(produced), str(destination))
                result.outputs.append(destination)
                _emit(
                    progress,
                    index,
                    total,
                    f"Created {destination.name}.",
                    current=source,
                    status="done",
                    detail=destination.name,
                )
        except ConversionCancelled:
            raise
        except subprocess.TimeoutExpired:
            message = "LibreOffice timed out after 5 minutes."
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )
        except Exception as exc:
            message = _human_error(exc)
            result.failures.append((source, message))
            _emit(
                progress,
                index,
                total,
                f"Failed: {source.name}",
                current=source,
                status="failed",
                detail=message,
            )

    _emit(progress, total, total, "Office to PDF complete.")
    return result


def run_document_operation(
    operation: str,
    files: Sequence[Path],
    output_dir: Path,
    *,
    options: dict[str, object] | None = None,
    progress: ProgressCallback | None = None,
    cancelled: CancelCallback | None = None,
) -> JobResult:
    """Dispatch a document tool from the UI."""
    options = options or {}
    overwrite = str(options.get("overwrite", "rename"))
    page_range = str(options.get("page_range", ""))

    if operation == "pdf_to_docx":
        return pdf_to_docx(
            files,
            output_dir,
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "pdf_to_xlsx":
        return pdf_to_xlsx(
            files,
            output_dir,
            page_range=page_range,
            one_sheet_per_table=bool(options.get("one_sheet_per_table", True)),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "pdf_to_pptx":
        return pdf_to_pptx(
            files,
            output_dir,
            page_range=page_range,
            dpi=int(options.get("pdf_dpi", 150)),
            add_notes=bool(options.get("add_notes", True)),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "pdf_to_images":
        return pdf_to_images(
            files,
            output_dir,
            image_format=str(options.get("pdf_image_format", "PNG")),
            dpi=int(options.get("pdf_dpi", 150)),
            quality=int(options.get("pdf_quality", 90)),
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "pdf_to_txt":
        return pdf_to_txt(
            files,
            output_dir,
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "merge_pdfs":
        return merge_pdfs(
            files,
            output_dir,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "split_pdf":
        return split_pdf(
            files,
            output_dir,
            mode=str(options.get("split_mode", "page")),
            pages_per_file=int(options.get("split_every", 1) or 1),
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "extract_pages":
        return extract_pdf_pages(
            files,
            output_dir,
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "rotate_pdf":
        return rotate_pdf(
            files,
            output_dir,
            angle=int(options.get("rotate_angle", 90)),
            page_range=page_range,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "compress_pdf":
        return compress_pdf(
            files,
            output_dir,
            mode=str(options.get("compression_mode", "Lossless")),
            dpi=int(options.get("compress_dpi", 120)),
            quality=int(options.get("compress_quality", 65)),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "protect_pdf":
        return protect_pdf(
            files,
            output_dir,
            password=str(options.get("password", "")),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "unlock_pdf":
        return unlock_pdf(
            files,
            output_dir,
            password=str(options.get("password", "")),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "images_to_pdf":
        return images_to_pdf(
            files,
            output_dir,
            page_size=str(options.get("pdf_page_size", "Original")),
            margin=int(options.get("pdf_margin", 0)),
            quality=int(options.get("pdf_quality", 90)),
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    if operation == "office_to_pdf":
        return office_to_pdf(
            files,
            output_dir,
            overwrite=overwrite,
            progress=progress,
            cancelled=cancelled,
        )
    raise ConversionError(f"Unknown document tool: {operation}")
