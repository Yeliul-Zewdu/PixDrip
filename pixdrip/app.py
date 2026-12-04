"""PixDrip desktop UI."""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from queue import Empty, Queue
from tkinter import colorchooser, filedialog, messagebox, ttk
from typing import Iterable

from PIL import Image, ImageDraw, ImageOps, ImageTk, UnidentifiedImageError

from . import __version__
from .converters import (
    COMPRESSION_MODES,
    DOCUMENT_EXTENSIONS,
    FORMAT_EXTENSIONS,
    IMAGE_EXTENSIONS,
    IMAGE_FORMATS,
    OFFICE_EXTENSIONS,
    OVERWRITE_POLICIES,
    PDF_EXTENSIONS,
    PDF_IMAGE_FORMATS,
    PAGE_SIZES,
    ROTATION_ANGLES,
    ConversionCancelled,
    ConversionError,
    JobResult,
    ProgressEvent,
    convert_images,
    find_libreoffice,
    images_to_pdf,
    render_pdf_preview,
    run_document_operation,
)
from .settings import load_settings, save_settings

APP_TITLE = "PixDrip"
DOC_OPERATIONS: list[tuple[str, str, str]] = [
    (
        "pdf_to_docx",
        "PDF → Word (.docx)",
        "Extract text, headings and tables into an editable Word document.",
    ),
    (
        "pdf_to_xlsx",
        "PDF → Excel (.xlsx)",
        "Pull tables into a spreadsheet. Text-only pages go into a single column.",
    ),
    (
        "pdf_to_pptx",
        "PDF → PowerPoint (.pptx)",
        "Turn each PDF page into a slide. Add the page text to speaker notes.",
    ),
    (
        "pdf_to_images",
        "PDF → Images (PNG/JPEG)",
        "Render every selected PDF page to an image at your chosen DPI.",
    ),
    (
        "pdf_to_txt",
        "PDF → Text (.txt)",
        "Extract the selectable text from a born-digital PDF.",
    ),
    (
        "merge_pdfs",
        "Merge PDFs",
        "Combine several PDFs into one document, in the order shown.",
    ),
    (
        "split_pdf",
        "Split PDF",
        "Split into one file per page, into equal chunks, or by custom page ranges.",
    ),
    (
        "extract_pages",
        "Extract PDF pages",
        "Keep only the pages you need and save them as one new PDF.",
    ),
    (
        "rotate_pdf",
        "Rotate PDF",
        "Rotate all pages or a page range by 90, 180 or 270 degrees.",
    ),
    (
        "compress_pdf",
        "Compress PDF",
        "Optimise the PDF structure, or rasterise pages for a much smaller file.",
    ),
    (
        "protect_pdf",
        "Protect PDF",
        "Add AES-256 password encryption to your PDFs.",
    ),
    (
        "unlock_pdf",
        "Unlock PDF",
        "Remove password protection from PDFs you own.",
    ),
    (
        "images_to_pdf",
        "Images → PDF",
        "Combine images into one PDF with optional A4/Letter pages and margins.",
    ),
    (
        "office_to_pdf",
        "Office → PDF",
        "Convert Word, Excel and PowerPoint files with LibreOffice.",
    ),
]
DOC_LABELS = {key: label for key, label, _ in DOC_OPERATIONS}
DOC_KEYS = {label: key for key, label, _ in DOC_OPERATIONS}
DOC_DESCRIPTIONS = {key: description for key, _, description in DOC_OPERATIONS}

DOC_GROUPS: list[tuple[str, list[str]]] = [
    (
        "PDF to Office",
        ["pdf_to_docx", "pdf_to_xlsx", "pdf_to_pptx", "pdf_to_images", "pdf_to_txt"],
    ),
    (
        "Organise PDF",
        [
            "merge_pdfs",
            "split_pdf",
            "extract_pages",
            "rotate_pdf",
            "compress_pdf",
            "protect_pdf",
            "unlock_pdf",
        ],
    ),
    ("Create and export", ["images_to_pdf", "office_to_pdf"]),
]

PDF_PAGE_TOOLS = {
    "pdf_to_docx",
    "pdf_to_xlsx",
    "pdf_to_pptx",
    "pdf_to_images",
    "pdf_to_txt",
    "extract_pages",
    "rotate_pdf",
}
PDF_ONLY_TOOLS = PDF_PAGE_TOOLS | {
    "merge_pdfs",
    "split_pdf",
    "compress_pdf",
    "protect_pdf",
    "unlock_pdf",
}

SPLIT_MODES = [
    ("page", "Every page"),
    ("every_n", "Every N pages"),
    ("ranges", "Custom ranges"),
]
SPLIT_LABELS = [label for _key, label in SPLIT_MODES]
SPLIT_KEYS = {label: key for key, label in SPLIT_MODES}
SPLIT_KEY_LABELS = {key: label for key, label in SPLIT_MODES}

QUALITY_HELP = "Quality applies to JPEG and WebP output."


def resource_path(*parts: str) -> Path:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base_dir.joinpath(*parts)


def _enable_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class RoundedPanel(tk.Canvas):
    def __init__(
        self,
        parent: tk.Misc,
        *,
        outer_bg: str,
        fill_color: str,
        radius: int = 18,
        padding: int = 14,
        **kwargs,
    ) -> None:
        kwargs.setdefault("height", 1)
        kwargs.setdefault("width", 1)
        super().__init__(parent, bg=outer_bg, bd=0, highlightthickness=0, **kwargs)
        self.fill_color = fill_color
        self.radius = radius
        self.padding = padding
        self.content = tk.Frame(self, bg=self.fill_color, bd=0, highlightthickness=0)
        self._content_window = self.create_window(
            self.padding,
            self.padding,
            anchor="nw",
            window=self.content,
        )
        self.bind("<Configure>", self._on_resize)

    def fit_to_content(self) -> None:
        """Size a non-expanding card to the height its children need."""
        self._fit_now()
        self.after_idle(self._fit_now)

    def _fit_now(self) -> None:
        try:
            if not self.winfo_exists():
                return
            self.update_idletasks()
            self.content.update_idletasks()
            height = max(1, self.content.winfo_reqheight() + self.padding * 2)
            self.configure(height=height)
            info = self.grid_info()
            if info:
                self.master.grid_rowconfigure(int(info["row"]), minsize=height)
            self.update_idletasks()
        except tk.TclError:
            pass

    def _on_resize(self, _event: tk.Event[tk.Misc] | None = None) -> None:
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 4 or height < 4:
            return

        self.delete("panel_shape")
        shape_id = self._draw_rounded_rect(
            1,
            1,
            width - 1,
            height - 1,
            radius=self.radius,
            fill=self.fill_color,
            outline=self.fill_color,
        )
        self.tag_lower(shape_id, self._content_window)
        self.coords(self._content_window, self.padding, self.padding)
        self.itemconfigure(
            self._content_window,
            width=max(1, width - (self.padding * 2)),
            height=max(1, height - (self.padding * 2)),
        )

    def _draw_rounded_rect(
        self,
        x1: int,
        y1: int,
        x2: int,
        y2: int,
        *,
        radius: int,
        fill: str,
        outline: str,
    ) -> int:
        radius = max(2, min(radius, (x2 - x1) // 2, (y2 - y1) // 2))
        points = [
            x1 + radius,
            y1,
            x2 - radius,
            y1,
            x2,
            y1,
            x2,
            y1 + radius,
            x2,
            y2 - radius,
            x2,
            y2,
            x2 - radius,
            y2,
            x1 + radius,
            y2,
            x1,
            y2,
            x1,
            y2 - radius,
            x1,
            y1 + radius,
            x1,
            y1,
        ]
        return self.create_polygon(
            points,
            smooth=True,
            fill=fill,
            outline=outline,
            tags="panel_shape",
        )


class AccentScale(tk.Canvas):
    """A flat slider with a rounded accent fill, drawn directly on a canvas."""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        variable: tk.IntVar,
        from_: int = 0,
        to: int = 100,
        command=None,
        width: int = 180,
        height: int = 26,
        background: str = "#1d1915",
        track: str = "#3a3025",
        accent: str = "#c9a15e",
        thumb: str = "#f2ecdf",
        disabled: str = "#2b241d",
        focus_ring: str = "#e6cd9f",
        disabled_accent: str = "#4a4034",
        **kwargs,
    ) -> None:
        super().__init__(
            parent,
            width=width,
            height=height,
            bg=background,
            bd=0,
            highlightthickness=0,
            cursor="hand2",
            takefocus=True,
            **kwargs,
        )
        self.variable = variable
        self.from_ = int(from_)
        self.to = int(to) if int(to) != int(from_) else int(from_) + 1
        self.command = command
        self.track = track
        self.accent = accent
        self.thumb = thumb
        self.disabled = disabled
        self.focus_ring = focus_ring
        self.disabled_accent = disabled_accent
        self._state = "normal"
        self._drag = False
        try:
            self._trace_id = variable.trace_add("write", self._on_var)
        except Exception:
            self._trace_id = None
        self.bind("<Configure>", lambda _event: self._redraw())
        self.bind("<Button-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_motion)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<KeyPress-Left>", lambda _event: self._nudge(-1))
        self.bind("<KeyPress-Right>", lambda _event: self._nudge(1))
        self.bind("<Home>", lambda _event: self._set(self.from_))
        self.bind("<End>", lambda _event: self._set(self.to))
        self.bind("<FocusIn>", lambda _event: self._redraw())
        self.bind("<FocusOut>", lambda _event: self._redraw())
        self.bind("<Destroy>", self._on_destroy)
        self._redraw()

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self or not self._trace_id:
            return
        try:
            self.variable.trace_remove("write", self._trace_id)
        except Exception:
            pass
        self._trace_id = None

    def set_enabled(self, enabled: bool) -> None:
        self._state = "normal" if enabled else "disabled"
        self.configure(cursor="hand2" if enabled else "arrow")
        self._redraw()

    def _value(self) -> int:
        try:
            return int(self.variable.get())
        except (tk.TclError, ValueError):
            return self.from_

    def _dimensions(self) -> tuple[int, int]:
        try:
            width = self.winfo_width()
            height = self.winfo_height()
        except tk.TclError:
            width = height = 1
        if width <= 1:
            width = int(self["width"])
        if height <= 1:
            height = int(self["height"])
        return max(24, width), max(20, height)

    def _redraw(self) -> None:
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        self.delete("all")
        width, height = self._dimensions()
        pad = 9
        center_y = height // 2
        enabled = self._state == "normal"
        track_color = self.track if enabled else self.disabled
        accent = self.accent if enabled else self.disabled_accent
        value = self._value()
        span = max(1, self.to - self.from_)
        ratio = max(0.0, min(1.0, (value - self.from_) / span))
        knob_x = pad + ratio * (width - pad * 2)

        self.create_line(
            pad,
            center_y,
            width - pad,
            center_y,
            width=6,
            fill=track_color,
            capstyle="round",
        )
        if knob_x > pad + 0.5:
            self.create_line(
                pad,
                center_y,
                knob_x,
                center_y,
                width=6,
                fill=accent,
                capstyle="round",
            )
        try:
            focused = self.focus_get() is self
        except (tk.TclError, KeyError):
            focused = False
        ring = self.focus_ring if focused and enabled else self.thumb
        self.create_oval(
            knob_x - 7,
            center_y - 7,
            knob_x + 7,
            center_y + 7,
            fill=ring if enabled else "#4a4034",
            outline="",
        )
        self.create_oval(
            knob_x - 3,
            center_y - 3,
            knob_x + 3,
            center_y + 3,
            fill=accent if enabled else "#5a4d3d",
            outline="",
        )

    def _on_var(self, *_args) -> None:
        self._redraw()

    def _value_at(self, x: float) -> int:
        width, _height = self._dimensions()
        pad = 9
        ratio = (x - pad) / max(1, width - pad * 2)
        ratio = max(0.0, min(1.0, ratio))
        return int(round(self.from_ + ratio * (self.to - self.from_)))

    def _set(self, value: int) -> None:
        if self._state != "normal":
            return
        value = max(self.from_, min(self.to, int(value)))
        if self._value() != value:
            try:
                self.variable.set(value)
            except tk.TclError:
                return
        if self.command is not None:
            self.command(str(value))

    def _on_press(self, event: tk.Event) -> None:
        if self._state != "normal":
            return
        self.focus_set()
        self._drag = True
        self._set(self._value_at(event.x))

    def _on_motion(self, event: tk.Event) -> None:
        if self._state != "normal" or not self._drag:
            return
        self._set(self._value_at(event.x))

    def _on_release(self, _event: tk.Event) -> None:
        self._drag = False

    def _nudge(self, step: int) -> None:
        self._set(self._value() + step)


class PixDripApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.settings = load_settings()
        self.title(f"{APP_TITLE} {__version__}")
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        window_width = min(1180, max(980, screen_width - 80))
        window_height = min(790, max(660, screen_height - 120))
        self.geometry(f"{window_width}x{window_height}")
        self.minsize(980, 660)
        self.configure(bg="#15120f")
        self.colors = {
            "root": "#15120f",
            "sidebar": "#100e0b",
            "card": "#1d1915",
            "surface": "#27221c",
            "surface_alt": "#312a22",
            "input": "#13100d",
            "border": "#3a322a",
            "text": "#f2ecdf",
            "muted": "#b3a690",
            "subtle": "#877a66",
            "section": "#d6c8b2",
            "accent": "#c9a15e",
            "accent_hover": "#dbb677",
            "accent_soft": "#3a2f20",
            "accent_text": "#1a140d",
            "secondary_text": "#d8cbb6",
            "success": "#9fb98d",
            "warning": "#d9a441",
            "danger": "#cf7f70",
            "danger_soft": "#3c2621",
            "danger_hover": "#4a2f29",
            "danger_text": "#f4c9c1",
            "disabled_bg": "#201b16",
            "disabled_text": "#6f6455",
            "scroll": "#4a3f33",
            "scroll_hover": "#5e5040",
            "track": "#3a3025",
            "tree_text": "#e9e1d4",
        }

        self.mode = str(self.settings.get("mode", "images"))
        if self.mode not in {"images", "documents"}:
            self.mode = "images"

        self.output_dir = tk.StringVar(
            value=str(
                self.settings.get(
                    "output_dir",
                    str(Path.home() / "Pictures" / "PixDrip"),
                )
            )
        )
        self.image_format = tk.StringVar(
            value=str(self.settings.get("image_format", "JPEG")).upper()
        )
        if self.image_format.get() not in IMAGE_FORMATS:
            self.image_format.set("JPEG")
        self.image_quality = tk.IntVar(
            value=int(self.settings.get("image_quality", 92) or 92)
        )
        self.keep_name = tk.BooleanVar(
            value=bool(self.settings.get("keep_name", True))
        )
        self.strip_metadata = tk.BooleanVar(
            value=bool(self.settings.get("strip_metadata", False))
        )
        self.resize_enabled = tk.BooleanVar(
            value=bool(self.settings.get("resize_enabled", False))
        )
        self.max_dimension = tk.IntVar(
            value=int(self.settings.get("max_dimension", 0) or 0)
        )
        self.background_color = tk.StringVar(
            value=str(self.settings.get("background", "#ffffff"))
        )
        self.overwrite = tk.StringVar(
            value=str(self.settings.get("overwrite", "Auto-rename"))
        )
        if self.overwrite.get() not in OVERWRITE_POLICIES:
            self.overwrite.set("Auto-rename")

        saved_operation = str(self.settings.get("doc_operation", "pdf_to_docx"))
        if saved_operation not in DOC_LABELS:
            saved_operation = "pdf_to_docx"
        self.doc_operation = tk.StringVar(value=DOC_LABELS[saved_operation])
        self._tool_button_text = tk.StringVar(
            value=f"{DOC_LABELS[saved_operation]}   ▾"
        )
        saved_ranges = self.settings.get("page_ranges")
        self.page_ranges: dict[str, str] = {}
        if isinstance(saved_ranges, dict):
            self.page_ranges = {
                str(key): str(value)
                for key, value in saved_ranges.items()
                if str(value).strip()
            }
        self._last_doc_key = saved_operation
        self.page_range = tk.StringVar(
            value=self.page_ranges.get(saved_operation, "")
        )
        saved_split = str(self.settings.get("split_mode", "Every page"))
        if saved_split in SPLIT_KEYS:
            saved_split = SPLIT_KEY_LABELS[SPLIT_KEYS[saved_split]]
        if saved_split not in SPLIT_LABELS:
            saved_split = SPLIT_LABELS[0]
        self.split_mode = tk.StringVar(value=saved_split)
        self.split_every = tk.IntVar(
            value=max(1, int(self.settings.get("split_every", 1) or 1))
        )
        self.pdf_image_format = tk.StringVar(
            value=str(self.settings.get("pdf_image_format", "PNG")).upper()
        )
        if self.pdf_image_format.get() not in PDF_IMAGE_FORMATS:
            self.pdf_image_format.set("PNG")
        self.pdf_dpi = tk.IntVar(value=int(self.settings.get("pdf_dpi", 150) or 150))
        self.pdf_quality = tk.IntVar(
            value=int(self.settings.get("pdf_quality", 90) or 90)
        )
        self.add_notes = tk.BooleanVar(
            value=bool(self.settings.get("add_notes", True))
        )
        self.one_sheet_per_table = tk.BooleanVar(
            value=bool(self.settings.get("one_sheet_per_table", True))
        )
        self.rotate_angle = tk.StringVar(
            value=str(self.settings.get("rotate_angle", "90"))
        )
        if self.rotate_angle.get() not in ROTATION_ANGLES:
            self.rotate_angle.set("90")
        self.compression_mode = tk.StringVar(
            value=str(self.settings.get("compression_mode", COMPRESSION_MODES[0]))
        )
        if self.compression_mode.get() not in COMPRESSION_MODES:
            self.compression_mode.set(COMPRESSION_MODES[0])
        self.compress_dpi = tk.IntVar(
            value=int(self.settings.get("compress_dpi", 120) or 120)
        )
        self.compress_quality = tk.IntVar(
            value=int(self.settings.get("compress_quality", 65) or 65)
        )
        self.pdf_page_size = tk.StringVar(
            value=str(self.settings.get("pdf_page_size", PAGE_SIZES[0]))
        )
        if self.pdf_page_size.get() not in PAGE_SIZES:
            self.pdf_page_size.set(PAGE_SIZES[0])
        self.pdf_margin = tk.IntVar(
            value=int(self.settings.get("pdf_margin", 0) or 0)
        )
        self.password = tk.StringVar(value="")
        self.open_when_done = tk.BooleanVar(
            value=bool(self.settings.get("open_when_done", False))
        )

        self.selected_files: list[Path] = []
        self._file_status: dict[Path, tuple[str, str]] = {}
        self._iid_to_path: dict[str, Path] = {}
        self._path_to_iid: dict[Path, str] = {}
        self._preview_image: ImageTk.PhotoImage | None = None
        self._preview_path: Path | None = None
        self._sidebar_logo: ImageTk.PhotoImage | None = None
        self._window_icon: tk.PhotoImage | None = None

        self.is_converting = False
        self.cancel_event = threading.Event()
        self._job_queue: Queue[tuple[str, object]] | None = None
        self._job_output_dir: Path | None = None

        self._configure_style()
        self._build_ui()
        self._apply_window_icon()
        self._bind_shortcuts()
        self._switch_mode(self.mode, clear=False)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------
    # Styling
    # ------------------------------------------------------------------

    def _check_icon(
        self,
        *,
        checked: bool,
        disabled: bool = False,
    ) -> ImageTk.PhotoImage:
        size = 18
        image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        if disabled:
            fill = "#332a20" if checked else "#1a1611"
            outline = "#3a322a"
            mark = "#7a6d59"
        elif checked:
            fill = self.colors["accent"]
            outline = self.colors["accent"]
            mark = self.colors["accent_text"]
        else:
            fill = self.colors["surface_alt"]
            outline = self.colors["border"]
            mark = None
        draw.rounded_rectangle(
            (1, 1, size - 2, size - 2),
            radius=5,
            fill=fill,
            outline=outline,
            width=1,
        )
        if checked:
            draw.line(
                [(4, 9), (7, 12), (13, 5)],
                fill=mark,
                width=2,
                joint="curve",
            )
        return ImageTk.PhotoImage(image)

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        c = self.colors

        # Style the combobox pop-down list (normally light on Windows).
        listbox_options = {
            "*TCombobox*Listbox.background": c["surface_alt"],
            "*TCombobox*Listbox.foreground": c["text"],
            "*TCombobox*Listbox.selectBackground": c["accent"],
            "*TCombobox*Listbox.selectForeground": c["accent_text"],
            "*TCombobox*Listbox.borderWidth": "0",
            "*TCombobox*Listbox.font": "{Segoe UI} 9",
        }
        for pattern, value in listbox_options.items():
            self.option_add(pattern, value, "interactive")

        # Build a rounded check indicator instead of clam's default cross.
        self._check_icons = [
            self._check_icon(checked=False),
            self._check_icon(checked=True),
            self._check_icon(checked=False, disabled=True),
            self._check_icon(checked=True, disabled=True),
        ]
        icon_off, icon_on, icon_off_disabled, icon_on_disabled = self._check_icons
        try:
            style.element_create(
                "Modern.Checkbutton.indicator",
                "image",
                str(icon_off),
                ("selected", str(icon_on)),
                ("disabled", str(icon_off_disabled)),
                ("selected disabled", str(icon_on_disabled)),
                sticky="",
            )
            style.layout(
                "TCheckbutton",
                [
                    (
                        "Checkbutton.padding",
                        {
                            "sticky": "nswe",
                            "children": [
                                (
                                    "Modern.Checkbutton.indicator",
                                    {"side": "left", "sticky": ""},
                                ),
                                (
                                    "Checkbutton.focus",
                                    {
                                        "side": "left",
                                        "sticky": "w",
                                        "children": [
                                            ("Checkbutton.label", {"sticky": "nswe"})
                                        ],
                                    },
                                ),
                            ],
                        },
                    )
                ],
            )
        except tk.TclError:
            pass

        style.configure("Card.TFrame", background=c["card"])
        style.configure("Surface.TFrame", background=c["surface"])
        style.configure("Root.TFrame", background=c["root"])
        style.configure("Sidebar.TFrame", background=c["sidebar"])

        style.configure(
            "PageTitle.TLabel",
            font=("Georgia", 23, "bold"),
            foreground=c["text"],
            background=c["root"],
        )
        style.configure(
            "PageSub.TLabel",
            font=("Segoe UI", 10),
            foreground=c["muted"],
            background=c["root"],
        )
        style.configure(
            "Section.TLabel",
            font=("Segoe UI Semibold", 10),
            foreground=c["section"],
            background=c["card"],
        )
        style.configure(
            "Body.TLabel",
            font=("Segoe UI", 9),
            foreground=c["text"],
            background=c["card"],
        )
        style.configure(
            "Muted.TLabel",
            font=("Segoe UI", 9),
            foreground=c["muted"],
            background=c["card"],
        )
        style.configure(
            "Hint.TLabel",
            font=("Segoe UI", 8),
            foreground=c["subtle"],
            background=c["card"],
        )
        style.configure(
            "Footer.TLabel",
            font=("Segoe UI", 9),
            foreground=c["muted"],
            background=c["root"],
        )
        style.configure(
            "PreviewName.TLabel",
            font=("Segoe UI Semibold", 10),
            foreground=c["text"],
            background=c["card"],
            wraplength=250,
        )
        style.configure(
            "PreviewMeta.TLabel",
            font=("Segoe UI", 8),
            foreground=c["muted"],
            background=c["card"],
            wraplength=250,
        )
        style.configure(
            "Brand.TLabel",
            font=("Georgia", 18, "bold"),
            foreground=c["text"],
            background=c["sidebar"],
        )
        style.configure(
            "BrandSub.TLabel",
            font=("Segoe UI", 8),
            foreground=c["muted"],
            background=c["sidebar"],
        )
        style.configure(
            "SidebarVersion.TLabel",
            font=("Segoe UI", 8),
            foreground=c["subtle"],
            background=c["sidebar"],
        )
        style.configure(
            "Accent.TLabel",
            font=("Segoe UI Semibold", 9),
            foreground=c["accent"],
            background=c["card"],
        )

        style.configure(
            "Primary.TButton",
            font=("Segoe UI Semibold", 9),
            padding=(15, 9),
            foreground=c["accent_text"],
            background=c["accent"],
            borderwidth=0,
            focusthickness=0,
            focuscolor=c["accent"],
        )
        style.map(
            "Primary.TButton",
            background=[
                ("active", c["accent_hover"]),
                ("disabled", c["disabled_bg"]),
            ],
            foreground=[("disabled", c["disabled_text"])],
        )
        style.configure(
            "Secondary.TButton",
            font=("Segoe UI", 9),
            foreground=c["secondary_text"],
            background=c["surface_alt"],
            padding=(10, 7),
            borderwidth=0,
        )
        style.map(
            "Secondary.TButton",
            background=[
                ("active", c["surface"]),
                ("disabled", c["disabled_bg"]),
            ],
            foreground=[("disabled", c["disabled_text"])],
        )
        style.configure(
            "Danger.TButton",
            font=("Segoe UI", 9),
            foreground=c["danger_text"],
            background=c["danger_soft"],
            padding=(10, 7),
            borderwidth=0,
        )
        style.map(
            "Danger.TButton",
            background=[
                ("active", c["danger_hover"]),
                ("disabled", c["disabled_bg"]),
            ],
            foreground=[("disabled", c["disabled_text"])],
        )
        style.configure(
            "Ghost.TButton",
            font=("Segoe UI", 9),
            foreground=c["muted"],
            background=c["card"],
            padding=(8, 6),
            borderwidth=0,
        )
        style.map(
            "Ghost.TButton",
            background=[("active", c["surface"])],
            foreground=[("active", c["text"])],
        )
        style.configure(
            "Small.TButton",
            font=("Segoe UI", 8),
            foreground=c["muted"],
            background=c["surface"],
            padding=(7, 4),
            borderwidth=0,
        )
        style.map(
            "Small.TButton",
            background=[("active", c["surface_alt"])],
            foreground=[("active", c["text"])],
        )

        style.configure(
            "TCheckbutton",
            background=c["card"],
            foreground=c["text"],
            font=("Segoe UI", 9),
            focuscolor=c["card"],
            padding=(0, 2),
        )
        style.map(
            "TCheckbutton",
            background=[("active", c["card"])],
            foreground=[("disabled", c["disabled_text"])],
        )
        style.configure(
            "TCombobox",
            fieldbackground=c["input"],
            background=c["input"],
            foreground=c["text"],
            arrowcolor=c["muted"],
            arrowsize=13,
            bordercolor=c["border"],
            lightcolor=c["input"],
            darkcolor=c["input"],
            padding=(8, 5),
        )
        style.map(
            "TCombobox",
            fieldbackground=[
                ("readonly", c["input"]),
                ("disabled", c["disabled_bg"]),
            ],
            selectbackground=[("readonly", c["accent_soft"])],
            selectforeground=[("readonly", c["text"])],
            foreground=[("disabled", c["disabled_text"])],
            bordercolor=[("focus", c["accent"]), ("hover", c["border"])],
            arrowcolor=[("active", c["text"])],
        )
        style.configure(
            "TEntry",
            fieldbackground=c["input"],
            foreground=c["text"],
            bordercolor=c["border"],
            lightcolor=c["input"],
            darkcolor=c["input"],
            insertcolor=c["text"],
            padding=(8, 5),
        )
        style.map(
            "TEntry",
            fieldbackground=[("disabled", c["disabled_bg"])],
            foreground=[("disabled", c["disabled_text"])],
            bordercolor=[("focus", c["accent"])],
        )
        style.configure(
            "TSpinbox",
            fieldbackground=c["input"],
            background=c["surface_alt"],
            foreground=c["text"],
            arrowcolor=c["muted"],
            arrowsize=12,
            bordercolor=c["border"],
            lightcolor=c["input"],
            darkcolor=c["input"],
            padding=(7, 4),
        )
        style.map(
            "TSpinbox",
            fieldbackground=[("disabled", c["disabled_bg"])],
            foreground=[("disabled", c["disabled_text"])],
            bordercolor=[("focus", c["accent"])],
            arrowcolor=[("active", c["text"])],
        )
        style.configure(
            "Accent.Horizontal.TProgressbar",
            background=c["accent"],
            troughcolor=c["track"],
            borderwidth=0,
            thickness=7,
            lightcolor=c["accent"],
            darkcolor=c["accent"],
        )
        style.configure(
            "Files.Treeview",
            background=c["input"],
            fieldbackground=c["input"],
            foreground=c["tree_text"],
            borderwidth=0,
            rowheight=25,
            font=("Segoe UI", 9),
        )
        style.layout(
            "Files.Treeview",
            [
                (
                    "Treeview.padding",
                    {
                        "sticky": "nswe",
                        "children": [("Treeview.treearea", {"sticky": "nswe"})],
                    },
                )
            ],
        )
        style.configure(
            "Files.Treeview.Heading",
            background=c["surface"],
            foreground=c["muted"],
            relief="flat",
            font=("Segoe UI Semibold", 8),
            padding=(6, 4),
        )
        style.map(
            "Files.Treeview",
            background=[("selected", c["accent_soft"])],
            foreground=[("selected", c["text"])],
        )
        style.map(
            "Files.Treeview.Heading",
            background=[("active", c["surface_alt"])],
        )
        style.configure(
            "Vertical.TScrollbar",
            background=c["scroll"],
            troughcolor=c["input"],
            bordercolor=c["input"],
            arrowcolor=c["muted"],
            lightcolor=c["scroll"],
            darkcolor=c["scroll"],
            borderwidth=0,
            arrowsize=10,
        )
        style.map(
            "Vertical.TScrollbar",
            background=[
                ("active", c["scroll_hover"]),
                ("pressed", c["accent"]),
            ],
        )
        style.layout(
            "Vertical.TScrollbar",
            [
                (
                    "Vertical.Scrollbar.trough",
                    {
                        "sticky": "ns",
                        "children": [
                            (
                                "Vertical.Scrollbar.thumb",
                                {"sticky": "nswe", "expand": "1"},
                            )
                        ],
                    },
                )
            ],
        )

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        c = self.colors
        shell = tk.Frame(self, bg=c["root"])
        shell.pack(fill="both", expand=True)

        sidebar = tk.Frame(shell, bg=c["sidebar"], width=200)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)
        self._build_sidebar(sidebar)

        content = tk.Frame(shell, bg=c["root"])
        content.pack(side="left", fill="both", expand=True)
        self._build_content(content)

    def _build_sidebar(self, sidebar: tk.Frame) -> None:
        c = self.colors
        brand = tk.Frame(sidebar, bg=c["sidebar"], padx=16, pady=20)
        brand.pack(fill="x")

        logo = self._load_logo_icon()
        if logo is not None:
            tk.Label(brand, image=logo, bg=c["sidebar"]).pack(anchor="w")
        else:
            tk.Label(
                brand,
                text="PD",
                bg=c["accent_soft"],
                fg=c["accent_hover"],
                font=("Segoe UI Semibold", 16),
                padx=10,
                pady=6,
            ).pack(anchor="w")

        ttk.Label(brand, text="PixDrip", style="Brand.TLabel").pack(
            anchor="w", pady=(8, 0)
        )
        ttk.Label(
            brand,
            text="Drip it. Convert it.",
            style="BrandSub.TLabel",
        ).pack(anchor="w")

        nav = tk.Frame(sidebar, bg=c["sidebar"], padx=10, pady=8)
        nav.pack(fill="x")
        self.nav_images = self._nav_button(nav, "Images", "images")
        self.nav_images.pack(fill="x", pady=2)
        self.nav_documents = self._nav_button(nav, "Documents", "documents")
        self.nav_documents.pack(fill="x", pady=2)

        tk.Frame(sidebar, bg=c["border"], height=1).pack(
            fill="x", padx=16, pady=(14, 8)
        )

        bottom = tk.Frame(sidebar, bg=c["sidebar"], padx=14, pady=10)
        bottom.pack(side="bottom", fill="x")
        self._sidebar_link(bottom, "About PixDrip", self._show_about).pack(
            fill="x", pady=1
        )
        self._sidebar_link(
            bottom,
            "GitHub repository",
            lambda: self._open_url("https://github.com/Yeliul-Zewdu/Pixdrip"),
        ).pack(fill="x", pady=1)
        ttk.Label(
            bottom,
            text=f"v{__version__} · local & private",
            style="SidebarVersion.TLabel",
        ).pack(anchor="w", pady=(10, 0))

    def _nav_button(self, parent: tk.Frame, text: str, mode: str) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            anchor="w",
            padx=14,
            pady=9,
            bd=0,
            highlightthickness=0,
            relief="flat",
            cursor="hand2",
            font=("Segoe UI Semibold", 10),
            command=lambda: self._switch_mode(mode),
        )

    def _sidebar_link(
        self,
        parent: tk.Frame,
        text: str,
        command,
    ) -> tk.Button:
        c = self.colors
        return tk.Button(
            parent,
            text=text,
            anchor="w",
            padx=8,
            pady=5,
            bd=0,
            highlightthickness=0,
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 8),
            bg=c["sidebar"],
            fg=c["muted"],
            activebackground=c["surface"],
            activeforeground=c["text"],
            command=command,
        )

    def _build_content(self, parent: tk.Frame) -> None:
        c = self.colors
        content = tk.Frame(parent, bg=c["root"], padx=20, pady=16)
        content.pack(fill="both", expand=True)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)

        header = tk.Frame(content, bg=c["root"])
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        header.columnconfigure(0, weight=1)

        self.page_title = ttk.Label(
            header, text="Image Converter", style="PageTitle.TLabel"
        )
        self.page_title.grid(row=0, column=0, sticky="w")
        self.page_subtitle = ttk.Label(
            header,
            text="Convert, resize and batch-process images.",
            style="PageSub.TLabel",
        )
        self.page_subtitle.grid(row=1, column=0, sticky="w", pady=(2, 0))
        self.privacy_badge = tk.Label(
            header,
            text="●  Local & private",
            bg=c["surface"],
            fg=c["success"],
            font=("Segoe UI Semibold", 8),
            padx=11,
            pady=6,
        )
        self.privacy_badge.grid(row=0, column=1, rowspan=2, sticky="e")

        body = tk.Frame(content, bg=c["root"])
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, minsize=310)
        body.rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=c["root"])
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        left.columnconfigure(0, weight=1)
        left.rowconfigure(1, weight=1)

        right = tk.Frame(body, bg=c["root"], width=310)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)

        self._build_toolbar(left)
        self._build_file_list(left)
        self._build_settings(left)
        self._build_preview(right)
        self._build_output_card(right)
        self._build_footer(content)

    def _build_toolbar(self, parent: tk.Frame) -> None:
        c = self.colors
        panel = RoundedPanel(
            parent,
            outer_bg=c["root"],
            fill_color=c["card"],
            radius=16,
            padding=9,
        )
        panel.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        bar = ttk.Frame(panel.content, style="Card.TFrame")
        bar.pack(fill="x")

        self.add_btn = ttk.Button(
            bar, text="+ Add files", style="Primary.TButton", command=self.add_files
        )
        self.add_btn.pack(side="left")
        self.add_folder_btn = ttk.Button(
            bar, text="Add folder", style="Secondary.TButton", command=self.add_folder
        )
        self.add_folder_btn.pack(side="left", padx=(7, 0))
        self.remove_btn = ttk.Button(
            bar, text="Remove", style="Secondary.TButton", command=self._remove_selected
        )
        self.remove_btn.pack(side="left", padx=(7, 0))
        self.clear_btn = ttk.Button(
            bar, text="Clear", style="Danger.TButton", command=self._clear_files
        )
        self.clear_btn.pack(side="left", padx=(7, 0))
        panel.fit_to_content()

    def _build_file_list(self, parent: tk.Frame) -> None:
        c = self.colors
        panel = RoundedPanel(
            parent,
            outer_bg=c["root"],
            fill_color=c["card"],
            radius=18,
            padding=12,
        )
        panel.grid(row=1, column=0, sticky="nsew", pady=(0, 12))
        wrap = panel.content
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(1, weight=1)

        header_row = tk.Frame(wrap, bg=c["card"])
        header_row.grid(row=0, column=0, sticky="ew", pady=(0, 7))
        header_row.columnconfigure(0, weight=1)
        ttk.Label(header_row, text="Files", style="Section.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        self.file_count_lbl = ttk.Label(
            header_row, text="No files selected", style="Muted.TLabel"
        )
        self.file_count_lbl.grid(row=0, column=1, sticky="e", padx=(8, 8))
        self.move_up_btn = ttk.Button(
            header_row,
            text="↑",
            style="Small.TButton",
            width=2,
            command=lambda: self._move_selected(-1),
        )
        self.move_up_btn.grid(row=0, column=2, sticky="e")
        self.move_down_btn = ttk.Button(
            header_row,
            text="↓",
            style="Small.TButton",
            width=2,
            command=lambda: self._move_selected(1),
        )
        self.move_down_btn.grid(row=0, column=3, sticky="e", padx=(3, 0))
        tree_wrap = tk.Frame(wrap, bg=c["card"])
        tree_wrap.grid(row=1, column=0, sticky="nsew")
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.file_tree = ttk.Treeview(
            tree_wrap,
            columns=("name", "type", "size", "status"),
            show="headings",
            selectmode="extended",
            style="Files.Treeview",
            height=3,
        )
        self.file_tree.heading("name", text="Name", anchor="w")
        self.file_tree.heading("type", text="Type", anchor="w")
        self.file_tree.heading("size", text="Size", anchor="e")
        self.file_tree.heading("status", text="Status", anchor="w")
        self.file_tree.column("name", width=160, minwidth=110, stretch=True)
        self.file_tree.column("type", width=48, minwidth=40, stretch=False)
        self.file_tree.column("size", width=70, minwidth=56, stretch=False, anchor="e")
        self.file_tree.column("status", width=78, minwidth=64, stretch=False)
        self.file_tree.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            tree_wrap,
            orient="vertical",
            command=self.file_tree.yview,
            style="Vertical.TScrollbar",
        )
        self.file_tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.file_tree.tag_configure("done", foreground=c["success"])
        self.file_tree.tag_configure("failed", foreground=c["danger"])
        self.file_tree.tag_configure("converting", foreground=c["warning"])
        self.file_tree.tag_configure("skipped", foreground=c["subtle"])
        self.file_tree.bind("<<TreeviewSelect>>", self._on_file_select)
        self.file_tree.bind("<Double-1>", lambda _event: self._open_selected_file())
        self.file_tree.bind("<Delete>", lambda _event: self._remove_selected())

        self.empty_hint = ttk.Label(
            wrap,
            text=(
                "No files yet. Use “Add files” or “Add folder” to get started — "
                "everything stays on your device."
            ),
            style="Hint.TLabel",
            wraplength=360,
            justify="left",
        )
        self.empty_hint.grid(row=2, column=0, sticky="w", pady=(9, 2))

    def _build_settings(self, parent: tk.Frame) -> None:
        c = self.colors
        panel = RoundedPanel(
            parent,
            outer_bg=c["root"],
            fill_color=c["card"],
            radius=18,
            padding=14,
        )
        panel.grid(row=2, column=0, sticky="ew")
        self.settings_panel = panel
        self.settings_content = panel.content

    def _build_preview(self, parent: tk.Frame) -> None:
        c = self.colors
        panel = RoundedPanel(
            parent,
            outer_bg=c["root"],
            fill_color=c["card"],
            radius=18,
            padding=12,
        )
        panel.grid(row=0, column=0, sticky="nsew", pady=(0, 12))
        wrap = panel.content
        wrap.columnconfigure(0, weight=1)

        ttk.Label(wrap, text="Preview", style="Section.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 8)
        )
        self.preview_box = tk.Frame(wrap, bg=c["input"], height=168)
        self.preview_box.grid(row=1, column=0, sticky="ew")
        self.preview_box.pack_propagate(False)
        self.preview_label = tk.Label(
            self.preview_box,
            bg=c["input"],
            fg=c["muted"],
            text="Select a file",
            font=("Segoe UI", 9),
        )
        self.preview_label.pack(fill="both", expand=True)
        self.preview_name = ttk.Label(
            wrap, text="Nothing selected", style="PreviewName.TLabel"
        )
        self.preview_name.grid(row=2, column=0, sticky="w", pady=(9, 2))
        self.preview_meta = ttk.Label(
            wrap, text="A thumbnail appears here.", style="PreviewMeta.TLabel"
        )
        self.preview_meta.grid(row=3, column=0, sticky="w")
        self.preview_open_btn = ttk.Button(
            wrap,
            text="Open file",
            style="Secondary.TButton",
            command=self._open_selected_file,
            state="disabled",
        )
        self.preview_open_btn.grid(row=4, column=0, sticky="ew", pady=(9, 0))

    def _build_output_card(self, parent: tk.Frame) -> None:
        c = self.colors
        panel = RoundedPanel(
            parent,
            outer_bg=c["root"],
            fill_color=c["card"],
            radius=18,
            padding=12,
        )
        panel.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        wrap = panel.content
        wrap.columnconfigure(0, weight=1)

        ttk.Label(wrap, text="Output folder", style="Section.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 7)
        )
        entry_row = tk.Frame(wrap, bg=c["card"])
        entry_row.grid(row=1, column=0, sticky="ew")
        entry_row.columnconfigure(0, weight=1)
        self.output_entry = tk.Entry(
            entry_row,
            textvariable=self.output_dir,
            bg=c["input"],
            fg=c["text"],
            font=("Segoe UI", 8),
            relief="flat",
            insertbackground=c["text"],
            highlightthickness=1,
            highlightbackground=c["border"],
            highlightcolor=c["accent"],
            bd=0,
        )
        self.output_entry.grid(row=0, column=0, sticky="ew", ipady=5)
        self.browse_output_btn = ttk.Button(
            entry_row,
            text="Browse",
            style="Secondary.TButton",
            command=self._browse_output,
        )
        self.browse_output_btn.grid(row=0, column=1, padx=(6, 0))

        buttons = tk.Frame(wrap, bg=c["card"])
        buttons.grid(row=2, column=0, sticky="ew", pady=(7, 0))
        buttons.columnconfigure(0, weight=1)
        buttons.columnconfigure(1, weight=1)
        self.use_source_btn = ttk.Button(
            buttons,
            text="Use source folder",
            style="Secondary.TButton",
            command=self._use_source_folder,
        )
        self.use_source_btn.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.open_output_btn = ttk.Button(
            buttons,
            text="Open folder",
            style="Secondary.TButton",
            command=self._open_output_folder,
        )
        self.open_output_btn.grid(row=0, column=1, sticky="ew", padx=(4, 0))

        self.open_when_done_check = ttk.Checkbutton(
            wrap,
            text="Open folder when finished",
            variable=self.open_when_done,
        )
        self.open_when_done_check.grid(row=3, column=0, sticky="w", pady=(8, 0))
        panel.fit_to_content()

    def _build_footer(self, parent: tk.Frame) -> None:
        c = self.colors
        footer = tk.Frame(parent, bg=c["root"])
        footer.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        footer.columnconfigure(0, weight=1)

        self.status_lbl = ttk.Label(footer, text="Ready.", style="Footer.TLabel")
        self.status_lbl.grid(row=0, column=0, sticky="w")

        self.progress_bar = ttk.Progressbar(
            footer,
            style="Accent.Horizontal.TProgressbar",
            orient="horizontal",
            mode="determinate",
            maximum=1,
            value=0,
            length=230,
        )
        self.progress_bar.grid(row=0, column=1, sticky="e", padx=(12, 12))
        self.progress_bar.grid_remove()

        self.cancel_btn = ttk.Button(
            footer,
            text="Cancel",
            style="Danger.TButton",
            command=self._cancel_job,
        )
        self.cancel_btn.grid(row=0, column=2, sticky="e", padx=(0, 8))
        self.cancel_btn.grid_remove()

        self.convert_btn = ttk.Button(
            footer,
            text="Convert images",
            style="Primary.TButton",
            command=self._start_conversion,
        )
        self.convert_btn.grid(row=0, column=3, sticky="e")

    # ------------------------------------------------------------------
    # Branding / icons
    # ------------------------------------------------------------------

    def _logo_candidates(self) -> list[Path]:
        return [
            resource_path("assets", "logo.png"),
            resource_path("assets", "Ylogo.png"),
            Path.cwd() / "assets" / "logo.png",
            Path.cwd() / "assets" / "Ylogo.png",
        ]

    def _load_logo_icon(self) -> ImageTk.PhotoImage | None:
        for logo_path in self._logo_candidates():
            if not logo_path.exists():
                continue
            try:
                with Image.open(logo_path) as logo:
                    logo.thumbnail((54, 42), Image.Resampling.LANCZOS)
                    self._sidebar_logo = ImageTk.PhotoImage(logo.copy())
                return self._sidebar_logo
            except (OSError, UnidentifiedImageError):
                continue
        return None

    def _apply_window_icon(self) -> None:
        for icon_path in self._logo_candidates():
            if not icon_path.exists():
                continue
            try:
                self._window_icon = tk.PhotoImage(file=str(icon_path))
                self.iconphoto(True, self._window_icon)
                return
            except tk.TclError:
                pass

    def _open_url(self, url: str) -> None:
        try:
            if os.name == "nt":
                os.startfile(url)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", url])
            else:
                subprocess.Popen(["xdg-open", url])
        except OSError:
            messagebox.showinfo(APP_TITLE, url)

    def _show_about(self) -> None:
        messagebox.showinfo(
            f"About {APP_TITLE}",
            f"{APP_TITLE} {__version__}\n\n"
            "A local image and document converter built with Python, "
            "Tkinter, Pillow, pypdf, pdfplumber and python-docx/openpyxl/python-pptx.\n\n"
            "PDF to Office works best on born-digital PDFs. Scanned pages are "
            "embedded as images in Word and added as notes in PowerPoint. "
            "Office to PDF requires LibreOffice.",
        )

    # ------------------------------------------------------------------
    # Mode switching
    # ------------------------------------------------------------------

    def _switch_mode(self, mode: str, *, clear: bool = True) -> None:
        if self.is_converting or mode not in {"images", "documents"}:
            return
        self.mode = mode
        if clear:
            self.selected_files.clear()
            self._file_status.clear()
            self._refresh_file_view()
        self._update_nav()
        if mode == "images":
            self.page_title.configure(text="Image Converter")
            self.page_subtitle.configure(
                text="Convert, resize and batch-process images."
            )
            self.convert_btn.configure(text="Convert images")
        else:
            self.page_title.configure(text="Document Converter")
            self.page_subtitle.configure(
                text="Convert and organise PDF and Office files."
            )
            self.convert_btn.configure(text="Convert documents")
        self._render_settings()
        self.status_lbl.configure(text="Ready.")
        self._save_settings()

    def _update_nav(self) -> None:
        c = self.colors
        for button, mode in (
            (self.nav_images, "images"),
            (self.nav_documents, "documents"),
        ):
            if self.mode == mode:
                button.configure(
                    bg=c["accent_soft"],
                    fg=c["text"],
                    activebackground=c["accent_soft"],
                    activeforeground=c["text"],
                )
            else:
                button.configure(
                    bg=c["sidebar"],
                    fg=c["muted"],
                    activebackground=c["surface"],
                    activeforeground=c["text"],
                )

    # ------------------------------------------------------------------
    # Settings panels
    # ------------------------------------------------------------------

    def _render_settings(self) -> None:
        for child in self.settings_content.winfo_children():
            child.destroy()
        if self.mode == "images":
            self._render_image_settings()
        else:
            self._render_document_settings()
        if hasattr(self, "settings_panel"):
            self.settings_panel.fit_to_content()

    def _render_image_settings(self) -> None:
        c = self.colors
        frame = ttk.Frame(self.settings_content, style="Card.TFrame")
        frame.pack(fill="x")
        frame.columnconfigure(3, weight=1)

        ttk.Label(frame, text="Image settings", style="Section.TLabel").grid(
            row=0, column=0, columnspan=5, sticky="w", pady=(0, 7)
        )

        ttk.Label(frame, text="Convert to", style="Body.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 7)
        )
        self.format_combo = ttk.Combobox(
            frame,
            textvariable=self.image_format,
            values=IMAGE_FORMATS,
            width=9,
            state="readonly",
        )
        self.format_combo.grid(row=1, column=1, sticky="w")

        ttk.Label(frame, text="Quality", style="Body.TLabel").grid(
            row=1, column=2, sticky="w", padx=(18, 7)
        )
        self.quality_scale = AccentScale(
            frame,
            from_=30,
            to=100,
            variable=self.image_quality,
            command=self._sync_image_quality,
            width=170,
            background=c["card"],
            track=c["track"],
            accent=c["accent"],
        )
        self.quality_scale.grid(row=1, column=3, sticky="ew")
        self.quality_value_lbl = ttk.Label(
            frame, text=str(int(self.image_quality.get())), style="Body.TLabel"
        )
        self.quality_value_lbl.grid(row=1, column=4, sticky="e", padx=(7, 0))

        self.keep_name_check = ttk.Checkbutton(
            frame,
            text="Keep original filename",
            variable=self.keep_name,
        )
        self.keep_name_check.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.strip_metadata_check = ttk.Checkbutton(
            frame,
            text="Strip metadata",
            variable=self.strip_metadata,
        )
        self.strip_metadata_check.grid(
            row=2, column=2, columnspan=2, sticky="w", pady=(8, 0)
        )

        self.resize_check = ttk.Checkbutton(
            frame,
            text="Resize",
            variable=self.resize_enabled,
            command=self._sync_resize_state,
        )
        self.resize_check.grid(row=3, column=0, sticky="w", pady=(8, 0))
        self.max_dim_spin = ttk.Spinbox(
            frame,
            from_=0,
            to=20000,
            increment=100,
            width=7,
            textvariable=self.max_dimension,
        )
        self.max_dim_spin.grid(row=3, column=1, sticky="w", pady=(8, 0))
        ttk.Label(frame, text="px max", style="Hint.TLabel").grid(
            row=3, column=2, sticky="w", pady=(8, 0)
        )
        self._sync_resize_state()

        bg_frame = tk.Frame(frame, bg=c["card"])
        bg_frame.grid(row=4, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        ttk.Label(bg_frame, text="Transparency background", style="Body.TLabel").pack(
            side="left"
        )
        self.bg_swatch = tk.Label(
            bg_frame,
            width=2,
            bg=self._safe_color(self.background_color.get()),
            bd=0,
            highlightthickness=1,
            highlightbackground=c["border"],
        )
        self.bg_swatch.pack(side="left", padx=(8, 5))
        self.background_entry = ttk.Entry(
            bg_frame,
            textvariable=self.background_color,
            width=10,
        )
        self.background_entry.pack(side="left")
        self.background_entry.bind("<KeyRelease>", self._update_bg_swatch)
        ttk.Button(
            bg_frame,
            text="Pick",
            style="Small.TButton",
            command=self._pick_background,
        ).pack(side="left", padx=(5, 0))

        overwrite_row = tk.Frame(frame, bg=c["card"])
        overwrite_row.grid(row=5, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        ttk.Label(overwrite_row, text="If a file exists", style="Body.TLabel").pack(
            side="left"
        )
        self.overwrite_combo = ttk.Combobox(
            overwrite_row,
            textvariable=self.overwrite,
            values=list(OVERWRITE_POLICIES),
            state="readonly",
            width=13,
        )
        self.overwrite_combo.pack(side="left", padx=(8, 0))

        ttk.Label(
            frame,
            text=(
                "PDF target combines all selected images into one PDF. "
                "JPEG/BMP output uses the background colour for transparency."
            ),
            style="Hint.TLabel",
            wraplength=380,
        ).grid(row=6, column=0, columnspan=5, sticky="w", pady=(9, 0))

    def _render_document_settings(self) -> None:
        c = self.colors
        key = self._current_doc_key()
        if key != self._last_doc_key:
            self.page_ranges[self._last_doc_key] = self.page_range.get()
            self.page_range.set(self.page_ranges.get(key, ""))
            self._last_doc_key = key
        frame = ttk.Frame(self.settings_content, style="Card.TFrame")
        frame.pack(fill="x")
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(2, weight=1)

        ttk.Label(frame, text="Document tool", style="Section.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 7)
        )
        self.doc_menu_button = tk.Menubutton(
            frame,
            textvariable=self._tool_button_text,
            anchor="w",
            bg=c["input"],
            fg=c["text"],
            activebackground=c["surface_alt"],
            activeforeground=c["text"],
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=c["border"],
            highlightcolor=c["accent"],
            padx=10,
            pady=7,
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        self.doc_menu_button.grid(row=1, column=0, columnspan=4, sticky="ew")
        self.tool_menu = tk.Menu(
            self.doc_menu_button,
            tearoff=False,
            bg=c["surface"],
            fg=c["text"],
            activebackground=c["accent"],
            activeforeground=c["accent_text"],
            disabledforeground=c["subtle"],
            bd=0,
            relief="flat",
            activeborderwidth=0,
            font=("Segoe UI", 9),
        )
        for group_name, group_keys in DOC_GROUPS:
            self.tool_menu.add_command(
                label=group_name,
                state="disabled",
                font=("Segoe UI Semibold", 8),
            )
            for tool_key in group_keys:
                self.tool_menu.add_command(
                    label=DOC_LABELS[tool_key],
                    command=lambda key=tool_key: self._select_doc_tool(key),
                )
            self.tool_menu.add_separator()
        self.doc_menu_button.configure(menu=self.tool_menu)

        ttk.Label(
            frame,
            text=DOC_DESCRIPTIONS.get(key, ""),
            style="Muted.TLabel",
            wraplength=380,
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(6, 4))

        row = 3
        if key in PDF_PAGE_TOOLS:
            label = {
                "extract_pages": "Pages to extract",
                "rotate_pdf": "Pages to rotate",
            }.get(key, "Pages")
            ttk.Label(frame, text=label, style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Entry(frame, textvariable=self.page_range, width=24).grid(
                row=row, column=1, sticky="w", pady=(5, 0)
            )
            hint = "Blank = all pages. Examples: 1-3, 5, 8-10"
            if key == "extract_pages":
                hint = "Blank = all pages in one PDF. Example: 2-6, 9"
            elif key == "rotate_pdf":
                hint = "Blank = rotate every page. Example: 1, 3-5"
            ttk.Label(
                frame, text=hint, style="Hint.TLabel", wraplength=210
            ).grid(
                row=row, column=2, columnspan=2, sticky="w", padx=(8, 0), pady=(5, 0)
            )
            row += 1

        if key == "split_pdf":
            split_key = SPLIT_KEYS.get(self.split_mode.get(), "page")
            ttk.Label(frame, text="Split by", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            split_combo = ttk.Combobox(
                frame,
                textvariable=self.split_mode,
                values=SPLIT_LABELS,
                state="readonly",
                width=20,
            )
            split_combo.grid(row=row, column=1, sticky="w", pady=(5, 0))
            split_combo.bind(
                "<<ComboboxSelected>>",
                lambda _event: self.after_idle(self._render_settings),
            )
            row += 1
            if split_key == "every_n":
                ttk.Label(frame, text="Pages per file", style="Body.TLabel").grid(
                    row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
                )
                ttk.Spinbox(
                    frame,
                    from_=1,
                    to=999,
                    increment=1,
                    width=7,
                    textvariable=self.split_every,
                ).grid(row=row, column=1, sticky="w", pady=(5, 0))
                ttk.Label(
                    frame,
                    text="Each output gets this many consecutive pages.",
                    style="Hint.TLabel",
                    wraplength=210,
                ).grid(
                    row=row, column=2, columnspan=2, sticky="w",
                    padx=(8, 0), pady=(5, 0),
                )
                row += 1
            elif split_key == "ranges":
                ttk.Label(frame, text="Ranges", style="Body.TLabel").grid(
                    row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
                )
                ttk.Entry(frame, textvariable=self.page_range, width=24).grid(
                    row=row, column=1, sticky="w", pady=(5, 0)
                )
                ttk.Label(
                    frame,
                    text="Each comma group becomes its own PDF. Example: 1-3, 4-6",
                    style="Hint.TLabel",
                    wraplength=210,
                ).grid(
                    row=row, column=2, columnspan=2, sticky="w",
                    padx=(8, 0), pady=(5, 0),
                )
                row += 1
            else:
                ttk.Label(
                    frame,
                    text="Every page becomes a separate PDF.",
                    style="Hint.TLabel",
                ).grid(
                    row=row, column=0, columnspan=4, sticky="w", pady=(5, 0)
                )
                row += 1

        if key == "pdf_to_images":
            ttk.Label(frame, text="Image format", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Combobox(
                frame,
                textvariable=self.pdf_image_format,
                values=PDF_IMAGE_FORMATS,
                state="readonly",
                width=9,
            ).grid(row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Label(frame, text="DPI", style="Body.TLabel").grid(
                row=row, column=2, sticky="w", padx=(18, 7), pady=(5, 0)
            )
            ttk.Spinbox(
                frame,
                from_=72,
                to=600,
                increment=25,
                width=7,
                textvariable=self.pdf_dpi,
            ).grid(row=row, column=3, sticky="w", pady=(5, 0))
            row += 1
            quality_row = tk.Frame(frame, bg=c["card"])
            quality_row.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(5, 0))
            ttk.Label(quality_row, text="JPEG/WebP quality", style="Body.TLabel").pack(
                side="left"
            )
            self.doc_quality_scale = AccentScale(
                quality_row,
                from_=30,
                to=100,
                variable=self.pdf_quality,
                command=self._sync_doc_quality,
                width=170,
                background=c["card"],
                track=c["track"],
                accent=c["accent"],
            )
            self.doc_quality_scale.pack(side="left", padx=(8, 7))
            self.doc_quality_value_lbl = ttk.Label(
                quality_row,
                text=str(int(self.pdf_quality.get())),
                style="Body.TLabel",
            )
            self.doc_quality_value_lbl.pack(side="left")
            row += 1
        elif key == "pdf_to_pptx":
            ttk.Label(frame, text="Slide DPI", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Spinbox(
                frame,
                from_=72,
                to=400,
                increment=25,
                width=7,
                textvariable=self.pdf_dpi,
            ).grid(row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Checkbutton(
                frame,
                text="Add page text to speaker notes",
                variable=self.add_notes,
            ).grid(row=row, column=2, columnspan=2, sticky="w", pady=(5, 0))
            row += 1
        elif key == "pdf_to_xlsx":
            ttk.Checkbutton(
                frame,
                text="One worksheet per detected table",
                variable=self.one_sheet_per_table,
            ).grid(row=row, column=0, columnspan=4, sticky="w", pady=(5, 0))
            row += 1
        elif key == "rotate_pdf":
            ttk.Label(frame, text="Angle", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Combobox(
                frame,
                textvariable=self.rotate_angle,
                values=ROTATION_ANGLES,
                state="readonly",
                width=7,
            ).grid(row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Label(
                frame,
                text="clockwise",
                style="Hint.TLabel",
            ).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=(5, 0))
            row += 1
        elif key == "compress_pdf":
            ttk.Label(frame, text="Mode", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Combobox(
                frame,
                textvariable=self.compression_mode,
                values=COMPRESSION_MODES,
                state="readonly",
                width=24,
            ).grid(row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Label(frame, text="Raster DPI", style="Body.TLabel").grid(
                row=row, column=2, sticky="w", padx=(18, 7), pady=(5, 0)
            )
            ttk.Spinbox(
                frame,
                from_=72,
                to=300,
                increment=10,
                width=7,
                textvariable=self.compress_dpi,
            ).grid(row=row, column=3, sticky="w", pady=(5, 0))
            row += 1
            quality_row = tk.Frame(frame, bg=c["card"])
            quality_row.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(5, 0))
            ttk.Label(quality_row, text="Raster JPEG quality", style="Body.TLabel").pack(
                side="left"
            )
            self.doc_quality_scale = AccentScale(
                quality_row,
                from_=30,
                to=95,
                variable=self.compress_quality,
                command=self._sync_doc_quality,
                width=170,
                background=c["card"],
                track=c["track"],
                accent=c["accent"],
            )
            self.doc_quality_scale.pack(side="left", padx=(8, 7))
            self.doc_quality_value_lbl = ttk.Label(
                quality_row,
                text=str(int(self.compress_quality.get())),
                style="Body.TLabel",
            )
            self.doc_quality_value_lbl.pack(side="left")
            row += 1
        elif key in {"protect_pdf", "unlock_pdf"}:
            ttk.Label(
                frame,
                text="Password" if key == "protect_pdf" else "Password (optional)",
                style="Body.TLabel",
            ).grid(row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0))
            ttk.Entry(
                frame,
                textvariable=self.password,
                show="•",
                width=26,
            ).grid(row=row, column=1, columnspan=2, sticky="w", pady=(5, 0))
            row += 1
        elif key == "images_to_pdf":
            ttk.Label(frame, text="Page size", style="Body.TLabel").grid(
                row=row, column=0, sticky="w", padx=(0, 7), pady=(5, 0)
            )
            ttk.Combobox(
                frame,
                textvariable=self.pdf_page_size,
                values=PAGE_SIZES,
                state="readonly",
                width=12,
            ).grid(row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Label(frame, text="Margin (px)", style="Body.TLabel").grid(
                row=row, column=2, sticky="w", padx=(18, 7), pady=(5, 0)
            )
            ttk.Spinbox(
                frame,
                from_=0,
                to=300,
                increment=10,
                width=7,
                textvariable=self.pdf_margin,
            ).grid(row=row, column=3, sticky="w", pady=(5, 0))
            row += 1
        elif key == "office_to_pdf":
            soffice = find_libreoffice()
            if soffice is None:
                status_text = "LibreOffice not found. Install it to use this tool."
            else:
                status_text = f"LibreOffice detected: {soffice}"
            status_row = tk.Frame(frame, bg=c["card"])
            status_row.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(5, 0))
            ttk.Label(
                status_row,
                text=status_text,
                style="Hint.TLabel",
                wraplength=260,
            ).pack(side="left")
            ttk.Button(
                status_row,
                text="Get LibreOffice",
                style="Small.TButton",
                command=lambda: self._open_url(
                    "https://www.libreoffice.org/download/"
                ),
            ).pack(side="right")
            row += 1

        overwrite_row = tk.Frame(frame, bg=c["card"])
        overwrite_row.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        ttk.Label(overwrite_row, text="If a file exists", style="Body.TLabel").pack(
            side="left"
        )
        self.overwrite_combo = ttk.Combobox(
            overwrite_row,
            textvariable=self.overwrite,
            values=list(OVERWRITE_POLICIES),
            state="readonly",
            width=13,
        )
        self.overwrite_combo.pack(side="left", padx=(8, 0))
        row += 1

        notes = {
            "pdf_to_docx": (
                "Headings, text and tables are preserved where possible. "
                "Scanned pages are embedded as page images."
            ),
            "pdf_to_xlsx": (
                "Table detection works best on ruled, born-digital tables. "
                "Text-only pages become a single column."
            ),
            "pdf_to_pptx": (
                "Each page becomes a slide image. Speaker notes keep the text "
                "searchable and editable."
            ),
            "pdf_to_images": "Pages render at the selected DPI. Higher DPI means larger files.",
            "pdf_to_txt": "Only selectable text is extracted; scanned PDFs need OCR.",
            "merge_pdfs": "Files merge in the order shown. Use ↑/↓ to reorder.",
            "split_pdf": "Split keeps every selected page at full quality.",
            "extract_pages": "Extract keeps the selected pages together in one PDF.",
            "rotate_pdf": "Only the selected pages are rotated; every page is kept.",
            "compress_pdf": "Lossless optimises the PDF structure. Strong rasterises pages.",
            "protect_pdf": "Uses AES-256 encryption. Keep your password safe.",
            "unlock_pdf": "Use only on PDFs you own. Leave the password blank if none is set.",
            "images_to_pdf": "Images are placed in the selected order with optional margins.",
            "office_to_pdf": "Requires LibreOffice. Word, Excel and PowerPoint files are supported.",
        }
        ttk.Label(
            frame,
            text=notes.get(key, ""),
            style="Hint.TLabel",
            wraplength=380,
        ).grid(row=row, column=0, columnspan=4, sticky="w", pady=(9, 0))

    def _select_doc_tool(self, key: str) -> None:
        if key not in DOC_LABELS:
            return
        self.doc_operation.set(DOC_LABELS[key])
        if hasattr(self, "_tool_button_text"):
            self._tool_button_text.set(f"{DOC_LABELS[key]}   ▾")
        self._on_doc_operation_change()

    def _on_doc_operation_change(self, _event=None) -> None:
        self._render_settings()
        self._save_settings()

    def _current_doc_key(self) -> str:
        return DOC_KEYS.get(self.doc_operation.get(), "pdf_to_docx")

    def _sync_image_quality(self, value: str) -> None:
        if hasattr(self, "quality_value_lbl") and self.quality_value_lbl.winfo_exists():
            self.quality_value_lbl.configure(text=str(int(float(value))))

    def _sync_doc_quality(self, value: str) -> None:
        if (
            hasattr(self, "doc_quality_value_lbl")
            and self.doc_quality_value_lbl.winfo_exists()
        ):
            self.doc_quality_value_lbl.configure(text=str(int(float(value))))

    def _sync_resize_state(self) -> None:
        if hasattr(self, "max_dim_spin") and self.max_dim_spin.winfo_exists():
            self.max_dim_spin.configure(
                state="normal" if self.resize_enabled.get() else "disabled"
            )

    def _safe_color(self, value: str) -> str:
        try:
            self.winfo_rgb(value)
            return value
        except tk.TclError:
            return "#ffffff"

    def _update_bg_swatch(self, _event=None) -> None:
        if hasattr(self, "bg_swatch") and self.bg_swatch.winfo_exists():
            self.bg_swatch.configure(bg=self._safe_color(self.background_color.get()))

    def _pick_background(self) -> None:
        _rgb, value = colorchooser.askcolor(
            color=self._safe_color(self.background_color.get()),
            title="Choose background colour",
        )
        if value:
            self.background_color.set(value)
            self._update_bg_swatch()

    # ------------------------------------------------------------------
    # File management
    # ------------------------------------------------------------------

    def _supported_extensions(self) -> set[str]:
        return IMAGE_EXTENSIONS if self.mode == "images" else DOCUMENT_EXTENSIONS

    def _filetypes(self) -> list[tuple[str, str]]:
        if self.mode == "images":
            return [
                (
                    "Image files",
                    "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.gif *.ico",
                ),
                ("All files", "*.*"),
            ]
        return [
            (
                "Documents and images",
                "*.pdf *.doc *.docx *.xls *.xlsx *.ppt *.pptx *.odt *.ods *.odp "
                "*.rtf *.txt *.csv *.html *.htm *.png *.jpg *.jpeg *.webp *.bmp "
                "*.tif *.tiff *.gif *.ico",
            ),
            ("PDF files", "*.pdf"),
            (
                "Office files",
                "*.doc *.docx *.xls *.xlsx *.ppt *.pptx *.odt *.ods *.odp *.rtf",
            ),
            ("Image files", "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.gif *.ico"),
            ("All files", "*.*"),
        ]

    def add_files(self) -> None:
        if self.is_converting:
            return
        raw = filedialog.askopenfilenames(
            title="Choose files",
            filetypes=self._filetypes(),
        )
        if raw:
            self._add_paths([Path(path) for path in raw])

    def add_folder(self) -> None:
        if self.is_converting:
            return
        chosen = filedialog.askdirectory(title="Choose a folder")
        if not chosen:
            return
        recursive = messagebox.askyesno(
            "Add folder",
            "Include files inside subfolders?",
        )
        root = Path(chosen)
        try:
            iterator = root.rglob("*") if recursive else root.glob("*")
            paths = sorted(
                (
                    path
                    for path in iterator
                    if path.is_file()
                    and path.suffix.lower() in self._supported_extensions()
                ),
                key=lambda path: str(path).lower(),
            )
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Could not read folder:\n{exc}")
            return
        if not paths:
            messagebox.showinfo(
                APP_TITLE,
                "No supported files were found in that folder.",
            )
            return
        self._add_paths(paths)

    def _add_paths(self, paths: Iterable[Path]) -> None:
        added: list[Path] = []
        seen = {path.resolve() for path in self.selected_files}
        for raw_path in paths:
            path = Path(raw_path)
            if not path.is_file():
                continue
            if path.suffix.lower() not in self._supported_extensions():
                continue
            try:
                key = path.resolve()
            except OSError:
                key = path
            if key in seen:
                continue
            seen.add(key)
            self.selected_files.append(path)
            self._file_status[path] = ("Ready", "")
            added.append(path)
        if not added:
            messagebox.showinfo(APP_TITLE, "No supported files were added.")
            return
        self._refresh_file_view(select_paths=added)
        self.status_lbl.configure(text=f"Added {len(added)} file(s).")

    def _refresh_file_view(self, select_paths: Iterable[Path] | None = None) -> None:
        self.file_tree.delete(*self.file_tree.get_children())
        self._iid_to_path.clear()
        self._path_to_iid.clear()
        for index, path in enumerate(self.selected_files):
            status_text, _detail = self._file_status.get(path, ("Ready", ""))
            iid = str(index)
            self.file_tree.insert(
                "",
                "end",
                iid=iid,
                values=(
                    path.name,
                    path.suffix.upper().lstrip(".") or "FILE",
                    self._human_size(path.stat().st_size) if path.exists() else "—",
                    status_text,
                ),
                tags=(self._status_tag(status_text),),
            )
            self._iid_to_path[iid] = path
            self._path_to_iid[path] = iid

        if select_paths:
            iids = [
                self._path_to_iid[path]
                for path in select_paths
                if path in self._path_to_iid
            ]
            if iids:
                self.file_tree.selection_set(iids)
                self.file_tree.focus(iids[0])
                self.file_tree.see(iids[0])

        count = len(self.selected_files)
        self.file_count_lbl.configure(
            text=(f"{count} file" if count == 1 else f"{count} files") if count else "No files"
        )
        if count:
            self.empty_hint.grid_remove()
        else:
            self.empty_hint.grid()
            self._clear_preview()
        self._on_file_select()

    def _status_tag(self, status_text: str) -> str:
        return {
            "Done": "done",
            "Failed": "failed",
            "Working": "converting",
            "Skipped": "skipped",
        }.get(status_text, "")

    def _remove_selected(self) -> None:
        if self.is_converting:
            return
        selected = set(self.file_tree.selection())
        if not selected:
            return
        paths = {self._iid_to_path[iid] for iid in selected if iid in self._iid_to_path}
        self.selected_files = [path for path in self.selected_files if path not in paths]
        for path in paths:
            self._file_status.pop(path, None)
        self._refresh_file_view()
        self.status_lbl.configure(text="Removed selected file(s).")

    def _clear_files(self) -> None:
        if self.is_converting:
            return
        self.selected_files.clear()
        self._file_status.clear()
        self._refresh_file_view()
        self.status_lbl.configure(text="Selection cleared.")

    def _move_selected(self, direction: int) -> None:
        if self.is_converting:
            return
        selected_iids = set(self.file_tree.selection())
        if not selected_iids:
            return
        selected_paths = [
            self._iid_to_path[iid]
            for iid in selected_iids
            if iid in self._iid_to_path
        ]
        selected_indexes = {
            index
            for index, path in enumerate(self.selected_files)
            if path in selected_paths
        }
        if not selected_indexes:
            return
        files = list(self.selected_files)
        if direction < 0:
            for index in range(1, len(files)):
                if index in selected_indexes and (index - 1) not in selected_indexes:
                    files[index - 1], files[index] = files[index], files[index - 1]
                    selected_indexes.remove(index)
                    selected_indexes.add(index - 1)
        else:
            for index in range(len(files) - 2, -1, -1):
                if index in selected_indexes and (index + 1) not in selected_indexes:
                    files[index + 1], files[index] = files[index], files[index + 1]
                    selected_indexes.remove(index)
                    selected_indexes.add(index + 1)
        self.selected_files = files
        self._refresh_file_view(select_paths=selected_paths)

    @staticmethod
    def _human_size(size: int) -> str:
        value = float(size)
        for unit in ("B", "KB", "MB", "GB", "TB"):
            if value < 1024 or unit == "TB":
                if unit == "B":
                    return f"{int(value)} B"
                return f"{value:.1f} {unit}"
            value /= 1024
        return f"{value:.1f} TB"

    # ------------------------------------------------------------------
    # Preview
    # ------------------------------------------------------------------

    def _on_file_select(self, _event=None) -> None:
        selection = self.file_tree.selection()
        if not selection:
            self._clear_preview()
            return
        path = self._iid_to_path.get(selection[0])
        if path is not None:
            self._show_preview(path)

    def _clear_preview(self) -> None:
        self._preview_path = None
        self._preview_image = None
        self.preview_label.configure(
            image="",
            text="Select a file",
            fg=self.colors["muted"],
            font=("Segoe UI", 9),
        )
        self.preview_name.configure(text="Nothing selected")
        self.preview_meta.configure(text="A thumbnail appears here.")
        self.preview_open_btn.configure(state="disabled")

    def _show_preview(self, path: Path) -> None:
        self._preview_path = path
        self.preview_open_btn.configure(state="normal")
        suffix = path.suffix.lower()
        self.preview_name.configure(text=path.name)
        try:
            if suffix in IMAGE_EXTENSIONS:
                with Image.open(path) as opened:
                    opened.seek(0)
                    image = ImageOps.exif_transpose(opened)
                    image = image.copy() if image is not None else opened.copy()
                image.thumbnail((270, 180), Image.Resampling.LANCZOS)
                self._preview_image = ImageTk.PhotoImage(image)
                self.preview_label.configure(
                    image=self._preview_image,
                    text="",
                    fg=self.colors["text"],
                    font=("Segoe UI", 9),
                )
                self.preview_meta.configure(
                    text=(
                        f"{image.width} × {image.height} px · {image.mode} · "
                        f"{self._human_size(path.stat().st_size)}"
                    )
                )
                image.close()
                return
            if suffix == ".pdf":
                image, pages, (width, height) = render_pdf_preview(path, (270, 180))
                try:
                    self._preview_image = ImageTk.PhotoImage(image)
                    self.preview_label.configure(
                        image=self._preview_image,
                        text="",
                        fg=self.colors["text"],
                        font=("Segoe UI", 9),
                    )
                    self.preview_meta.configure(
                        text=(
                            f"{pages} page(s) · {width:.0f} × {height:.0f} pt · "
                            f"{self._human_size(path.stat().st_size)}"
                        )
                    )
                finally:
                    image.close()
                return
            if suffix in OFFICE_EXTENSIONS:
                detail = self._office_summary(path)
                self.preview_label.configure(
                    image="",
                    text=suffix.upper().lstrip("."),
                    fg=self.colors["accent"],
                    font=("Segoe UI Semibold", 28),
                )
                self.preview_meta.configure(
                    text=f"{detail} · {self._human_size(path.stat().st_size)}"
                )
                return
            self.preview_label.configure(
                image="",
                text=suffix.upper().lstrip(".") or "FILE",
                fg=self.colors["muted"],
                font=("Segoe UI Semibold", 24),
            )
            self.preview_meta.configure(
                text=self._human_size(path.stat().st_size)
            )
        except Exception as exc:
            self._preview_image = None
            self.preview_label.configure(
                image="",
                text="Preview unavailable",
                fg=self.colors["muted"],
                font=("Segoe UI", 9),
            )
            self.preview_meta.configure(text=str(exc)[:160])

    def _office_summary(self, path: Path) -> str:
        suffix = path.suffix.lower()
        try:
            if suffix == ".docx":
                from docx import Document

                document = Document(path)
                return f"{len(document.paragraphs)} paragraph(s)"
            if suffix == ".xlsx":
                from openpyxl import load_workbook

                workbook = load_workbook(path, read_only=True, data_only=True)
                try:
                    names = workbook.sheetnames
                finally:
                    workbook.close()
                preview = ", ".join(names[:3])
                return f"{len(names)} sheet(s) · {preview}"
            if suffix == ".pptx":
                from pptx import Presentation

                presentation = Presentation(path)
                return f"{len(presentation.slides)} slide(s)"
        except Exception:
            pass
        return "Office document"

    def _open_selected_file(self) -> None:
        path = self._preview_path
        if path is None:
            selection = self.file_tree.selection()
            if selection:
                path = self._iid_to_path.get(selection[0])
        if path is None or not path.exists():
            return
        try:
            if os.name == "nt":
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Could not open file:\n{exc}")

    # ------------------------------------------------------------------
    # Output folder
    # ------------------------------------------------------------------

    def _browse_output(self) -> None:
        chosen = filedialog.askdirectory(title="Choose output folder")
        if chosen:
            self.output_dir.set(chosen)
            self._save_settings()

    def _use_source_folder(self) -> None:
        if not self.selected_files:
            messagebox.showinfo(APP_TITLE, "Select a file first.")
            return
        self.output_dir.set(str(self.selected_files[0].parent))
        self._save_settings()

    def _open_output_folder(self) -> None:
        folder = Path(self.output_dir.get()).expanduser()
        try:
            folder.mkdir(parents=True, exist_ok=True)
            if os.name == "nt":
                os.startfile(folder)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Could not open folder:\n{exc}")

    # ------------------------------------------------------------------
    # Conversion
    # ------------------------------------------------------------------

    def _validate_files(self, operation: str) -> bool:
        if self.mode == "images":
            allowed = IMAGE_EXTENSIONS
            label = "image"
        elif operation in PDF_ONLY_TOOLS:
            allowed = PDF_EXTENSIONS
            label = "PDF"
        elif operation == "images_to_pdf":
            allowed = IMAGE_EXTENSIONS
            label = "image"
        elif operation == "office_to_pdf":
            allowed = OFFICE_EXTENSIONS
            label = "Office document"
        else:
            allowed = DOCUMENT_EXTENSIONS
            label = "document"
        invalid = [
            path.name
            for path in self.selected_files
            if path.suffix.lower() not in allowed
        ]
        if invalid:
            shown = ", ".join(invalid[:4])
            extra = f" (+{len(invalid) - 4} more)" if len(invalid) > 4 else ""
            messagebox.showwarning(
                APP_TITLE,
                f"This tool needs {label} files. These are not supported:\n"
                f"{shown}{extra}",
            )
            return False
        return True

    def _overwrite_policy(self) -> str:
        return OVERWRITE_POLICIES.get(self.overwrite.get(), "rename")

    def _start_conversion(self) -> None:
        if self.is_converting:
            return
        if not self.selected_files:
            messagebox.showwarning(APP_TITLE, "Add at least one file first.")
            return
        operation = self._current_doc_key() if self.mode == "documents" else "image"
        if not self._validate_files(operation):
            return
        if self.mode == "documents":
            if operation == "protect_pdf" and not self.password.get():
                messagebox.showwarning(APP_TITLE, "Enter a password to protect the PDF.")
                return
            if operation == "unlock_pdf" and not self.password.get():
                if not messagebox.askyesno(
                    APP_TITLE,
                    "No password entered. Try to unlock without a password?",
                ):
                    return
            if operation == "split_pdf":
                split_key = SPLIT_KEYS.get(self.split_mode.get(), "page")
                if split_key == "ranges" and not self.page_range.get().strip():
                    messagebox.showwarning(
                        APP_TITLE,
                        "Enter page ranges, for example 1-3, 4-6.",
                    )
                    return
                if split_key == "every_n" and int(self.split_every.get()) < 1:
                    messagebox.showwarning(
                        APP_TITLE,
                        "Pages per file must be at least 1.",
                    )
                    return

        output_text = self.output_dir.get().strip()
        if not output_text:
            messagebox.showwarning(APP_TITLE, "Choose an output folder.")
            return
        output_dir = Path(output_text).expanduser()
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Could not create output folder:\n{exc}")
            return

        files = list(self.selected_files)
        options = self._collect_options()
        self._save_settings()

        self.is_converting = True
        self.cancel_event.clear()
        self._job_output_dir = output_dir
        self._job_queue = Queue()
        self._set_busy(True)
        self._reset_statuses()
        self.progress_bar.configure(maximum=1, value=0)
        self.status_lbl.configure(text="Starting...")
        worker = threading.Thread(
            target=self._run_job,
            args=(self.mode, operation, files, output_dir, options),
            daemon=True,
        )
        worker.start()
        self.after(80, self._poll_queue)

    def _collect_options(self) -> dict[str, object]:
        if self.mode == "images":
            return {
                "target": self.image_format.get().upper(),
                "quality": int(self.image_quality.get()),
                "keep_name": bool(self.keep_name.get()),
                "max_dimension": (
                    int(self.max_dimension.get()) if self.resize_enabled.get() else 0
                ),
                "background": self.background_color.get(),
                "strip_metadata": bool(self.strip_metadata.get()),
                "overwrite": self._overwrite_policy(),
            }
        return {
            "overwrite": self._overwrite_policy(),
            "page_range": self.page_range.get(),
            "split_mode": SPLIT_KEYS.get(self.split_mode.get(), "page"),
            "split_every": int(self.split_every.get()),
            "pdf_image_format": self.pdf_image_format.get().upper(),
            "pdf_dpi": int(self.pdf_dpi.get()),
            "pdf_quality": int(self.pdf_quality.get()),
            "add_notes": bool(self.add_notes.get()),
            "one_sheet_per_table": bool(self.one_sheet_per_table.get()),
            "rotate_angle": int(self.rotate_angle.get()),
            "compression_mode": self.compression_mode.get(),
            "compress_dpi": int(self.compress_dpi.get()),
            "compress_quality": int(self.compress_quality.get()),
            "pdf_page_size": self.pdf_page_size.get(),
            "pdf_margin": int(self.pdf_margin.get()),
            "password": self.password.get(),
        }

    def _run_job(
        self,
        mode: str,
        operation: str,
        files: list[Path],
        output_dir: Path,
        options: dict[str, object],
    ) -> None:
        queue = self._job_queue
        if queue is None:
            return

        def progress(event: ProgressEvent) -> None:
            queue.put(("progress", event))

        def cancelled() -> bool:
            return self.cancel_event.is_set()

        try:
            if mode == "images":
                target = str(options.get("target", "JPEG")).upper()
                if target == "PDF":
                    result = images_to_pdf(
                        files,
                        output_dir,
                        page_size="Original",
                        margin=0,
                        quality=int(options.get("quality", 92)),
                        max_dimension=int(options.get("max_dimension", 0)),
                        background=str(options.get("background", "#ffffff")),
                        overwrite=str(options.get("overwrite", "rename")),
                        progress=progress,
                        cancelled=cancelled,
                    )
                else:
                    result = convert_images(
                        files,
                        output_dir,
                        target,
                        quality=int(options.get("quality", 92)),
                        keep_name=bool(options.get("keep_name", True)),
                        max_dimension=int(options.get("max_dimension", 0)),
                        background=str(options.get("background", "#ffffff")),
                        strip_metadata=bool(options.get("strip_metadata", False)),
                        overwrite=str(options.get("overwrite", "rename")),
                        progress=progress,
                        cancelled=cancelled,
                    )
            else:
                result = run_document_operation(
                    operation,
                    files,
                    output_dir,
                    options=options,
                    progress=progress,
                    cancelled=cancelled,
                )
            queue.put(("done", result))
        except ConversionCancelled:
            queue.put(
                (
                    "done",
                    JobResult(
                        cancelled=True,
                        output_dir=output_dir,
                    ),
                )
            )
        except ConversionError as exc:
            queue.put(("error", str(exc)))
        except Exception as exc:
            queue.put(("error", f"Unexpected error: {exc}"))

    def _poll_queue(self) -> None:
        if self._job_queue is None:
            return
        try:
            while True:
                kind, payload = self._job_queue.get_nowait()
                if kind == "progress":
                    self._handle_progress(payload)  # type: ignore[arg-type]
                elif kind == "done":
                    self._finish_job(payload)  # type: ignore[arg-type]
                    return
                elif kind == "error":
                    self._finish_error(str(payload))
                    return
        except Empty:
            pass
        if self.is_converting:
            self.after(80, self._poll_queue)

    def _handle_progress(self, event: ProgressEvent) -> None:
        self.progress_bar.configure(maximum=max(1, event.total), value=event.done)
        if event.message:
            self.status_lbl.configure(text=event.message)
        if event.current is not None and event.status:
            status_text = {
                "converting": "Working",
                "done": "Done",
                "failed": "Failed",
                "skipped": "Skipped",
            }.get(event.status, event.status.title())
            self._file_status[event.current] = (status_text, event.detail)
            self._update_tree_row(event.current, status_text)

    def _update_tree_row(self, path: Path, status_text: str) -> None:
        iid = self._path_to_iid.get(path)
        if iid is None:
            return
        try:
            values = list(self.file_tree.item(iid, "values"))
            if len(values) >= 4:
                values[3] = status_text
                self.file_tree.item(
                    iid,
                    values=values,
                    tags=(self._status_tag(status_text),),
                )
        except tk.TclError:
            pass

    def _reset_statuses(self) -> None:
        for path in self.selected_files:
            self._file_status[path] = ("Ready", "")
            self._update_tree_row(path, "Ready")

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        for button in (
            self.add_btn,
            self.add_folder_btn,
            self.remove_btn,
            self.clear_btn,
            self.move_up_btn,
            self.move_down_btn,
            self.browse_output_btn,
            self.use_source_btn,
            self.open_output_btn,
            self.convert_btn,
        ):
            button.configure(state=state)
        self.output_entry.configure(state=state)
        self.open_when_done_check.configure(state=state)
        self._set_settings_state(self.settings_content, busy)
        self.file_tree.configure(selectmode="none" if busy else "extended")
        if busy:
            self.progress_bar.grid()
            self.cancel_btn.configure(state="normal")
            self.cancel_btn.grid()
        else:
            self.progress_bar.grid_remove()
            self.cancel_btn.grid_remove()

    def _set_settings_state(self, parent: tk.Misc, busy: bool) -> None:
        for child in parent.winfo_children():
            if isinstance(child, AccentScale):
                child.set_enabled(not busy)
            elif isinstance(child, ttk.Combobox):
                child.configure(state="disabled" if busy else "readonly")
            elif isinstance(
                child,
                (
                    ttk.Entry,
                    ttk.Spinbox,
                    ttk.Checkbutton,
                    ttk.Button,
                    tk.Entry,
                    tk.Button,
                ),
            ):
                try:
                    child.configure(state="disabled" if busy else "normal")
                except tk.TclError:
                    pass
            self._set_settings_state(child, busy)

    def _cancel_job(self) -> None:
        if not self.is_converting:
            return
        self.cancel_event.set()
        self.cancel_btn.configure(state="disabled")
        self.status_lbl.configure(text="Cancelling...")

    def _finish_job(self, result: JobResult) -> None:
        self.is_converting = False
        self._job_queue = None
        self._set_busy(False)
        self.progress_bar.configure(value=self.progress_bar.cget("maximum"))
        output_dir = result.output_dir or self._job_output_dir

        for path, message in result.failures:
            self._file_status[path] = ("Failed", message)
            self._update_tree_row(path, "Failed")

        if result.cancelled:
            self.status_lbl.configure(text="Conversion cancelled.")
            return

        if result.failures:
            details = "\n".join(
                f"{path.name}: {message}" for path, message in result.failures[:6]
            )
            extra = "\n..." if len(result.failures) > 6 else ""
            messagebox.showwarning(
                APP_TITLE,
                f"Created {len(result.outputs)} file(s). "
                f"{len(result.failures)} failed:\n\n{details}{extra}",
            )
            self.status_lbl.configure(
                text=f"Done with warnings. Created: {len(result.outputs)}, "
                f"failed: {len(result.failures)}."
            )
        elif result.outputs:
            self.status_lbl.configure(
                text=f"Created {len(result.outputs)} file(s)."
            )
            if self.open_when_done.get():
                self._open_output_folder()
        elif result.messages:
            self.status_lbl.configure(text=result.messages[0])
        else:
            self.status_lbl.configure(text="Nothing was created.")

        self._save_settings()

    def _finish_error(self, message: str) -> None:
        self.is_converting = False
        self._job_queue = None
        self._set_busy(False)
        self.status_lbl.configure(text="Conversion failed.")
        messagebox.showerror(APP_TITLE, message)

    # ------------------------------------------------------------------
    # Settings / lifecycle
    # ------------------------------------------------------------------

    def _collect_settings(self) -> dict[str, object]:
        return {
            "mode": self.mode,
            "output_dir": self.output_dir.get(),
            "image_format": self.image_format.get(),
            "image_quality": int(self.image_quality.get()),
            "keep_name": bool(self.keep_name.get()),
            "strip_metadata": bool(self.strip_metadata.get()),
            "resize_enabled": bool(self.resize_enabled.get()),
            "max_dimension": int(self.max_dimension.get()),
            "background": self.background_color.get(),
            "overwrite": self.overwrite.get(),
            "doc_operation": self._current_doc_key(),
            "page_ranges": {
                **self.page_ranges,
                self._last_doc_key: self.page_range.get(),
            },
            "split_mode": self.split_mode.get(),
            "split_every": int(self.split_every.get()),
            "pdf_image_format": self.pdf_image_format.get(),
            "pdf_dpi": int(self.pdf_dpi.get()),
            "pdf_quality": int(self.pdf_quality.get()),
            "add_notes": bool(self.add_notes.get()),
            "one_sheet_per_table": bool(self.one_sheet_per_table.get()),
            "rotate_angle": self.rotate_angle.get(),
            "compression_mode": self.compression_mode.get(),
            "compress_dpi": int(self.compress_dpi.get()),
            "compress_quality": int(self.compress_quality.get()),
            "pdf_page_size": self.pdf_page_size.get(),
            "pdf_margin": int(self.pdf_margin.get()),
            "open_when_done": bool(self.open_when_done.get()),
        }

    def _save_settings(self) -> None:
        try:
            save_settings(self._collect_settings())
        except Exception:
            pass

    def _bind_shortcuts(self) -> None:
        self.bind("<Control-o>", lambda _event: self.add_files())
        self.bind("<Control-O>", lambda _event: self.add_folder())
        self.bind("<Control-Return>", lambda _event: self._start_conversion())
        self.bind("<Control-l>", lambda _event: self._clear_files())
        self.bind("<Escape>", lambda _event: self._cancel_job())
        self.bind("<F5>", lambda _event: self._on_file_select())

    def _on_close(self) -> None:
        if self.is_converting:
            if not messagebox.askyesno(
                APP_TITLE,
                "A conversion is still running. Cancel it and quit?",
            ):
                return
            self.cancel_event.set()
        self._save_settings()
        self.destroy()


def main() -> None:
    _enable_dpi_awareness()
    app = PixDripApp()
    app.mainloop()
