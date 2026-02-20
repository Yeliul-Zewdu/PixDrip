#!/usr/bin/env python3
"""PixDrip - clean modern image converter."""

from __future__ import annotations

import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

from PIL import Image, ImageTk, UnidentifiedImageError

APP_TITLE = "PixDrip"
DEFAULT_OUTPUT_FORMAT = "JPEG"
SUPPORTED_FORMATS = ["JPEG", "PNG", "WEBP", "BMP", "TIFF", "GIF", "ICO"]
FORMAT_EXTENSIONS = {
    "JPEG": ".jpg",
    "PNG": ".png",
    "WEBP": ".webp",
    "BMP": ".bmp",
    "TIFF": ".tiff",
    "GIF": ".gif",
    "ICO": ".ico",
}


def resource_path(*parts: str) -> Path:
    """Resolve paths for dev mode and PyInstaller onefile bundles."""
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_dir.joinpath(*parts)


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


class PixDripApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("820x560")
        self.minsize(760, 520)
        self.configure(bg="#06090f")
        self.colors = {
            "root": "#06090f",
            "panel": "#0b111a",
            "card": "#0f1722",
            "surface": "#131f2d",
            "input": "#0a121c",
            "text": "#ecf2ff",
            "muted": "#8ea2bf",
            "accent": "#2f7df6",
            "accent_hover": "#1f68d4",
        }

        self.selected_files: list[Path] = []
        self.output_dir = tk.StringVar(value=str(Path.home() / "Pictures" / "PixDrip"))
        self.target_format = tk.StringVar(value=DEFAULT_OUTPUT_FORMAT)
        self.quality = tk.IntVar(value=92)
        self.keep_name = tk.BooleanVar(value=True)
        self.logo_image: ImageTk.PhotoImage | None = None
        self.window_icon: tk.PhotoImage | None = None

        self._configure_style()
        self._build_ui()
        self._apply_window_icon()

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("Panel.TFrame", background=self.colors["panel"])
        style.configure("Card.TFrame", background=self.colors["card"])
        style.configure("Surface.TFrame", background=self.colors["surface"])

        style.configure(
            "Header.TLabel",
            font=("Segoe UI", 24, "bold"),
            foreground=self.colors["text"],
            background=self.colors["root"],
        )
        style.configure(
            "SubHeader.TLabel",
            font=("Segoe UI", 10),
            foreground=self.colors["muted"],
            background=self.colors["root"],
        )
        style.configure(
            "Body.TLabel",
            font=("Segoe UI", 10),
            foreground=self.colors["text"],
            background=self.colors["card"],
        )
        style.configure(
            "BodyOnSurface.TLabel",
            font=("Segoe UI", 10),
            foreground=self.colors["text"],
            background=self.colors["surface"],
        )

        style.configure(
            "TButton",
            font=("Segoe UI", 10, "bold"),
            padding=(14, 8),
            foreground=self.colors["text"],
            background=self.colors["accent"],
            borderwidth=0,
            focusthickness=2,
            focuscolor=self.colors["accent_hover"],
        )
        style.map("TButton", background=[("active", self.colors["accent_hover"])])

        style.configure(
            "Secondary.TButton",
            foreground="#c4d4ea",
            background="#223245",
        )
        style.map("Secondary.TButton", background=[("active", "#2a3e55")])

        style.configure("TCheckbutton", background=self.colors["card"], foreground=self.colors["text"])
        style.configure("Surface.TCheckbutton", background=self.colors["surface"], foreground=self.colors["text"])
        style.configure(
            "TCombobox",
            fieldbackground=self.colors["input"],
            background=self.colors["input"],
            foreground=self.colors["text"],
            arrowcolor="#b7c9e0",
            bordercolor="#324860",
            lightcolor=self.colors["input"],
            darkcolor=self.colors["input"],
        )

        style.configure(
            "Horizontal.TScale",
            background=self.colors["card"],
            troughcolor="#1d3148",
        )

    def _build_ui(self) -> None:
        root = tk.Frame(self, bg=self.colors["root"], padx=18, pady=18)
        root.pack(fill="both", expand=True)

        header = tk.Frame(root, bg=self.colors["root"])
        header.pack(fill="x", pady=(0, 16))

        ttk.Label(header, text="PixDrip", style="Header.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Fast image format conversion with a clean modern interface.",
            style="SubHeader.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        logo_panel = RoundedPanel(
            header,
            outer_bg=self.colors["root"],
            fill_color=self.colors["surface"],
            radius=16,
            padding=8,
            width=150,
            height=84,
        )
        logo_panel.grid(row=0, column=1, rowspan=2, sticky="e")
        logo_panel.grid_propagate(False)
        self._render_logo(logo_panel.content)

        header.columnconfigure(0, weight=1)

        card_panel = RoundedPanel(
            root,
            outer_bg=self.colors["root"],
            fill_color=self.colors["card"],
            radius=22,
            padding=16,
        )
        card_panel.pack(fill="both", expand=True)
        card = card_panel.content

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.pack(fill="x")
        ttk.Button(actions, text="Select Images", command=self.select_files).pack(side="left")
        ttk.Button(actions, text="Clear", style="Secondary.TButton", command=self.clear_files).pack(side="left", padx=8)

        self.file_count_lbl = ttk.Label(actions, text="No files selected", style="Body.TLabel")
        self.file_count_lbl.pack(side="right")

        file_panel = RoundedPanel(
            card,
            outer_bg=self.colors["card"],
            fill_color=self.colors["surface"],
            radius=16,
            padding=10,
            height=230,
        )
        file_panel.pack(fill="both", expand=True, pady=(12, 12))
        file_wrap = file_panel.content

        self.file_list = tk.Listbox(
            file_wrap,
            bg=self.colors["input"],
            fg="#d9e7fa",
            highlightthickness=0,
            activestyle="none",
            relief="flat",
            selectbackground=self.colors["accent_hover"],
            selectforeground=self.colors["text"],
            font=("Segoe UI", 10),
        )
        scrollbar = ttk.Scrollbar(file_wrap, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scrollbar.set)

        self.file_list.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        options_panel = RoundedPanel(
            card,
            outer_bg=self.colors["card"],
            fill_color=self.colors["surface"],
            radius=16,
            padding=12,
            height=132,
        )
        options_panel.pack(fill="x", pady=(0, 8))
        options = ttk.Frame(options_panel.content, style="Surface.TFrame")
        options.pack(fill="both", expand=True)

        ttk.Label(options, text="Convert to", style="BodyOnSurface.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Combobox(
            options,
            textvariable=self.target_format,
            values=SUPPORTED_FORMATS,
            width=10,
            state="readonly",
        ).grid(row=0, column=1, sticky="w")

        ttk.Label(options, text="JPEG/WebP quality", style="BodyOnSurface.TLabel").grid(row=0, column=2, sticky="w", padx=(20, 8))
        ttk.Scale(options, from_=30, to=100, variable=self.quality, orient="horizontal").grid(
            row=0, column=3, sticky="ew"
        )
        self.quality_lbl = ttk.Label(options, text="92", style="BodyOnSurface.TLabel")
        self.quality_lbl.grid(row=0, column=4, padx=(8, 0))
        self.quality.trace_add("write", self._sync_quality_label)

        ttk.Checkbutton(
            options,
            text="Keep original filename",
            variable=self.keep_name,
            style="Surface.TCheckbutton",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

        ttk.Label(options, text="Output folder", style="BodyOnSurface.TLabel").grid(row=1, column=2, sticky="w", pady=(8, 0), padx=(20, 8))
        folder_entry = tk.Entry(
            options,
            textvariable=self.output_dir,
            bg=self.colors["input"],
            fg=self.colors["text"],
            relief="flat",
            insertbackground=self.colors["text"],
            highlightthickness=1,
            highlightbackground="#2c4158",
            highlightcolor=self.colors["accent"],
            bd=0,
        )
        folder_entry.grid(row=1, column=3, sticky="ew", pady=(8, 0))

        ttk.Button(options, text="Browse", style="Secondary.TButton", command=self.select_output_dir).grid(
            row=1, column=4, padx=(8, 0), pady=(8, 0)
        )

        options.columnconfigure(3, weight=1)

        footer = ttk.Frame(card, style="Card.TFrame")
        footer.pack(fill="x")
        ttk.Button(footer, text="Convert Images", command=self.convert_images).pack(side="right")

        self.status_lbl = ttk.Label(
            footer,
            text="Ready.",
            style="Body.TLabel",
        )
        self.status_lbl.pack(side="left")

    def _sync_quality_label(self, *_) -> None:
        self.quality_lbl.configure(text=str(int(self.quality.get())))

    def _logo_candidates(self) -> list[Path]:
        return [
            resource_path("assets", "logo.png"),
            resource_path("assets", "Ylogo.png"),
            Path.cwd() / "assets" / "logo.png",
            Path.cwd() / "assets" / "Ylogo.png",
        ]

    def _apply_window_icon(self) -> None:
        for icon_path in self._logo_candidates():
            if not icon_path.exists():
                continue
            try:
                self.window_icon = tk.PhotoImage(file=str(icon_path))
                self.iconphoto(True, self.window_icon)
                return
            except tk.TclError:
                pass

    def _render_logo(self, parent: tk.Frame) -> None:
        for child in parent.winfo_children():
            child.destroy()

        for logo_path in self._logo_candidates():
            if not logo_path.exists():
                continue
            try:
                with Image.open(logo_path) as logo:
                    logo.thumbnail((126, 66), Image.Resampling.LANCZOS)
                    self.logo_image = ImageTk.PhotoImage(logo.copy())
                tk.Label(parent, image=self.logo_image, bg=self.colors["surface"]).pack(
                    fill="both",
                    expand=True,
                )
                return
            except (OSError, UnidentifiedImageError):
                continue

        tk.Label(
            parent,
            text="LOGO\nPLACEHOLDER",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            font=("Segoe UI", 9, "bold"),
            anchor="center",
            justify="center",
        ).pack(fill="both", expand=True)

    def select_files(self) -> None:
        raw = filedialog.askopenfilenames(
            title="Choose images",
            filetypes=[
                (
                    "Image files",
                    "*.png *.jpg *.jpeg *.webp *.bmp *.tiff *.tif *.gif *.ico",
                ),
                ("All files", "*.*"),
            ],
        )
        if not raw:
            return

        self.selected_files = [Path(path) for path in raw]
        self._refresh_file_view()

    def clear_files(self) -> None:
        self.selected_files = []
        self._refresh_file_view()
        self.status_lbl.configure(text="Selection cleared.")

    def _refresh_file_view(self) -> None:
        self.file_list.delete(0, tk.END)
        for file_path in self.selected_files:
            self.file_list.insert(tk.END, file_path.name)
        count = len(self.selected_files)
        self.file_count_lbl.configure(text=f"{count} file(s) selected" if count else "No files selected")

    def select_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="Choose output folder")
        if chosen:
            self.output_dir.set(chosen)

    def convert_images(self) -> None:
        if not self.selected_files:
            messagebox.showwarning(APP_TITLE, "Select at least one image first.")
            return

        output_dir = Path(self.output_dir.get()).expanduser()
        output_dir.mkdir(parents=True, exist_ok=True)

        target = self.target_format.get().upper()
        quality = int(self.quality.get())
        converted = 0
        failed: list[str] = []

        for source in self.selected_files:
            try:
                with Image.open(source) as img:
                    converted_img = self._normalize_image(img, target)

                    output_name = source.stem if self.keep_name.get() else f"{source.stem}_{target.lower()}"
                    destination = output_dir / f"{output_name}{FORMAT_EXTENSIONS[target]}"

                    save_kwargs = {}
                    if target in {"JPEG", "WEBP"}:
                        save_kwargs["quality"] = quality

                    converted_img.save(destination, target, **save_kwargs)
                    converted += 1
            except (OSError, UnidentifiedImageError, ValueError) as exc:
                failed.append(f"{source.name}: {exc}")

        if failed:
            msg = "\n".join(failed[:6])
            extra = "\n..." if len(failed) > 6 else ""
            messagebox.showwarning(APP_TITLE, f"Converted {converted} file(s). Failed {len(failed)}:\n{msg}{extra}")
            self.status_lbl.configure(text=f"Done with warnings. Success: {converted}, Failed: {len(failed)}")
        else:
            messagebox.showinfo(APP_TITLE, f"Converted {converted} image(s) to {target} in:\n{output_dir}")
            self.status_lbl.configure(text=f"Converted {converted} image(s) to {target}.")

    @staticmethod
    def _normalize_image(image: Image.Image, target_format: str) -> Image.Image:
        if target_format in {"JPEG", "BMP"}:
            if image.mode not in ("RGB", "L"):
                return image.convert("RGB")
        if target_format == "ICO" and image.mode not in ("RGB", "RGBA"):
            return image.convert("RGBA")
        return image.copy()


def main() -> None:
    app = PixDripApp()
    app.mainloop()


if __name__ == "__main__":
    main()
