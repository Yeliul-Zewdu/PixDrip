#!/usr/bin/env python3
"""PixDrip - clean modern image converter."""

from __future__ import annotations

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


class PixDripApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("820x560")
        self.minsize(760, 520)
        self.configure(bg="#0f172a")

        self.selected_files: list[Path] = []
        self.output_dir = tk.StringVar(value=str(Path.home() / "Pictures" / "PixDrip"))
        self.target_format = tk.StringVar(value=DEFAULT_OUTPUT_FORMAT)
        self.quality = tk.IntVar(value=92)
        self.keep_name = tk.BooleanVar(value=True)
        self.logo_image: ImageTk.PhotoImage | None = None

        self._configure_style()
        self._build_ui()

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("Panel.TFrame", background="#111827")
        style.configure("Card.TFrame", background="#1f2937")

        style.configure(
            "Header.TLabel",
            font=("Segoe UI", 24, "bold"),
            foreground="#f8fafc",
            background="#111827",
        )
        style.configure(
            "SubHeader.TLabel",
            font=("Segoe UI", 10),
            foreground="#94a3b8",
            background="#111827",
        )
        style.configure(
            "Body.TLabel",
            font=("Segoe UI", 10),
            foreground="#e2e8f0",
            background="#1f2937",
        )

        style.configure(
            "TButton",
            font=("Segoe UI", 10, "bold"),
            padding=8,
            foreground="#f8fafc",
            background="#2563eb",
            borderwidth=0,
            focusthickness=3,
            focuscolor="#1d4ed8",
        )
        style.map("TButton", background=[("active", "#1d4ed8")])

        style.configure(
            "Secondary.TButton",
            foreground="#cbd5e1",
            background="#334155",
        )
        style.map("Secondary.TButton", background=[("active", "#475569")])

        style.configure("TCheckbutton", background="#1f2937", foreground="#e2e8f0")
        style.configure(
            "TCombobox",
            fieldbackground="#0f172a",
            background="#0f172a",
            foreground="#e2e8f0",
            arrowcolor="#cbd5e1",
            bordercolor="#475569",
            lightcolor="#0f172a",
            darkcolor="#0f172a",
        )

        style.configure(
            "Horizontal.TScale",
            background="#1f2937",
            troughcolor="#334155",
        )

    def _build_ui(self) -> None:
        root = ttk.Frame(self, style="Panel.TFrame", padding=18)
        root.pack(fill="both", expand=True)

        header = ttk.Frame(root, style="Panel.TFrame")
        header.pack(fill="x", pady=(0, 16))

        ttk.Label(header, text="PixDrip", style="Header.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Fast image format conversion with a clean modern interface.",
            style="SubHeader.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        logo_placeholder = ttk.Frame(header, style="Card.TFrame", width=130, height=70)
        logo_placeholder.grid(row=0, column=1, rowspan=2, sticky="e")
        logo_placeholder.grid_propagate(False)
        self._render_logo(logo_placeholder)

        header.columnconfigure(0, weight=1)

        card = ttk.Frame(root, style="Card.TFrame", padding=14)
        card.pack(fill="both", expand=True)

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.pack(fill="x")
        ttk.Button(actions, text="Select Images", command=self.select_files).pack(side="left")
        ttk.Button(actions, text="Clear", style="Secondary.TButton", command=self.clear_files).pack(side="left", padx=8)

        self.file_count_lbl = ttk.Label(actions, text="No files selected", style="Body.TLabel")
        self.file_count_lbl.pack(side="right")

        file_wrap = ttk.Frame(card, style="Card.TFrame")
        file_wrap.pack(fill="both", expand=True, pady=(12, 12))

        self.file_list = tk.Listbox(
            file_wrap,
            bg="#0b1220",
            fg="#dbeafe",
            highlightthickness=0,
            activestyle="none",
            relief="flat",
            selectbackground="#1d4ed8",
            selectforeground="#f8fafc",
            font=("Segoe UI", 10),
        )
        scrollbar = ttk.Scrollbar(file_wrap, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scrollbar.set)

        self.file_list.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        options = ttk.Frame(card, style="Card.TFrame")
        options.pack(fill="x", pady=(0, 8))

        ttk.Label(options, text="Convert to", style="Body.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Combobox(
            options,
            textvariable=self.target_format,
            values=SUPPORTED_FORMATS,
            width=10,
            state="readonly",
        ).grid(row=0, column=1, sticky="w")

        ttk.Label(options, text="JPEG/WebP quality", style="Body.TLabel").grid(row=0, column=2, sticky="w", padx=(20, 8))
        ttk.Scale(options, from_=30, to=100, variable=self.quality, orient="horizontal").grid(
            row=0, column=3, sticky="ew"
        )
        self.quality_lbl = ttk.Label(options, text="92", style="Body.TLabel")
        self.quality_lbl.grid(row=0, column=4, padx=(8, 0))
        self.quality.trace_add("write", self._sync_quality_label)

        ttk.Checkbutton(
            options,
            text="Keep original filename",
            variable=self.keep_name,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

        ttk.Label(options, text="Output folder", style="Body.TLabel").grid(row=1, column=2, sticky="w", pady=(8, 0), padx=(20, 8))
        folder_entry = tk.Entry(
            options,
            textvariable=self.output_dir,
            bg="#0b1220",
            fg="#f8fafc",
            relief="flat",
            insertbackground="#f8fafc",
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

    def _render_logo(self, parent: ttk.Frame) -> None:
        logo_path = Path("assets/Ylogo.png")
        if logo_path.exists():
            try:
                with Image.open(logo_path) as logo:
                    logo.thumbnail((120, 60), Image.Resampling.LANCZOS)
                    self.logo_image = ImageTk.PhotoImage(logo.copy())
                ttk.Label(parent, image=self.logo_image, style="Body.TLabel").place(
                    relx=0.5,
                    rely=0.5,
                    anchor="center",
                )
                return
            except (OSError, UnidentifiedImageError):
                pass

        ttk.Label(
            parent,
            text="LOGO\nPLACEHOLDER",
            style="Body.TLabel",
            anchor="center",
            justify="center",
        ).place(relx=0.5, rely=0.5, anchor="center")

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
