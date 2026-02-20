#!/usr/bin/env python3
"""PixDrip - clean modern image converter."""

from __future__ import annotations

import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
from queue import Empty, Queue
from threading import Thread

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
# Allow high-resolution photos while still limiting extreme decompression bombs.
Image.MAX_IMAGE_PIXELS = 600_000_000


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
        self.geometry("900x620")
        self.minsize(720, 500)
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
        self.is_converting = False
        self.progress_total = 0
        self.progress_done = 0
        self._convert_queue: Queue[tuple[str, object]] | None = None
        self.loading_window: tk.Toplevel | None = None
        self.progress_bar: ttk.Progressbar | None = None
        self.loading_message: ttk.Label | None = None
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
            font=("Segoe UI Semibold", 26),
            foreground=self.colors["text"],
            background=self.colors["root"],
        )
        style.configure(
            "SubHeader.TLabel",
            font=("Segoe UI", 10, "italic"),
            foreground=self.colors["muted"],
            background=self.colors["root"],
        )
        style.configure(
            "Section.TLabel",
            font=("Segoe UI Semibold", 10),
            foreground="#b8cae3",
            background=self.colors["surface"],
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
            "Status.TLabel",
            font=("Segoe UI", 10, "bold"),
            foreground="#cfe2ff",
            background=self.colors["card"],
        )

        style.configure(
            "Primary.TButton",
            font=("Segoe UI", 10, "bold"),
            padding=(14, 9),
            foreground=self.colors["text"],
            background=self.colors["accent"],
            borderwidth=0,
            focusthickness=2,
            focuscolor=self.colors["accent_hover"],
        )
        style.map(
            "Primary.TButton",
            background=[("active", self.colors["accent_hover"]), ("disabled", "#2f4058")],
            foreground=[("disabled", "#93a6c3")],
        )

        style.configure(
            "Secondary.TButton",
            foreground="#c4d4ea",
            background="#223245",
            padding=(12, 8),
        )
        style.map(
            "Secondary.TButton",
            background=[("active", "#2a3e55"), ("disabled", "#1d2937")],
            foreground=[("disabled", "#7f90a8")],
        )

        style.configure(
            "Danger.TButton",
            foreground="#f3c6cb",
            background="#4a1f2a",
            padding=(12, 8),
        )
        style.map(
            "Danger.TButton",
            background=[("active", "#5d2734"), ("disabled", "#321720")],
            foreground=[("disabled", "#8b6570")],
        )

        style.configure("TCheckbutton", background=self.colors["card"], foreground=self.colors["text"])
        style.configure("Surface.TCheckbutton", background=self.colors["surface"], foreground=self.colors["text"])
        style.map(
            "Surface.TCheckbutton",
            background=[("active", self.colors["surface"])],
            foreground=[("disabled", "#7890ab")],
        )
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
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", self.colors["input"])],
            selectbackground=[("readonly", self.colors["accent_hover"])],
            selectforeground=[("readonly", self.colors["text"])],
        )

        style.configure(
            "Horizontal.TScale",
            background=self.colors["card"],
            troughcolor="#1d3148",
        )
        style.configure(
            "Accent.Horizontal.TProgressbar",
            background=self.colors["accent"],
            troughcolor="#203145",
            borderwidth=0,
            lightcolor=self.colors["accent"],
            darkcolor=self.colors["accent"],
        )

    def _build_ui(self) -> None:
        root = tk.Frame(self, bg=self.colors["root"], padx=18, pady=18)
        root.pack(fill="both", expand=True)

        header = tk.Frame(root, bg=self.colors["root"])
        header.pack(fill="x", pady=(0, 16))

        ttk.Label(header, text="PixDrip", style="Header.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Drip it, Convert it!",
            style="SubHeader.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        logo_panel = RoundedPanel(
            header,
            outer_bg=self.colors["root"],
            fill_color=self.colors["surface"],
            radius=14,
            padding=6,
            width=118,
            height=66,
        )
        logo_panel.grid(row=0, column=1, rowspan=2, sticky="ne", padx=(14, 0), pady=(2, 0))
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
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        actions = ttk.Frame(card, style="Card.TFrame")
        actions.grid(row=0, column=0, sticky="ew")
        actions.columnconfigure(3, weight=1)

        self.select_btn = ttk.Button(actions, text="Select Images", style="Primary.TButton", command=self.select_files)
        self.select_btn.grid(row=0, column=0, sticky="w")
        self.clear_btn = ttk.Button(actions, text="Clear", style="Danger.TButton", command=self.clear_files)
        self.clear_btn.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self.file_count_lbl = ttk.Label(actions, text="No files selected", style="Body.TLabel")
        self.file_count_lbl.grid(row=0, column=3, sticky="e")

        file_panel = RoundedPanel(
            card,
            outer_bg=self.colors["card"],
            fill_color=self.colors["surface"],
            radius=16,
            padding=10,
        )
        file_panel.grid(row=1, column=0, sticky="nsew", pady=(12, 12))
        file_wrap = file_panel.content
        file_wrap.grid_columnconfigure(0, weight=1)
        file_wrap.grid_rowconfigure(1, weight=1)

        ttk.Label(file_wrap, text="Selected Files", style="Section.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 8))
        self.file_list = tk.Listbox(
            file_wrap,
            bg=self.colors["input"],
            fg="#d9e7fa",
            highlightthickness=1,
            highlightbackground="#294259",
            highlightcolor=self.colors["accent"],
            activestyle="none",
            relief="flat",
            selectbackground=self.colors["accent_hover"],
            selectforeground=self.colors["text"],
            font=("Segoe UI", 10),
        )
        scrollbar = ttk.Scrollbar(file_wrap, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scrollbar.set)
        self.file_list.grid(row=1, column=0, sticky="nsew")
        scrollbar.grid(row=1, column=1, sticky="ns")

        options_panel = RoundedPanel(
            card,
            outer_bg=self.colors["card"],
            fill_color=self.colors["surface"],
            radius=16,
            padding=12,
        )
        options_panel.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        options = ttk.Frame(options_panel.content, style="Surface.TFrame")
        options.pack(fill="both", expand=True)

        ttk.Label(options, text="Conversion Settings", style="Section.TLabel").grid(
            row=0, column=0, columnspan=5, sticky="w", pady=(0, 8)
        )
        ttk.Label(options, text="Convert to", style="BodyOnSurface.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 8))
        self.format_combo = ttk.Combobox(
            options,
            textvariable=self.target_format,
            values=SUPPORTED_FORMATS,
            width=10,
            state="readonly",
        )
        self.format_combo.grid(row=1, column=1, sticky="w")

        ttk.Label(options, text="JPEG/WebP quality", style="BodyOnSurface.TLabel").grid(
            row=1, column=2, sticky="w", padx=(20, 8)
        )
        self.quality_scale = ttk.Scale(options, from_=30, to=100, variable=self.quality, orient="horizontal")
        self.quality_scale.grid(row=1, column=3, sticky="ew")
        self.quality_lbl = ttk.Label(options, text="92", style="BodyOnSurface.TLabel")
        self.quality_lbl.grid(row=1, column=4, padx=(8, 0))
        self.quality.trace_add("write", self._sync_quality_label)

        self.keep_name_check = ttk.Checkbutton(
            options,
            text="Keep original filename",
            variable=self.keep_name,
            style="Surface.TCheckbutton",
        )
        self.keep_name_check.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

        ttk.Label(options, text="Output folder", style="BodyOnSurface.TLabel").grid(
            row=2, column=2, sticky="w", pady=(8, 0), padx=(20, 8)
        )
        self.folder_entry = tk.Entry(
            options,
            textvariable=self.output_dir,
            bg=self.colors["input"],
            fg=self.colors["text"],
            font=("Segoe UI", 10),
            relief="flat",
            insertbackground=self.colors["text"],
            highlightthickness=1,
            highlightbackground="#2c4158",
            highlightcolor=self.colors["accent"],
            bd=0,
        )
        self.folder_entry.grid(row=2, column=3, sticky="ew", pady=(8, 0))

        self.browse_btn = ttk.Button(options, text="Browse", style="Secondary.TButton", command=self.select_output_dir)
        self.browse_btn.grid(row=2, column=4, padx=(8, 0), pady=(8, 0))

        options.columnconfigure(3, weight=1)

        footer = ttk.Frame(card, style="Card.TFrame")
        footer.grid(row=3, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)

        self.status_lbl = ttk.Label(
            footer,
            text="Ready.",
            style="Status.TLabel",
        )
        self.status_lbl.grid(row=0, column=0, sticky="w")
        self.convert_btn = ttk.Button(footer, text="Convert Images", style="Primary.TButton", command=self.convert_images)
        self.convert_btn.grid(row=0, column=1, sticky="e")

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
                    logo.thumbnail((98, 50), Image.Resampling.LANCZOS)
                    self.logo_image = ImageTk.PhotoImage(logo.copy())
                tk.Label(parent, image=self.logo_image, bg=self.colors["surface"]).pack(
                    fill="both",
                    expand=True,
                )
                return
            except (OSError, UnidentifiedImageError):
                continue

        placeholder = tk.Frame(
            parent,
            bg=self.colors["input"],
            highlightthickness=1,
            highlightbackground="#2e445e",
            bd=0,
            padx=8,
            pady=6,
        )
        placeholder.pack(pady=4)

        tk.Label(
            placeholder,
            text="PD",
            bg=self.colors["input"],
            fg="#9ec2ff",
            font=("Segoe UI Semibold", 10),
        ).pack(anchor="center")
        tk.Label(
            placeholder,
            text="brand",
            bg=self.colors["input"],
            fg=self.colors["muted"],
            font=("Segoe UI", 7),
        ).pack(anchor="center", pady=(1, 0))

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

    def _set_controls_state(self, *, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        readonly_state = "readonly" if enabled else "disabled"

        self.select_btn.configure(state=state)
        self.clear_btn.configure(state=state)
        self.convert_btn.configure(state=state)
        self.browse_btn.configure(state=state)
        self.keep_name_check.configure(state=state)
        self.quality_scale.configure(state=state)
        self.format_combo.configure(state=readonly_state)
        self.folder_entry.configure(state=state)

    def _show_loading_window(self) -> None:
        if self.loading_window is not None and self.loading_window.winfo_exists():
            return

        loading = tk.Toplevel(self)
        loading.title("Converting")
        loading.geometry("420x160")
        loading.minsize(420, 160)
        loading.resizable(False, False)
        loading.configure(bg=self.colors["surface"])
        loading.transient(self)
        loading.grab_set()
        loading.protocol("WM_DELETE_WINDOW", lambda: None)

        body = tk.Frame(loading, bg=self.colors["surface"], padx=20, pady=18)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="Converting your images...", style="Section.TLabel").pack(anchor="w")
        self.loading_message = ttk.Label(body, text="Preparing files...", style="BodyOnSurface.TLabel")
        self.loading_message.pack(anchor="w", pady=(8, 10))

        self.progress_bar = ttk.Progressbar(
            body,
            style="Accent.Horizontal.TProgressbar",
            orient="horizontal",
            mode="determinate",
            length=360,
            maximum=max(1, self.progress_total),
        )
        self.progress_bar.pack(fill="x")

        self.loading_window = loading
        self.update_idletasks()

        x = self.winfo_rootx() + (self.winfo_width() // 2) - (loading.winfo_width() // 2)
        y = self.winfo_rooty() + (self.winfo_height() // 2) - (loading.winfo_height() // 2)
        loading.geometry(f"+{max(0, x)}+{max(0, y)}")

    def _close_loading_window(self) -> None:
        if self.loading_window is not None and self.loading_window.winfo_exists():
            self.loading_window.grab_release()
            self.loading_window.destroy()
        self.loading_window = None
        self.loading_message = None
        self.progress_bar = None

    def _poll_convert_queue(self) -> None:
        if not self._convert_queue:
            return

        try:
            while True:
                event, payload = self._convert_queue.get_nowait()
                if event == "progress":
                    done = int(payload)
                    self.progress_done = done
                    if self.progress_bar is not None:
                        self.progress_bar.configure(value=done)
                    if self.loading_message is not None:
                        self.loading_message.configure(text=f"Converted {done}/{self.progress_total} file(s)...")
                    self.status_lbl.configure(text=f"Converting... {done}/{self.progress_total}")
                elif event == "done":
                    self._finish_convert(payload)  # type: ignore[arg-type]
                    return
        except Empty:
            pass

        if self.is_converting:
            self.after(80, self._poll_convert_queue)

    def _finish_convert(self, result: tuple[int, list[str], str, Path]) -> None:
        converted, failed, target, output_dir = result
        self.is_converting = False
        self._set_controls_state(enabled=True)
        self._close_loading_window()

        if failed:
            msg = "\n".join(failed[:6])
            extra = "\n..." if len(failed) > 6 else ""
            messagebox.showwarning(APP_TITLE, f"Converted {converted} file(s). Failed {len(failed)}:\n{msg}{extra}")
            self.status_lbl.configure(text=f"Done with warnings. Success: {converted}, Failed: {len(failed)}")
            return

        messagebox.showinfo(APP_TITLE, f"Converted {converted} image(s) to {target} in:\n{output_dir}")
        self.status_lbl.configure(text=f"Converted {converted} image(s) to {target}.")

    def convert_images(self) -> None:
        if not self.selected_files:
            messagebox.showwarning(APP_TITLE, "Select at least one image first.")
            return

        if self.is_converting:
            return

        output_dir = Path(self.output_dir.get()).expanduser()
        target = self.target_format.get().upper()
        quality = int(self.quality.get())
        keep_name = self.keep_name.get()
        files = list(self.selected_files)

        self.is_converting = True
        self.progress_total = len(files)
        self.progress_done = 0
        self._set_controls_state(enabled=False)
        self.status_lbl.configure(text="Converting...")
        self._convert_queue = Queue()
        self._show_loading_window()

        worker = Thread(
            target=self._convert_worker,
            args=(files, output_dir, target, quality, keep_name),
            daemon=True,
        )
        worker.start()
        self.after(80, self._poll_convert_queue)

    def _convert_worker(
        self,
        files: list[Path],
        output_dir: Path,
        target: str,
        quality: int,
        keep_name: bool,
    ) -> None:
        converted = 0
        failed: list[str] = []

        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            if self._convert_queue:
                self._convert_queue.put(("done", (0, [f"Output folder error: {exc}"], target, output_dir)))
            return

        for index, source in enumerate(files, start=1):
            try:
                with Image.open(source) as img:
                    converted_img: Image.Image | None = None
                    try:
                        converted_img = self._normalize_image(img, target)

                        output_name = source.stem if keep_name else f"{source.stem}_{target.lower()}"
                        destination = output_dir / f"{output_name}{FORMAT_EXTENSIONS[target]}"

                        save_kwargs = {}
                        if target in {"JPEG", "WEBP"}:
                            save_kwargs["quality"] = quality

                        converted_img.save(destination, target, **save_kwargs)
                        converted += 1
                    finally:
                        if converted_img is not None:
                            converted_img.close()
            except (
                OSError,
                UnidentifiedImageError,
                ValueError,
                MemoryError,
                Image.DecompressionBombError,
            ) as exc:
                failed.append(f"{source.name}: {exc}")
            except Exception as exc:  # Pillow can raise format-specific runtime errors.
                failed.append(f"{source.name}: {exc}")

            if self._convert_queue:
                self._convert_queue.put(("progress", index))

        if self._convert_queue:
            self._convert_queue.put(("done", (converted, failed, target, output_dir)))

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
