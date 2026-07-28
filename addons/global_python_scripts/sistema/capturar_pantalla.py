#!/usr/bin/env python3
"""Captura una zona de la pantalla y la guarda como PNG local."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
import sys
import tkinter as tk
from tkinter import filedialog, messagebox


PROJECT_ROOT = Path(__file__).resolve().parents[3]

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
    from command_palette.platform_actions import open_path
    from command_palette.screen_capture import ScreenCaptureError, select_and_capture
except ModuleNotFoundError:  # pragma: no cover - permite ejecutar el archivo directamente
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from addons.global_python_scripts.ui_widgets import FlatButton
    from command_palette.platform_actions import open_path
    from command_palette.screen_capture import ScreenCaptureError, select_and_capture


WINDOW_BG = "#07111f"
PANEL_BG = "#111e2f"
INPUT_BG = "#0b1626"
TEXT = "#f2f7ff"
MUTED = "#a8b7ca"
ACCENT = "#31d08f"
ACCENT_HOVER = "#49dea1"


def default_capture_directory(home: Path | None = None) -> Path:
    """Choose a familiar existing folder without creating anything."""

    base = (home or Path.home()).expanduser()
    for name in ("Pictures", "Desktop"):
        candidate = base / name
        if candidate.is_dir():
            return candidate.resolve()
    return base.resolve()


def suggested_capture_name(now: dt.datetime | None = None) -> str:
    """Return a readable PNG name that is unlikely to collide."""

    timestamp = now or dt.datetime.now()
    return f"captura_{timestamp:%Y-%m-%d_%H-%M-%S}.png"


def resolve_output_directory(value: str | Path) -> Path:
    """Validate a folder chosen as the destination for screenshots."""

    try:
        directory = Path(value).expanduser().resolve()
    except OSError as exc:
        raise ValueError(f"No se pudo interpretar la carpeta de destino: {value}") from exc
    if not directory.exists():
        raise FileNotFoundError(f"No existe la carpeta de destino: {directory}")
    if not directory.is_dir():
        raise NotADirectoryError(f"No es una carpeta de destino: {directory}")
    return directory


def build_capture_destination(
    output_directory: Path | str,
    filename: str,
    *,
    now: dt.datetime | None = None,
) -> Path:
    """Build a unique PNG path and keep it inside the selected folder."""

    directory = resolve_output_directory(output_directory)
    requested = filename.strip() or suggested_capture_name(now)
    if "/" in requested or "\\" in requested or requested in {".", ".."}:
        raise ValueError("El nombre debe ser solo un archivo, sin rutas ni carpetas.")
    candidate = Path(requested)
    if candidate.suffix and candidate.suffix.casefold() != ".png":
        raise ValueError("La captura se guarda en formato PNG; usa un nombre sin extensión o terminado en .png.")
    stem = candidate.stem if candidate.suffix else requested
    if not stem or stem in {".", ".."} or "\x00" in stem:
        raise ValueError("Escribe un nombre de archivo válido.")

    destination = directory / f"{stem}.png"
    suffix = 2
    while destination.exists():
        destination = directory / f"{stem}_{suffix}.png"
        suffix += 1
    return destination


class ToggleOption(tk.Label):
    """A label-based checkbox that keeps visible colors on macOS."""

    def __init__(self, parent: tk.Misc, *, text: str, variable: tk.BooleanVar) -> None:
        super().__init__(
            parent,
            bg="#164d45" if variable.get() else "#27384d",
            fg=TEXT,
            anchor="w",
            cursor="hand2",
            padx=9,
            pady=5,
            takefocus=True,
        )
        self._text = text
        self._variable = variable
        self._variable.trace_add("write", self._render)
        self.bind("<Button-1>", self._toggle)
        self.bind("<Return>", self._toggle)
        self.bind("<space>", self._toggle)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<FocusIn>", lambda _event: self.configure(highlightthickness=1, highlightbackground=ACCENT))
        self.bind("<FocusOut>", lambda _event: self.configure(highlightthickness=0))
        self._render()

    def _toggle(self, _event: tk.Event | None = None) -> str:
        self._variable.set(not self._variable.get())
        return "break"

    def _render(self, *_args: object) -> None:
        selected = self._variable.get()
        self.configure(
            text=f"{'✓' if selected else '□'}  {self._text}",
            bg="#164d45" if selected else "#27384d",
        )

    def _on_enter(self, _event: tk.Event) -> None:
        self.configure(bg="#216459" if self._variable.get() else "#354c67")

    def _on_leave(self, _event: tk.Event) -> None:
        self._render()


class ScreenCaptureApp:
    """A focused UI for saving normal screenshot files outside IS-OS data."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Capturar pantalla")
        self.root.geometry("820x470")
        self.root.minsize(660, 390)
        self.root.configure(bg=WINDOW_BG)
        self.root.grid_columnconfigure(0, weight=1)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        self.directory_var = tk.StringVar(value=str(default_capture_directory()))
        self.filename_var = tk.StringVar(value=suggested_capture_name())
        self.open_after_capture_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(
            value="Pulsa «Seleccionar área», arrastra sobre la pantalla y suelta. Esc cancela la captura."
        )
        self.last_capture: Path | None = None

        self._build_ui()
        self.root.after(80, self._bring_to_front)

    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg=WINDOW_BG, padx=22, pady=16)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text="Capturar pantalla",
            bg=WINDOW_BG,
            fg=TEXT,
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Guarda una selección de pantalla como PNG. La imagen queda en la carpeta indicada, "
                "sin añadirse a la base de conocimiento de IS-OS."
            ),
            bg=WINDOW_BG,
            fg=MUTED,
            anchor="w",
            justify=tk.LEFT,
            wraplength=770,
        ).pack(fill=tk.X, pady=(5, 0))

        settings = tk.Frame(self.root, bg=PANEL_BG, padx=14, pady=14)
        settings.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        settings.grid_columnconfigure(1, weight=1)
        tk.Label(settings, text="Guardar en", bg=PANEL_BG, fg=TEXT).grid(row=0, column=0, sticky="w", padx=(0, 8))
        tk.Entry(
            settings,
            textvariable=self.directory_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=0, column=1, sticky="ew")
        FlatButton(
            settings,
            text="Elegir carpeta",
            command=self.choose_directory,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        ).grid(row=0, column=2, padx=(8, 0))

        tk.Label(settings, text="Nombre", bg=PANEL_BG, fg=TEXT).grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(10, 0))
        filename_entry = tk.Entry(
            settings,
            textvariable=self.filename_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        )
        filename_entry.grid(row=1, column=1, sticky="ew", pady=(10, 0))
        filename_entry.bind("<Return>", lambda _event: self.capture_area())
        tk.Label(settings, text="PNG", bg=PANEL_BG, fg=MUTED).grid(row=1, column=2, sticky="w", padx=(8, 0), pady=(10, 0))
        ToggleOption(
            settings,
            text="Abrir la imagen tras guardarla",
            variable=self.open_after_capture_var,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(12, 0))

        action = tk.Frame(self.root, bg=WINDOW_BG, padx=18, pady=8)
        action.grid(row=2, column=0, sticky="ew")
        self.capture_button = FlatButton(
            action,
            text="Seleccionar área",
            command=self.capture_area,
            bg=ACCENT,
            fg=WINDOW_BG,
            hover_bg=ACCENT_HOVER,
            padx=18,
            pady=7,
        )
        self.capture_button.pack(side=tk.RIGHT)
        tk.Label(
            action,
            textvariable=self.status_var,
            bg=WINDOW_BG,
            fg=MUTED,
            anchor="w",
            justify=tk.LEFT,
            wraplength=560,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 12))

        footer = tk.Frame(self.root, bg=WINDOW_BG, padx=18, pady=8)
        footer.grid(row=3, column=0, sticky="ew")
        self.open_last_button = FlatButton(
            footer,
            text="Abrir última captura",
            command=self.open_last_capture,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.open_last_button.pack(side=tk.LEFT)
        self.copy_path_button = FlatButton(
            footer,
            text="Copiar ruta",
            command=self.copy_last_path,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.copy_path_button.pack(side=tk.LEFT, padx=(8, 0))
        FlatButton(
            footer,
            text="Abrir carpeta",
            command=self.open_output_directory,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        ).pack(side=tk.LEFT, padx=(8, 0))
        FlatButton(
            footer,
            text="Cerrar",
            command=self.close,
            bg="#3a4758",
            fg=TEXT,
            hover_bg="#526479",
            padx=10,
            pady=5,
        ).pack(side=tk.RIGHT)
        self._update_action_state()

    def capture_area(self) -> None:
        try:
            destination = build_capture_destination(self.directory_var.get(), self.filename_var.get())
        except (OSError, ValueError) as exc:
            self.status_var.set(str(exc))
            messagebox.showerror("Capturar pantalla", str(exc), parent=self.root)
            return

        self.status_var.set("Selecciona el área que quieres capturar…")
        self.root.update_idletasks()
        try:
            region = select_and_capture(self.root, self.root, destination)
        except ScreenCaptureError as exc:
            self.status_var.set(str(exc))
            messagebox.showerror("Capturar pantalla", str(exc), parent=self.root)
            return
        if region is None:
            self.status_var.set("Captura cancelada.")
            return

        self.last_capture = destination
        self.status_var.set(
            f"Captura guardada: {destination.name} · {region.width} × {region.height} px"
        )
        self._update_action_state()
        if self.open_after_capture_var.get():
            self._open_path(destination, "No se pudo abrir la captura.")

    def choose_directory(self) -> None:
        initial = self.directory_var.get().strip() or str(default_capture_directory())
        selected = filedialog.askdirectory(
            parent=self.root,
            title="Elegir carpeta para las capturas",
            initialdir=initial,
            mustexist=True,
        )
        if selected:
            self.directory_var.set(selected)

    def open_last_capture(self) -> None:
        if self.last_capture is None or not self.last_capture.exists():
            self.status_var.set("Aún no hay una captura disponible para abrir.")
            self._update_action_state()
            return
        self._open_path(self.last_capture, "No se pudo abrir la captura.")

    def open_output_directory(self) -> None:
        try:
            directory = resolve_output_directory(self.directory_var.get())
        except (OSError, ValueError) as exc:
            self.status_var.set(str(exc))
            return
        self._open_path(directory, "No se pudo abrir la carpeta de destino.")

    def copy_last_path(self) -> None:
        if self.last_capture is None or not self.last_capture.exists():
            self.status_var.set("Aún no hay una captura disponible para copiar su ruta.")
            self._update_action_state()
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(str(self.last_capture))
            self.root.update_idletasks()
        except tk.TclError as exc:
            self.status_var.set(f"No se pudo copiar la ruta: {exc}")
            return
        self.status_var.set("Ruta de la captura copiada al portapapeles.")

    def _open_path(self, path: Path, error_message: str) -> None:
        try:
            open_path(path)
        except OSError as exc:
            self.status_var.set(f"{error_message} {exc}")

    def _update_action_state(self) -> None:
        ready = self.last_capture is not None and self.last_capture.exists()
        self.open_last_button.set_enabled(ready)
        self.copy_path_button.set_enabled(ready)

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def main() -> None:
    root = tk.Tk()
    ScreenCaptureApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
