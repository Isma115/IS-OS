#!/usr/bin/env python3
"""Visor local y sencillo para explorar y buscar archivos sin modificarlos."""

from __future__ import annotations

from dataclasses import dataclass
import datetime as dt
import os
from pathlib import Path
import queue
import stat
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable
import unicodedata


PROJECT_ROOT = Path(__file__).resolve().parents[3]

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
    from command_palette.platform_actions import open_path
except ModuleNotFoundError:  # pragma: no cover - permite ejecutar el archivo directamente
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from addons.global_python_scripts.ui_widgets import FlatButton
    from command_palette.platform_actions import open_path


WINDOW_BG = "#07111f"
PANEL_BG = "#111e2f"
PANEL_ALT = "#142338"
INPUT_BG = "#0b1626"
TEXT = "#f2f7ff"
MUTED = "#a8b7ca"
ACCENT = "#31d08f"
ACCENT_HOVER = "#49dea1"
BORDER = "#263954"
POLL_INTERVAL_MS = 35
EVENTS_PER_TICK = 128
FRAME_BUDGET_SECONDS = 0.008
MAX_RESULTS = 5000
PROGRESS_EVERY_DIRECTORIES = 24


@dataclass(frozen=True)
class FileEntry:
    """One visible filesystem item in the viewer."""

    path: Path
    relative_path: str
    name: str
    kind: str
    is_directory: bool
    size_bytes: int | None
    modified_at: float | None


@dataclass(frozen=True)
class FileScanResult:
    """The read-only outcome of a directory listing or name search."""

    entries: tuple[FileEntry, ...]
    warnings: tuple[str, ...]
    limited: bool
    stopped: bool
    scanned_directories: int


def scan_file_entries(
    directory: Path | str,
    *,
    query: str = "",
    recursive: bool = False,
    show_hidden: bool = False,
    max_results: int = MAX_RESULTS,
    on_entry: Callable[[FileEntry], None] | None = None,
    on_progress: Callable[[str], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> FileScanResult:
    """Read entries from a directory, optionally searching its subfolders.

    The function never follows symbolic links or writes to disk.  It calls
    ``on_entry`` as every match is found, allowing the interface to show
    results progressively instead of waiting for a full recursive search.
    """

    if max_results < 1:
        raise ValueError("El número máximo de resultados debe ser al menos 1.")
    root = resolve_directory(directory)
    terms = _search_terms(query)
    recursive = bool(recursive and terms)
    entries: list[FileEntry] = []
    warnings: list[str] = []
    pending = [root]
    limited = False
    scanned_directories = 0

    def stopped() -> bool:
        return should_stop is not None and should_stop()

    while pending and not limited and not stopped():
        current = pending.pop()
        scanned_directories += 1
        if on_progress is not None and (
            scanned_directories == 1 or scanned_directories % PROGRESS_EVERY_DIRECTORIES == 0
        ):
            on_progress(f"Revisando {current}…")
        try:
            with os.scandir(current) as scanner:
                for directory_entry in scanner:
                    if stopped():
                        break
                    if not show_hidden and directory_entry.name.startswith("."):
                        continue
                    try:
                        entry = _make_file_entry(directory_entry, root)
                    except OSError as exc:
                        warnings.append(f"No se pudo leer {directory_entry.path}: {exc}")
                        continue

                    if recursive and entry.is_directory:
                        pending.append(entry.path)
                    if not _matches_terms(entry, terms):
                        continue
                    if len(entries) >= max_results:
                        limited = True
                        break
                    entries.append(entry)
                    if on_entry is not None:
                        on_entry(entry)
        except OSError as exc:
            warnings.append(f"No se pudo abrir {current}: {exc}")

    return FileScanResult(
        entries=tuple(entries),
        warnings=tuple(warnings),
        limited=limited,
        stopped=stopped(),
        scanned_directories=scanned_directories,
    )


def resolve_directory(value: Path | str) -> Path:
    """Resolve and validate a directory selected by the user."""

    try:
        directory = Path(value).expanduser().resolve()
    except OSError as exc:
        raise ValueError(f"No se pudo interpretar la carpeta: {value}") from exc
    if not directory.exists():
        raise FileNotFoundError(f"No existe la carpeta: {directory}")
    if not directory.is_dir():
        raise NotADirectoryError(f"No es una carpeta: {directory}")
    return directory


def _make_file_entry(directory_entry: os.DirEntry[str], root: Path) -> FileEntry:
    path = Path(directory_entry.path)
    item_stat = directory_entry.stat(follow_symlinks=False)
    mode = item_stat.st_mode
    is_link = stat.S_ISLNK(mode)
    is_directory = stat.S_ISDIR(mode) and not is_link
    if is_link:
        kind = "Enlace"
        size_bytes: int | None = None
    elif is_directory:
        kind = "Carpeta"
        size_bytes = None
    elif stat.S_ISREG(mode):
        suffix = path.suffix.casefold()
        kind = f"Archivo {suffix}" if suffix else "Archivo"
        size_bytes = int(item_stat.st_size)
    else:
        kind = "Elemento especial"
        size_bytes = None
    try:
        relative_path = path.relative_to(root).as_posix()
    except ValueError:
        relative_path = path.name
    return FileEntry(
        path=path,
        relative_path=relative_path,
        name=directory_entry.name,
        kind=kind,
        is_directory=is_directory,
        size_bytes=size_bytes,
        modified_at=item_stat.st_mtime,
    )


def _search_terms(query: str) -> tuple[str, ...]:
    return tuple(term for term in _normalise(query).split() if term)


def _matches_terms(entry: FileEntry, terms: tuple[str, ...]) -> bool:
    if not terms:
        return True
    candidate = _normalise(f"{entry.name} {entry.relative_path}")
    return all(term in candidate for term in terms)


def _normalise(value: str) -> str:
    decomposed = unicodedata.normalize("NFD", value.casefold())
    return "".join(character for character in decomposed if not unicodedata.combining(character))


def format_size(size_bytes: int | None) -> str:
    if size_bytes is None:
        return "—"
    size = float(size_bytes)
    for unit in ("B", "KiB", "MiB", "GiB", "TiB"):
        if size < 1024 or unit == "TiB":
            return f"{int(size)} B" if unit == "B" else f"{size:.2f} {unit}"
        size /= 1024
    return f"{size_bytes} B"


def format_timestamp(timestamp: float | None) -> str:
    if timestamp is None:
        return "—"
    return dt.datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M")


class ToggleOption(tk.Label):
    """A theme-independent checkbox that keeps its colors on macOS."""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        text: str,
        variable: tk.BooleanVar,
        command: Callable[[], None] | None = None,
    ) -> None:
        super().__init__(
            parent,
            bg="#27384d",
            fg=TEXT,
            anchor="w",
            cursor="hand2",
            padx=9,
            pady=5,
            takefocus=True,
        )
        self._text = text
        self._variable = variable
        self._command = command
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
        if self._command is not None:
            self._command()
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


class FileViewerApp:
    """A small Finder/Explorer-style browser focused on navigation and search."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Visor de archivos")
        self.root.geometry("1180x740")
        self.root.minsize(820, 560)
        self.root.configure(bg=WINDOW_BG)
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(3, weight=1)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        self.current_directory = resolve_directory(Path.home())
        self.path_var = tk.StringVar(value=str(self.current_directory))
        self.search_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=False)
        self.show_hidden_var = tk.BooleanVar(value=False)
        self.summary_var = tk.StringVar(value="Preparando la lista de archivos…")
        self.status_var = tk.StringVar(value="Doble clic: entra en una carpeta o abre un archivo.")
        self._messages: "queue.Queue[tuple[str, int, object]]" = queue.Queue()
        self._generation = 0
        self._stop_event = threading.Event()
        self._scanning = False
        self._closed = False
        self._entry_by_item: dict[str, FileEntry] = {}
        self._next_item_id = 0

        self._build_ui()
        self.root.after(POLL_INTERVAL_MS, self._poll_messages)
        self.root.after(80, self._bring_to_front)
        self.start_scan()

    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg=WINDOW_BG, padx=22, pady=16)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text="Visor de archivos",
            bg=WINDOW_BG,
            fg=TEXT,
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Un explorador sencillo: elige una carpeta, entra con doble clic y busca por nombre. "
                "La búsqueda en subcarpetas se muestra poco a poco."
            ),
            bg=WINDOW_BG,
            fg=MUTED,
            justify=tk.LEFT,
            anchor="w",
            wraplength=1100,
        ).pack(fill=tk.X, pady=(5, 0))

        controls = tk.Frame(self.root, bg=PANEL_BG, padx=14, pady=12)
        controls.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        controls.grid_columnconfigure(4, weight=1)
        controls.grid_columnconfigure(5, weight=0)

        self.home_button = FlatButton(
            controls,
            text="Inicio",
            command=self.go_home,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        )
        self.home_button.grid(row=0, column=0, padx=(0, 8))
        self.up_button = FlatButton(
            controls,
            text="Subir",
            command=self.go_up,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.up_button.grid(row=0, column=1, padx=(0, 8))
        FlatButton(
            controls,
            text="Elegir carpeta",
            command=self.choose_directory,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        ).grid(row=0, column=2, padx=(0, 12))
        tk.Label(controls, text="Ruta", bg=PANEL_BG, fg=TEXT).grid(row=0, column=3, sticky="w", padx=(0, 8))
        path_entry = tk.Entry(
            controls,
            textvariable=self.path_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        )
        path_entry.grid(row=0, column=4, sticky="ew")
        path_entry.bind("<Return>", lambda _event: self.start_scan())
        FlatButton(
            controls,
            text="Ir",
            command=self.start_scan,
            bg=ACCENT,
            fg=WINDOW_BG,
            hover_bg=ACCENT_HOVER,
            padx=14,
            pady=5,
        ).grid(row=0, column=5, padx=(8, 0))

        tk.Label(controls, text="Buscar", bg=PANEL_BG, fg=TEXT).grid(row=1, column=0, sticky="w", pady=(10, 0))
        search_entry = tk.Entry(
            controls,
            textvariable=self.search_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        )
        search_entry.grid(row=1, column=1, columnspan=3, sticky="ew", pady=(10, 0), padx=(0, 8))
        search_entry.bind("<Return>", lambda _event: self.start_scan())
        FlatButton(
            controls,
            text="Buscar",
            command=self.start_scan,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=14,
            pady=5,
        ).grid(row=1, column=4, sticky="w", pady=(10, 0))
        self.cancel_button = FlatButton(
            controls,
            text="Cancelar",
            command=self.cancel_scan,
            bg="#3a4758",
            fg=TEXT,
            hover_bg="#526479",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.cancel_button.grid(row=1, column=5, padx=(8, 0), pady=(10, 0))

        options = tk.Frame(controls, bg=PANEL_BG)
        options.grid(row=2, column=0, columnspan=6, sticky="w", pady=(10, 0))
        ToggleOption(
            options,
            text="Buscar también en subcarpetas",
            variable=self.recursive_var,
            command=self.start_scan,
        ).pack(side=tk.LEFT)
        ToggleOption(
            options,
            text="Mostrar archivos ocultos",
            variable=self.show_hidden_var,
            command=self.start_scan,
        ).pack(side=tk.LEFT, padx=(8, 0))

        status = tk.Frame(self.root, bg=WINDOW_BG, padx=18)
        status.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        tk.Label(status, textvariable=self.summary_var, bg=WINDOW_BG, fg=ACCENT, anchor="w").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        tk.Label(status, textvariable=self.status_var, bg=WINDOW_BG, fg=MUTED, anchor="e").pack(side=tk.RIGHT)

        content = tk.Frame(self.root, bg=PANEL_BG, padx=8, pady=8)
        content.grid(row=3, column=0, sticky="nsew", padx=18, pady=(0, 6))
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(0, weight=1)
        self._configure_tree_style()
        self.tree = ttk.Treeview(
            content,
            style="FileViewer.Treeview",
            columns=("name", "kind", "size", "modified", "location"),
            show="headings",
            selectmode="browse",
        )
        for column, title in (
            ("name", "Nombre"),
            ("kind", "Tipo"),
            ("size", "Tamaño"),
            ("modified", "Modificado"),
            ("location", "Ubicación"),
        ):
            self.tree.heading(column, text=title, anchor="w")
        self.tree.column("name", width=290, minwidth=180, stretch=True)
        self.tree.column("kind", width=135, minwidth=95, stretch=False)
        self.tree.column("size", width=105, minwidth=85, stretch=False, anchor="e")
        self.tree.column("modified", width=145, minwidth=120, stretch=False)
        self.tree.column("location", width=390, minwidth=180, stretch=True)
        vertical = ttk.Scrollbar(content, orient=tk.VERTICAL, command=self.tree.yview)
        horizontal = ttk.Scrollbar(content, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<<TreeviewSelect>>", lambda _event: self._update_action_state())
        self.tree.bind("<Double-1>", lambda _event: self.activate_selected())
        self.tree.bind("<Return>", lambda _event: self.activate_selected())

        footer = tk.Frame(self.root, bg=WINDOW_BG, padx=18, pady=8)
        footer.grid(row=4, column=0, sticky="ew")
        self.activate_button = FlatButton(
            footer,
            text="Abrir / entrar",
            command=self.activate_selected,
            bg=ACCENT,
            fg=WINDOW_BG,
            hover_bg=ACCENT_HOVER,
            disabled_bg="#1b3d37",
            padx=11,
            pady=5,
        )
        self.activate_button.pack(side=tk.LEFT)
        self.system_open_button = FlatButton(
            footer,
            text="Abrir con el sistema",
            command=self.open_selected_with_system,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=11,
            pady=5,
        )
        self.system_open_button.pack(side=tk.LEFT, padx=(8, 0))
        self.copy_path_button = FlatButton(
            footer,
            text="Copiar ruta",
            command=self.copy_selected_path,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=11,
            pady=5,
        )
        self.copy_path_button.pack(side=tk.LEFT, padx=(8, 0))
        FlatButton(
            footer,
            text="Cerrar",
            command=self.close,
            bg="#3a4758",
            fg=TEXT,
            hover_bg="#526479",
            padx=11,
            pady=5,
        ).pack(side=tk.RIGHT)
        self._update_action_state()

    def _configure_tree_style(self) -> None:
        style = ttk.Style(self.root)
        style.configure(
            "FileViewer.Treeview",
            background=PANEL_ALT,
            fieldbackground=PANEL_ALT,
            foreground=TEXT,
            rowheight=27,
            bordercolor=BORDER,
        )
        style.map(
            "FileViewer.Treeview",
            background=[("selected", "#2a5e6d")],
            foreground=[("selected", TEXT)],
        )
        style.configure(
            "FileViewer.Treeview.Heading",
            background="#263954",
            foreground=TEXT,
            relief=tk.FLAT,
        )
        style.map("FileViewer.Treeview.Heading", background=[("active", "#31445e")])

    def start_scan(self) -> None:
        try:
            directory = resolve_directory(self.path_var.get())
        except (OSError, ValueError) as exc:
            self.status_var.set(str(exc))
            messagebox.showerror("Visor de archivos", str(exc), parent=self.root)
            return

        self.current_directory = directory
        self.path_var.set(str(directory))
        self._stop_event.set()
        self._generation += 1
        generation = self._generation
        stop_event = threading.Event()
        self._stop_event = stop_event
        query = self.search_var.get().strip()
        recursive = bool(query and self.recursive_var.get())
        show_hidden = self.show_hidden_var.get()
        self._scanning = True
        self._clear_entries()
        if self.recursive_var.get() and not query:
            self.status_var.set("Escribe un texto para buscar también dentro de subcarpetas.")
        elif recursive:
            self.status_var.set("Buscando en subcarpetas…")
        elif query:
            self.status_var.set("Filtrando la carpeta actual…")
        else:
            self.status_var.set("Leyendo la carpeta actual…")
        self.summary_var.set("Los resultados aparecerán uno a uno.")
        self._update_action_state()

        def worker() -> None:
            try:
                result = scan_file_entries(
                    directory,
                    query=query,
                    recursive=recursive,
                    show_hidden=show_hidden,
                    on_entry=lambda entry: self._messages.put(("entry", generation, entry)),
                    on_progress=lambda message: self._messages.put(("progress", generation, message)),
                    should_stop=stop_event.is_set,
                )
            except (OSError, ValueError) as exc:
                self._messages.put(("error", generation, str(exc)))
                return
            self._messages.put(("done", generation, result))

        threading.Thread(target=worker, name="is-os-file-viewer", daemon=True).start()

    def cancel_scan(self) -> None:
        if not self._scanning:
            return
        self._stop_event.set()
        self._generation += 1
        self._scanning = False
        self.status_var.set("Búsqueda cancelada. Se conservan los resultados que ya se mostraron.")
        self._update_action_state()

    def _poll_messages(self) -> None:
        if self._closed:
            return
        processed = 0
        deadline = time.monotonic() + FRAME_BUDGET_SECONDS
        while processed < EVENTS_PER_TICK and time.monotonic() < deadline:
            try:
                kind, generation, payload = self._messages.get_nowait()
            except queue.Empty:
                break
            processed += 1
            if generation != self._generation:
                continue
            if kind == "entry":
                self._append_entry(payload)  # type: ignore[arg-type]
            elif kind == "progress":
                self.status_var.set(str(payload))
            elif kind == "error":
                self._scanning = False
                self.status_var.set(str(payload))
                self._update_action_state()
            elif kind == "done":
                self._finish_scan(payload)  # type: ignore[arg-type]
        try:
            self.root.after(POLL_INTERVAL_MS, self._poll_messages)
        except tk.TclError:
            pass

    def _append_entry(self, entry: FileEntry) -> None:
        item_id = f"entry-{self._next_item_id}"
        self._next_item_id += 1
        location = entry.relative_path.rpartition("/")[0] or "."
        self.tree.insert(
            "",
            tk.END,
            iid=item_id,
            values=(entry.name, entry.kind, format_size(entry.size_bytes), format_timestamp(entry.modified_at), location),
        )
        self._entry_by_item[item_id] = entry
        self.summary_var.set(f"{len(self._entry_by_item)} elemento(s) encontrado(s)…")

    def _finish_scan(self, result: FileScanResult) -> None:
        self._scanning = False
        self._sort_by_name()
        count = len(result.entries)
        folders = sum(entry.is_directory for entry in result.entries)
        suffix = ""
        if result.limited:
            suffix = f" · Se muestran como máximo {MAX_RESULTS} resultados"
        elif result.stopped:
            suffix = " · Búsqueda detenida"
        self.summary_var.set(f"{count} elemento(s) · {folders} carpeta(s){suffix}")
        if result.warnings:
            self.status_var.set(f"Terminado con {len(result.warnings)} aviso(s).")
        elif not count:
            self.status_var.set("No se encontraron elementos con ese nombre.")
        else:
            self.status_var.set("Listo. Doble clic para entrar en una carpeta o abrir un archivo.")
        self._update_action_state()

    def _sort_by_name(self) -> None:
        sorted_items = sorted(
            self._entry_by_item.items(),
            key=lambda item: (not item[1].is_directory, _normalise(item[1].name)),
        )
        for index, (item_id, _entry) in enumerate(sorted_items):
            self.tree.move(item_id, "", index)

    def _clear_entries(self) -> None:
        for item_id in self.tree.get_children():
            self.tree.delete(item_id)
        self._entry_by_item.clear()
        self._next_item_id = 0

    def _selected_entry(self) -> FileEntry | None:
        selection = self.tree.selection()
        return self._entry_by_item.get(selection[0]) if selection else None

    def activate_selected(self) -> None:
        entry = self._selected_entry()
        if entry is None:
            self.status_var.set("Selecciona un archivo o una carpeta.")
            return
        if entry.is_directory:
            self.search_var.set("")
            self.path_var.set(str(entry.path))
            self.start_scan()
            return
        self.open_selected_with_system()

    def open_selected_with_system(self) -> None:
        entry = self._selected_entry()
        if entry is None:
            self.status_var.set("Selecciona un archivo o una carpeta.")
            return
        try:
            open_path(entry.path)
        except OSError as exc:
            self.status_var.set(f"No se pudo abrir {entry.name}: {exc}")
            return
        self.status_var.set(f"Abierto con el sistema: {entry.name}")

    def copy_selected_path(self) -> None:
        entry = self._selected_entry()
        if entry is None:
            self.status_var.set("Selecciona un archivo o una carpeta.")
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(str(entry.path))
            self.root.update_idletasks()
        except tk.TclError as exc:
            self.status_var.set(f"No se pudo copiar la ruta: {exc}")
            return
        self.status_var.set("Ruta copiada al portapapeles.")

    def go_home(self) -> None:
        self.path_var.set(str(Path.home()))
        self.start_scan()

    def go_up(self) -> None:
        parent = self.current_directory.parent
        if parent == self.current_directory:
            return
        self.path_var.set(str(parent))
        self.start_scan()

    def choose_directory(self) -> None:
        selected = filedialog.askdirectory(
            parent=self.root,
            title="Elegir carpeta para explorar",
            initialdir=str(self.current_directory),
            mustexist=True,
        )
        if not selected:
            return
        self.path_var.set(selected)
        self.start_scan()

    def _update_action_state(self) -> None:
        has_selection = self._selected_entry() is not None
        self.activate_button.set_enabled(has_selection)
        self.system_open_button.set_enabled(has_selection)
        self.copy_path_button.set_enabled(has_selection)
        self.cancel_button.set_enabled(self._scanning)
        self.up_button.set_enabled(self.current_directory.parent != self.current_directory)

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        self._closed = True
        self._stop_event.set()
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def main() -> None:
    root = tk.Tk()
    FileViewerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
