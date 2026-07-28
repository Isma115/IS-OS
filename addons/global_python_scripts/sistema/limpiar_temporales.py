#!/usr/bin/env python3
"""Localiza cachés, temporales y archivos antiguos antes de eliminarlos."""

from __future__ import annotations

from dataclasses import dataclass
import datetime as dt
import os
from pathlib import Path
import queue
import shutil
import stat
import sys
import tempfile
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Iterable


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
DANGER = "#a83f2c"
DANGER_HOVER = "#ca503b"
BORDER = "#263954"
MAX_PREVIEW_RESULTS = 3000
POLL_INTERVAL_MS = 40


@dataclass(frozen=True)
class CleanupRoot:
    path: Path
    category: str
    description: str


@dataclass(frozen=True)
class CleanupCandidate:
    path: Path
    category: str
    reason: str
    size_bytes: int
    modified_at: float

    @property
    def age_days(self) -> int:
        return max(0, int((time.time() - self.modified_at) // 86400))


@dataclass(frozen=True)
class ScanResult:
    candidates: tuple[CleanupCandidate, ...]
    warnings: tuple[str, ...]
    limited: bool

    @property
    def total_bytes(self) -> int:
        return sum(candidate.size_bytes for candidate in self.candidates)


def default_cleanup_roots(home: Path | None = None) -> tuple[CleanupRoot, ...]:
    """Return only user-oriented cache and temporary locations."""

    user_home = (home or Path.home()).expanduser()
    candidates: list[CleanupRoot] = []
    if sys.platform == "darwin":
        candidates.append(CleanupRoot(user_home / "Library" / "Caches", "Caché", "Cachés de usuario"))
    elif os.name == "nt":
        local_app_data = Path(os.environ.get("LOCALAPPDATA", user_home / "AppData" / "Local"))
        candidates.append(CleanupRoot(local_app_data / "Temp", "Temporal", "Temporales de usuario"))

    candidates.extend(
        (
            CleanupRoot(user_home / ".cache", "Caché", "Cachés de aplicaciones"),
            CleanupRoot(Path(tempfile.gettempdir()), "Temporal", "Directorio temporal actual"),
        )
    )

    roots: list[CleanupRoot] = []
    seen: set[Path] = set()
    for candidate in candidates:
        try:
            resolved = candidate.path.expanduser().resolve()
        except OSError:
            continue
        if resolved in seen or not resolved.is_dir():
            continue
        seen.add(resolved)
        roots.append(CleanupRoot(resolved, candidate.category, candidate.description))
    return tuple(roots)


def default_old_files_root(home: Path | None = None) -> Path | None:
    downloads = (home or Path.home()).expanduser() / "Downloads"
    return downloads.resolve() if downloads.is_dir() else None


def scan_cleanup_candidates(
    cleanup_roots: Iterable[CleanupRoot],
    old_files_root: Path | None,
    cache_age_days: int,
    old_files_age_days: int,
    *,
    max_results: int = MAX_PREVIEW_RESULTS,
    now: float | None = None,
    on_candidate: Callable[[CleanupCandidate], None] | None = None,
    on_progress: Callable[[str], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> ScanResult:
    """Find cleanup candidates without changing the filesystem.

    Cache and temporary roots are inspected one direct child at a time. The
    old file root is traversed recursively, but symlinks are always ignored.
    """

    timestamp = time.time() if now is None else now
    cache_cutoff = timestamp - max(0, cache_age_days) * 86400
    old_files_cutoff = timestamp - max(0, old_files_age_days) * 86400
    results: list[CleanupCandidate] = []
    warnings: list[str] = []
    seen: set[Path] = set()
    limited = False

    def stopped() -> bool:
        return should_stop is not None and should_stop()

    def add(candidate: CleanupCandidate) -> bool:
        nonlocal limited
        try:
            key = candidate.path.resolve()
        except OSError:
            key = candidate.path
        if key in seen:
            return True
        if len(results) >= max_results:
            limited = True
            return False
        seen.add(key)
        results.append(candidate)
        if on_candidate is not None:
            on_candidate(candidate)
        return True

    for root in cleanup_roots:
        if stopped() or limited:
            break
        if on_progress is not None:
            on_progress(f"Revisando {root.description}…")
        for candidate in _scan_cleanup_root(root, cache_cutoff, timestamp, warnings, stopped):
            if not add(candidate):
                break

    if old_files_root is not None and not stopped() and not limited:
        root = old_files_root.expanduser()
        if root.is_dir():
            if on_progress is not None:
                on_progress(f"Buscando archivos antiguos en {root}…")
            for candidate in _scan_old_files(root, old_files_cutoff, timestamp, warnings, stopped):
                if not add(candidate):
                    break
        else:
            warnings.append(f"No existe la carpeta para archivos antiguos: {root}")

    return ScanResult(tuple(results), tuple(warnings), limited)


def _scan_cleanup_root(
    root: CleanupRoot,
    cutoff: float,
    now: float,
    warnings: list[str],
    stopped: Callable[[], bool],
):
    try:
        children = root.path.iterdir()
        for child in children:
            if stopped():
                return
            try:
                child_stat = child.lstat()
            except OSError as exc:
                warnings.append(f"No se pudo leer {child}: {exc}")
                continue
            if stat.S_ISLNK(child_stat.st_mode) or not _is_owned_by_current_user(child_stat):
                continue
            if child_stat.st_mtime > cutoff:
                continue
            size = _path_size(child, stopped)
            age = max(0, int((now - child_stat.st_mtime) // 86400))
            yield CleanupCandidate(
                path=child.resolve(),
                category=root.category,
                reason=f"{root.description}; sin modificar desde hace {age} días",
                size_bytes=size,
                modified_at=child_stat.st_mtime,
            )
    except OSError as exc:
        warnings.append(f"No se pudo leer {root.path}: {exc}")


def _scan_old_files(
    root: Path,
    cutoff: float,
    now: float,
    warnings: list[str],
    stopped: Callable[[], bool],
):
    stack = [root.resolve()]
    while stack:
        if stopped():
            return
        directory = stack.pop()
        try:
            with os.scandir(directory) as scanner:
                for entry in scanner:
                    if stopped():
                        return
                    try:
                        if entry.is_symlink():
                            continue
                        item_stat = entry.stat(follow_symlinks=False)
                    except OSError as exc:
                        warnings.append(f"No se pudo leer {entry.path}: {exc}")
                        continue
                    item_path = Path(entry.path)
                    if stat.S_ISDIR(item_stat.st_mode):
                        stack.append(item_path)
                        continue
                    if not stat.S_ISREG(item_stat.st_mode) or item_stat.st_mtime > cutoff:
                        continue
                    age = max(0, int((now - item_stat.st_mtime) // 86400))
                    yield CleanupCandidate(
                        path=item_path.resolve(),
                        category="Antiguo",
                        reason=f"Archivo sin modificar desde hace {age} días",
                        size_bytes=_allocated_size(item_stat),
                        modified_at=item_stat.st_mtime,
                    )
        except OSError as exc:
            warnings.append(f"No se pudo leer {directory}: {exc}")


def _path_size(path: Path, stopped: Callable[[], bool]) -> int:
    total = 0
    stack = [path]
    while stack:
        if stopped():
            return total
        current = stack.pop()
        try:
            current_stat = current.lstat()
        except OSError:
            continue
        if stat.S_ISLNK(current_stat.st_mode):
            continue
        total += _allocated_size(current_stat)
        if not stat.S_ISDIR(current_stat.st_mode):
            continue
        try:
            with os.scandir(current) as scanner:
                for child in scanner:
                    if not child.is_symlink():
                        stack.append(Path(child.path))
        except OSError:
            continue
    return total


def _allocated_size(file_stat: os.stat_result) -> int:
    blocks = getattr(file_stat, "st_blocks", None)
    return int(blocks) * 512 if blocks is not None else int(file_stat.st_size)


def _is_owned_by_current_user(file_stat: os.stat_result) -> bool:
    if not hasattr(os, "getuid"):
        return True
    return int(file_stat.st_uid) == os.getuid()


def is_safe_cleanup_path(path: Path, allowed_roots: Iterable[Path]) -> bool:
    """Only allow a child of a scanned root, never the root itself."""

    try:
        resolved_path = path.resolve(strict=False)
    except OSError:
        return False
    for root in allowed_roots:
        try:
            resolved_root = root.resolve(strict=False)
            if resolved_path != resolved_root and resolved_path.is_relative_to(resolved_root):
                return True
        except OSError:
            continue
    return False


def delete_cleanup_path(path: Path, allowed_roots: Iterable[Path]) -> bool:
    """Permanently remove an explicitly previewed item after safety checks."""

    if not is_safe_cleanup_path(path, allowed_roots):
        raise ValueError(f"La ruta queda fuera de las ubicaciones analizadas: {path}")
    try:
        file_stat = path.lstat()
    except FileNotFoundError:
        return False
    if stat.S_ISLNK(file_stat.st_mode):
        raise ValueError(f"No se eliminan enlaces simbólicos: {path}")
    if stat.S_ISDIR(file_stat.st_mode):
        shutil.rmtree(path)
    elif stat.S_ISREG(file_stat.st_mode):
        path.unlink()
    else:
        raise ValueError(f"No se puede eliminar este tipo de elemento: {path}")
    return True


def format_size(size_bytes: int) -> str:
    size = float(size_bytes)
    for unit in ("B", "KiB", "MiB", "GiB", "TiB"):
        if size < 1024 or unit == "TiB":
            return f"{int(size)} B" if unit == "B" else f"{size:.2f} {unit}"
        size /= 1024
    return f"{size_bytes} B"


def format_timestamp(timestamp: float) -> str:
    return dt.datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M")


class TemporaryCleanerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Limpiar temporales")
        self.root.geometry("1220x760")
        self.root.minsize(860, 560)
        self.root.configure(bg=WINDOW_BG)
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(3, weight=1)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        default_old_root = default_old_files_root()
        self.old_root_var = tk.StringVar(value=str(default_old_root) if default_old_root else "")
        self.cache_days_var = tk.StringVar(value="7")
        self.old_days_var = tk.StringVar(value="90")
        self.summary_var = tk.StringVar(value="Aún no se ha realizado ningún análisis.")
        self.status_var = tk.StringVar(value="No se elimina nada durante el análisis.")
        self.warning_var = tk.StringVar()
        self._messages: "queue.Queue[tuple[str, int, object]]" = queue.Queue()
        self._generation = 0
        self._scanning = False
        self._deleting = False
        self._closed = False
        self._allowed_roots: tuple[Path, ...] = ()
        self._candidate_by_item: dict[str, CleanupCandidate] = {}
        self._item_by_path: dict[Path, str] = {}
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
            text="Limpiar temporales",
            bg=WINDOW_BG,
            fg=TEXT,
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Vista previa de cachés, temporales y archivos antiguos. "
                "El análisis no elimina nada; solo se borran los elementos seleccionados y confirmados."
            ),
            bg=WINDOW_BG,
            fg=MUTED,
            justify=tk.LEFT,
            anchor="w",
            wraplength=1120,
        ).pack(fill=tk.X, pady=(5, 0))

        controls = tk.Frame(self.root, bg=PANEL_BG, padx=14, pady=12)
        controls.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        controls.grid_columnconfigure(1, weight=1)
        tk.Label(controls, text="Carpeta de archivos antiguos", bg=PANEL_BG, fg=TEXT).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        tk.Entry(
            controls,
            textvariable=self.old_root_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=0, column=1, sticky="ew", pady=2)
        FlatButton(
            controls,
            text="Elegir carpeta",
            command=self.choose_old_files_root,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        ).grid(row=0, column=2, padx=(8, 0))

        age_controls = tk.Frame(controls, bg=PANEL_BG)
        age_controls.grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))
        tk.Label(age_controls, text="Cachés/temporales desde", bg=PANEL_BG, fg=TEXT).pack(side=tk.LEFT)
        tk.Entry(
            age_controls,
            textvariable=self.cache_days_var,
            width=7,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).pack(side=tk.LEFT, padx=(8, 4))
        tk.Label(age_controls, text="días · archivos antiguos desde", bg=PANEL_BG, fg=MUTED).pack(side=tk.LEFT)
        tk.Entry(
            age_controls,
            textvariable=self.old_days_var,
            width=7,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).pack(side=tk.LEFT, padx=(8, 4))
        tk.Label(age_controls, text="días", bg=PANEL_BG, fg=MUTED).pack(side=tk.LEFT)
        self.analyze_button = FlatButton(
            controls,
            text="Analizar",
            command=self.start_scan,
            bg=ACCENT,
            fg="#07111f",
            hover_bg=ACCENT_HOVER,
            padx=16,
            pady=5,
        )
        self.analyze_button.grid(row=1, column=2, padx=(8, 0), pady=(10, 0))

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
            style="TemporaryCleaner.Treeview",
            columns=("category", "name", "path", "size", "modified", "age"),
            show="headings",
            selectmode="extended",
        )
        headings = {
            "category": "Categoría",
            "name": "Elemento",
            "path": "Ruta",
            "size": "Tamaño",
            "modified": "Modificado",
            "age": "Antigüedad",
        }
        for column, title in headings.items():
            self.tree.heading(column, text=title, anchor="w")
        self.tree.column("category", width=100, minwidth=85, stretch=False)
        self.tree.column("name", width=220, minwidth=140, stretch=True)
        self.tree.column("path", width=470, minwidth=240, stretch=True)
        self.tree.column("size", width=105, minwidth=90, stretch=False, anchor="e")
        self.tree.column("modified", width=145, minwidth=125, stretch=False)
        self.tree.column("age", width=95, minwidth=75, stretch=False)
        vertical = ttk.Scrollbar(content, orient=tk.VERTICAL, command=self.tree.yview)
        horizontal = ttk.Scrollbar(content, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Double-1>", lambda _event: self.open_selected())
        self.tree.bind("<<TreeviewSelect>>", lambda _event: self._update_action_state())

        footer = tk.Frame(self.root, bg=WINDOW_BG, padx=18, pady=8)
        footer.grid(row=4, column=0, sticky="ew")
        self.open_button = FlatButton(
            footer,
            text="Abrir seleccionado",
            command=self.open_selected,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            padx=10,
            pady=5,
        )
        self.open_button.pack(side=tk.LEFT)
        self.delete_button = FlatButton(
            footer,
            text="Eliminar seleccionados",
            command=self.delete_selected,
            bg=DANGER,
            fg=TEXT,
            hover_bg=DANGER_HOVER,
            padx=10,
            pady=5,
        )
        self.delete_button.pack(side=tk.LEFT, padx=(8, 0))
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
        tk.Label(
            footer,
            textvariable=self.warning_var,
            bg=WINDOW_BG,
            fg="#f5bd68",
            anchor="w",
            justify=tk.LEFT,
            wraplength=770,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(16, 8))
        self._update_action_state()

    def _configure_tree_style(self) -> None:
        style = ttk.Style(self.root)
        style.configure(
            "TemporaryCleaner.Treeview",
            background=PANEL_ALT,
            fieldbackground=PANEL_ALT,
            foreground=TEXT,
            rowheight=26,
            bordercolor=BORDER,
        )
        style.map(
            "TemporaryCleaner.Treeview",
            background=[("selected", "#2a5e6d")],
            foreground=[("selected", TEXT)],
        )
        style.configure(
            "TemporaryCleaner.Treeview.Heading",
            background="#1b2d43",
            foreground=TEXT,
            relief=tk.FLAT,
        )

    def choose_old_files_root(self) -> None:
        selected = filedialog.askdirectory(parent=self.root, title="Carpeta para buscar archivos antiguos")
        if selected:
            self.old_root_var.set(str(Path(selected).resolve()))

    def start_scan(self) -> None:
        if self._scanning or self._deleting:
            return
        try:
            cache_days = _parse_days(self.cache_days_var.get(), "cachés y temporales")
            old_days = _parse_days(self.old_days_var.get(), "archivos antiguos")
            old_root_text = self.old_root_var.get().strip()
            old_root = Path(old_root_text).expanduser().resolve() if old_root_text else None
            if old_root is not None and not old_root.is_dir():
                raise ValueError(f"No existe la carpeta para archivos antiguos: {old_root}")
        except ValueError as exc:
            messagebox.showerror("Limpiar temporales", str(exc), parent=self.root)
            return

        roots = default_cleanup_roots()
        self._allowed_roots = tuple(root.path for root in roots) + ((old_root,) if old_root is not None else ())
        self._generation += 1
        generation = self._generation
        self._scanning = True
        self._clear_preview()
        self.status_var.set("Analizando ubicaciones seguras…")
        self.summary_var.set("Preparando la vista previa…")
        self.warning_var.set("")
        self._update_action_state()

        def worker() -> None:
            try:
                result = scan_cleanup_candidates(
                    roots,
                    old_root,
                    cache_days,
                    old_days,
                    on_candidate=lambda candidate: self._messages.put(("candidate", generation, candidate)),
                    on_progress=lambda message: self._messages.put(("progress", generation, message)),
                    should_stop=lambda: self._closed or generation != self._generation,
                )
                self._messages.put(("scan_done", generation, result))
            except Exception as exc:  # Keep scanning failures inside the window.
                self._messages.put(("scan_error", generation, str(exc)))

        threading.Thread(target=worker, name="is-os-temporary-cleaner", daemon=True).start()

    def _clear_preview(self) -> None:
        self._candidate_by_item.clear()
        self._item_by_path.clear()
        self._next_item_id = 0
        for item in self.tree.get_children():
            self.tree.delete(item)

    def _poll_messages(self) -> None:
        if self._closed:
            return
        try:
            for _ in range(80):
                try:
                    message_type, generation, payload = self._messages.get_nowait()
                except queue.Empty:
                    break
                if generation != self._generation:
                    continue
                if message_type == "candidate":
                    self._show_candidate(payload)
                elif message_type == "progress":
                    self.status_var.set(str(payload))
                elif message_type == "scan_done":
                    self._finish_scan(payload)
                elif message_type == "scan_error":
                    self._scanning = False
                    self.status_var.set("No se pudo completar el análisis.")
                    self.warning_var.set(str(payload))
                    self._update_action_state()
                elif message_type == "deleted":
                    self._remove_path(payload)
                elif message_type == "delete_done":
                    self._finish_delete(payload)
        finally:
            try:
                self.root.after(POLL_INTERVAL_MS, self._poll_messages)
            except tk.TclError:
                pass

    def _show_candidate(self, candidate: CleanupCandidate) -> None:
        if candidate.path in self._item_by_path:
            return
        item_id = f"candidate_{self._next_item_id}"
        self._next_item_id += 1
        self._candidate_by_item[item_id] = candidate
        self._item_by_path[candidate.path] = item_id
        self.tree.insert(
            "",
            "end",
            iid=item_id,
            values=(
                candidate.category,
                candidate.path.name,
                str(candidate.path),
                format_size(candidate.size_bytes),
                format_timestamp(candidate.modified_at),
                f"{candidate.age_days} días",
            ),
        )
        self._update_summary()

    def _finish_scan(self, result: ScanResult) -> None:
        self._scanning = False
        suffix = " · vista limitada a 3.000 elementos" if result.limited else ""
        self.status_var.set(f"Análisis terminado · {len(result.candidates)} elementos{suffix}")
        if result.warnings:
            preview = " · ".join(result.warnings[:2])
            extra = f" (+{len(result.warnings) - 2} avisos)" if len(result.warnings) > 2 else ""
            self.warning_var.set(preview + extra)
        self._update_summary()
        self._update_action_state()

    def _update_summary(self) -> None:
        candidates = tuple(self._candidate_by_item.values())
        self.summary_var.set(
            f"Vista previa: {len(candidates)} elemento(s) · {format_size(sum(item.size_bytes for item in candidates))}"
        )

    def _selected_candidates(self) -> list[CleanupCandidate]:
        return [self._candidate_by_item[item] for item in self.tree.selection() if item in self._candidate_by_item]

    def open_selected(self) -> None:
        selected = self._selected_candidates()
        if not selected:
            self.status_var.set("Selecciona un elemento para abrir su ubicación.")
            return
        try:
            open_path(selected[0].path)
        except OSError as exc:
            self.status_var.set(f"No se pudo abrir la ubicación: {exc}")

    def delete_selected(self) -> None:
        if self._scanning or self._deleting:
            return
        selected = self._selected_candidates()
        if not selected:
            self.status_var.set("Selecciona uno o varios elementos para eliminarlos.")
            return
        total = sum(item.size_bytes for item in selected)
        confirmed = messagebox.askyesno(
            "Eliminar elementos seleccionados",
            (
                f"Vas a eliminar permanentemente {len(selected)} elemento(s) "
                f"({format_size(total)}).\n\n"
                "Esta acción solo borra las filas que has seleccionado."
            ),
            parent=self.root,
            icon=messagebox.WARNING,
        )
        if not confirmed:
            return

        self._deleting = True
        self.status_var.set("Eliminando elementos seleccionados…")
        self.warning_var.set("")
        self._update_action_state()
        generation = self._generation
        allowed_roots = self._allowed_roots

        def worker() -> None:
            removed = 0
            errors: list[str] = []
            for candidate in selected:
                try:
                    if delete_cleanup_path(candidate.path, allowed_roots):
                        removed += 1
                        self._messages.put(("deleted", generation, candidate.path))
                except Exception as exc:
                    errors.append(f"{candidate.path.name}: {exc}")
            self._messages.put(("delete_done", generation, (removed, errors)))

        threading.Thread(target=worker, name="is-os-temporary-delete", daemon=True).start()

    def _remove_path(self, path: Path) -> None:
        item_id = self._item_by_path.pop(path, None)
        if item_id is None:
            return
        self._candidate_by_item.pop(item_id, None)
        try:
            self.tree.delete(item_id)
        except tk.TclError:
            pass
        self._update_summary()

    def _finish_delete(self, payload: tuple[int, list[str]]) -> None:
        removed, errors = payload
        self._deleting = False
        self.status_var.set(f"Limpieza terminada · {removed} elemento(s) eliminado(s)")
        if errors:
            self.warning_var.set(" · ".join(errors[:2]))
        self._update_action_state()

    def _update_action_state(self) -> None:
        busy = self._scanning or self._deleting
        has_selection = bool(self.tree.selection())
        self.analyze_button.set_enabled(not busy)
        self.open_button.set_enabled(not busy and has_selection)
        self.delete_button.set_enabled(not busy and has_selection)

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        self._closed = True
        self._generation += 1
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def _parse_days(value: str, label: str) -> int:
    try:
        days = int(value.strip())
    except ValueError as exc:
        raise ValueError(f"La antigüedad de {label} debe ser un número entero de días.") from exc
    if days < 0 or days > 36500:
        raise ValueError(f"La antigüedad de {label} debe estar entre 0 y 36500 días.")
    return days


def main() -> None:
    root = tk.Tk()
    TemporaryCleanerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
