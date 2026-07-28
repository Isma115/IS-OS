from __future__ import annotations

import bz2
import gzip
import lzma
import os
import queue
import shutil
import stat
import subprocess
import tarfile
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path, PurePosixPath, PureWindowsPath
import zipfile

from command_palette.models import ParameterSuggestion
from command_palette.platform_actions import open_path


_SIZE_SCAN_POLL_INTERVAL_MS = 16
_SIZE_SCAN_EVENTS_PER_TICK = 128
_SIZE_SCAN_FRAME_BUDGET_SECONDS = 0.008
_SIZE_SCAN_SUMMARY_INTERVAL = 32
_SIZE_REPORT_COLUMN_TITLES = {
    "#0": "Elemento",
    "kind": "Tipo",
    "size": "Tamaño",
    "bytes": "Bytes",
    "relative": "Ruta relativa",
}


def execute(command_id, parameters, raw_text, context):
    if command_id == "create_txt":
        return _create_txt()
    if command_id == "read_file":
        return _read_file(parameters["archivo"])
    if command_id == "open_file":
        return _open_file(parameters["archivo"])
    if command_id == "find_file":
        return _find_file(parameters["archivo"], context)
    if command_id == "open_directory":
        return _open_directory(parameters["directorio"])
    if command_id == "show_sizes":
        return _show_sizes(parameters["directorio"], context)
    if command_id in {"decompress_rar", "decompress_file"}:
        return _decompress_file(parameters["archivo"])
    if command_id == "compress_archive":
        return _compress_archive(
            parameters["formato"],
            parameters.get("archivo", ""),
            context,
        )
    raise ValueError(f"Comando no soportado: {command_id}")


def suggest(command_id, parameters, raw_text, context):
    if command_id != "find_file":
        return []

    query = parameters.get("archivo", "").strip()
    if Path(query).expanduser().exists():
        return []

    store = getattr(context, "favorite_paths", None)
    if store is None:
        return []

    return [
        ParameterSuggestion(
            parameter="archivo",
            value=match.path,
            label=Path(match.path).name,
            description=match.path,
            score=match.score,
        )
        for match in store.match_referenced_paths(query, kind="file", limit=6, min_score=0.35)
    ]


def _create_txt() -> str:
    window = tk.Toplevel()
    window.title("Crear TXT")
    window.geometry("720x500")
    window.minsize(480, 320)
    window.configure(bg="#202124")

    content = tk.Frame(window, bg="#202124", padx=12, pady=12)
    content.pack(fill=tk.BOTH, expand=True)

    text = tk.Text(
        content,
        wrap=tk.WORD,
        bg="#111315",
        fg="#e8eaed",
        insertbackground="#e8eaed",
        relief=tk.FLAT,
        borderwidth=0,
        highlightthickness=1,
        highlightbackground="#3c4043",
        highlightcolor="#8ab4f8",
        font=("Menlo", 13),
        undo=True,
    )
    text.pack(fill=tk.BOTH, expand=True)

    buttons = tk.Frame(content, bg="#202124")
    buttons.pack(fill=tk.X, pady=(12, 0))

    result = {"message": "Creacion de TXT cancelada."}

    def cancel() -> None:
        window.destroy()

    def save() -> None:
        selected = filedialog.asksaveasfilename(
            parent=window,
            title="Guardar txt",
            defaultextension=".txt",
            filetypes=(("Archivos de texto", "*.txt"), ("Todos los archivos", "*.*")),
        )
        if not selected:
            return

        path = Path(selected).expanduser().resolve()
        try:
            path.write_text(text.get("1.0", tk.END + "-1c"), encoding="utf-8")
        except OSError as exc:
            messagebox.showerror("Crear txt", f"No se pudo guardar el archivo:\n{exc}", parent=window)
            return

        result["message"] = f"TXT guardado: {path}"
        window.destroy()

    save_button = _make_action_button(
        buttons,
        text="Guardar",
        command=save,
        bg="#8ab4f8",
        fg="#202124",
        hover_bg="#aecbfa",
    )
    save_button.pack(side=tk.RIGHT)

    cancel_button = _make_action_button(
        buttons,
        text="Cancelar",
        command=cancel,
        bg="#3c4043",
        fg="#f1f3f4",
        hover_bg="#5f6368",
    )
    cancel_button.pack(side=tk.RIGHT, padx=(0, 8))

    window.protocol("WM_DELETE_WINDOW", cancel)
    window.transient()
    window.grab_set()
    text.focus_set()
    window.wait_window()
    return result["message"]


def _make_action_button(
    parent: tk.Misc,
    *,
    text: str,
    command,
    bg: str,
    fg: str,
    hover_bg: str,
) -> tk.Label:
    """Create a theme-independent button that renders consistently on macOS."""
    button = tk.Label(
        parent,
        text=text,
        bg=bg,
        fg=fg,
        cursor="hand2",
        font=("Arial", 12, "bold"),
        padx=18,
        pady=8,
        takefocus=True,
    )

    def activate(_event=None):
        command()
        return "break"

    button.bind("<Button-1>", activate)
    button.bind("<Return>", activate)
    button.bind("<space>", activate)
    button.bind("<Enter>", lambda _event: button.configure(bg=hover_bg))
    button.bind("<Leave>", lambda _event: button.configure(bg=bg))
    button.bind("<FocusIn>", lambda _event: button.configure(highlightthickness=1, highlightbackground="#8ab4f8"))
    button.bind("<FocusOut>", lambda _event: button.configure(highlightthickness=0))
    return button


def _read_file(value: str) -> str:
    path = _resolve_path(value)
    if not path.exists():
        raise FileNotFoundError(f"No existe el archivo: {path}")
    if not path.is_file():
        raise IsADirectoryError(f"No es un archivo: {path}")

    data = path.read_text(encoding="utf-8", errors="replace")
    if len(data) > 12000:
        return data[:12000] + "\n\n... contenido truncado ..."
    return data


def _open_file(value: str) -> str:
    path = _resolve_path(value)
    if not path.exists():
        raise FileNotFoundError(f"No existe el archivo: {path}")
    if not path.is_file():
        raise IsADirectoryError(f"No es un archivo: {path}")
    open_path(path)
    return f"Archivo abierto: {path}"


def _find_file(value: str, context) -> str:
    path = Path(value).expanduser()
    if path.exists() and path.is_file():
        resolved = path.resolve()
        open_path(resolved)
        return f"Archivo encontrado y abierto: {resolved}"

    store = getattr(context, "favorite_paths", None)
    if store is None:
        raise RuntimeError("No se encontro la tienda de rutas preferidas.")

    matches = store.match_referenced_paths(value, kind="file", limit=8, min_score=0.25)
    if not matches:
        return f"No se encontraron archivos en rutas preferidas para: {value}"

    best = matches[0]
    if best.score >= 0.72:
        open_path(best.path)
        return f"Archivo encontrado y abierto: {best.path}"

    lines = ["Archivos encontrados:"]
    for match in matches:
        lines.append(f"- {Path(match.path).name}: {match.path} ({match.score:.0%})")
    return "\n".join(lines)


def _open_directory(value: str) -> str:
    path = _resolve_path(value)
    if not path.exists():
        raise FileNotFoundError(f"No existe el directorio: {path}")
    if not path.is_dir():
        raise NotADirectoryError(f"No es un directorio: {path}")
    open_path(path)
    return f"Directorio abierto: {path}"


class _SizeEntry:
    __slots__ = ("path", "kind", "size_bytes")

    def __init__(self, path: Path, kind: str, size_bytes: int) -> None:
        self.path = path
        self.kind = kind
        self.size_bytes = size_bytes


def _show_sizes(value: str, context=None) -> str:
    directory = _resolve_path(value)
    if not directory.exists():
        raise FileNotFoundError(f"No existe el directorio: {directory}")
    if not directory.is_dir():
        raise NotADirectoryError(f"No es un directorio: {directory}")

    parent = getattr(context, "root_window", None) if context is not None else None
    if parent is not None:
        _SizeReportWindow(parent, directory)
        return f"Ventana de tamaños abierta: {directory}"

    entries, total, errors = _collect_size_entries(directory)
    return _build_size_report(directory, _direct_size_entries(directory, entries), total, errors)


def _build_size_report(
    directory: Path,
    entries: list[_SizeEntry],
    total: int,
    errors: list[str],
) -> str:
    folders = sum(entry.kind == "carpeta" for entry in entries)
    files = sum(entry.kind != "carpeta" for entry in entries)

    lines = [
        f"Tamaños en disco: {directory}",
        f"Total: {_format_size(total)} ({total:,} bytes)",
        f"Elementos directos: {files} fichero(s), {folders} carpeta(s)",
        "",
    ]
    for entry in sorted(entries, key=lambda entry: entry.path.relative_to(directory).parts):
        relative_path = _relative_entry_path(entry.path, directory)
        lines.append(f"{entry.kind.upper():8} {_format_size(entry.size_bytes):>10}  {relative_path}")

    if errors:
        lines.extend(("", "Avisos:", *(f"- {error}" for error in errors)))
    return "\n".join(lines)


class _SizeReportWindow:
    """Display a directory size scan without blocking the command palette."""

    def __init__(self, parent, directory: Path) -> None:
        self.directory = directory
        self.window = tk.Toplevel(parent)
        self.window.title(f"Tamaños · {directory.name or directory}")
        self.window.geometry("1050x700")
        self.window.minsize(720, 440)
        self.window.configure(bg="#202124")
        self.window.transient(parent)
        self.window.protocol("WM_DELETE_WINDOW", self.close)

        self.summary_var = tk.StringVar(value="Calculando tamaños...")
        self.status_var = tk.StringVar(value="Leyendo el directorio...")
        self._messages: "queue.Queue[tuple[str, int, object]]" = queue.Queue()
        self._generation = 0
        self._closed = False
        self._live_entries: dict[Path, _SizeEntry] = {}
        self._tree_ids: dict[Path, str] = {}
        self._next_tree_id = 0
        self._shown_folders = 0
        self._shown_files = 0
        self._sort_column: str | None = None
        self._sort_descending = False
        self._last_entries: list[_SizeEntry] = []
        self._last_total = 0
        self._last_errors: list[str] = []

        self._build_ui()
        self._start_scan()
        self.window.after(_SIZE_SCAN_POLL_INTERVAL_MS, self._poll_scan)
        self.window.after(80, self._bring_to_front)

    def _build_ui(self) -> None:
        self.window.grid_columnconfigure(0, weight=1)
        self.window.grid_rowconfigure(2, weight=1)

        header = tk.Frame(self.window, bg="#202124", padx=18, pady=14)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text="Recuento de tamaños",
            bg="#202124",
            fg="#f1f3f4",
            font=("Arial", 18, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=str(self.directory),
            bg="#202124",
            fg="#bdc1c6",
            font=("Menlo", 10),
            anchor="w",
        ).pack(fill=tk.X, pady=(4, 0))

        summary = tk.Frame(self.window, bg="#292a2d", padx=12, pady=9)
        summary.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        tk.Label(
            summary,
            textvariable=self.summary_var,
            bg="#292a2d",
            fg="#8ab4f8",
            anchor="w",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Label(
            summary,
            textvariable=self.status_var,
            bg="#292a2d",
            fg="#bdc1c6",
            anchor="e",
        ).pack(side=tk.RIGHT)

        content = tk.Frame(self.window, bg="#292a2d", padx=8, pady=8)
        content.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 8))
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            content,
            columns=("kind", "size", "bytes", "relative"),
            show="tree headings",
            selectmode="browse",
        )
        for column, anchor in (("#0", "w"), ("kind", "w"), ("size", "e"), ("bytes", "e"), ("relative", "w")):
            self.tree.heading(
                column,
                text=_SIZE_REPORT_COLUMN_TITLES[column],
                anchor=anchor,
                command=lambda selected_column=column: self._sort_by_column(selected_column),
            )
        self.tree.column("#0", width=330, minwidth=180, stretch=True)
        self.tree.column("kind", width=100, minwidth=80, stretch=False)
        self.tree.column("size", width=120, minwidth=100, stretch=False, anchor="e")
        self.tree.column("bytes", width=130, minwidth=110, stretch=False, anchor="e")
        self.tree.column("relative", width=300, minwidth=160, stretch=True)
        scrollbar = ttk.Scrollbar(content, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        warnings = tk.Frame(self.window, bg="#202124", padx=18)
        warnings.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        self.warning_text = tk.Text(
            warnings,
            height=3,
            wrap=tk.WORD,
            bg="#111315",
            fg="#f1f3f4",
            insertbackground="#f1f3f4",
            relief=tk.FLAT,
            state=tk.DISABLED,
        )
        self.warning_text.pack(fill=tk.X)

        buttons = tk.Frame(self.window, bg="#202124", padx=18)
        buttons.grid(row=4, column=0, sticky="ew", pady=(0, 12))
        _make_action_button(
            buttons,
            text="Actualizar",
            command=self._start_scan,
            bg="#8ab4f8",
            fg="#202124",
            hover_bg="#aecbfa",
        ).pack(side=tk.LEFT)
        _make_action_button(
            buttons,
            text="Copiar informe",
            command=self._copy_report,
            bg="#3c4043",
            fg="#f1f3f4",
            hover_bg="#5f6368",
        ).pack(side=tk.LEFT, padx=(8, 0))
        _make_action_button(
            buttons,
            text="Abrir directorio",
            command=lambda: open_path(self.directory),
            bg="#3c4043",
            fg="#f1f3f4",
            hover_bg="#5f6368",
        ).pack(side=tk.LEFT, padx=(8, 0))
        _make_action_button(
            buttons,
            text="Cerrar",
            command=self.close,
            bg="#3c4043",
            fg="#f1f3f4",
            hover_bg="#5f6368",
        ).pack(side=tk.RIGHT)

    def _start_scan(self) -> None:
        self._generation += 1
        generation = self._generation
        while True:
            try:
                self._messages.get_nowait()
            except queue.Empty:
                break
        self._live_entries.clear()
        self._tree_ids.clear()
        self._next_tree_id = 0
        self._shown_folders = 0
        self._shown_files = 0
        self._last_entries = []
        self._last_total = 0
        self._last_errors = []
        self.summary_var.set("Calculando tamaños...")
        self.status_var.set("Leyendo el directorio...")
        self._set_warnings("")
        for item in self.tree.get_children():
            self.tree.delete(item)

        thread = threading.Thread(
            target=self._scan_in_background,
            args=(generation,),
            name="is-os-size-scan",
            daemon=True,
        )
        thread.start()

    def _scan_in_background(self, generation: int) -> None:
        try:
            def publish(entry: _SizeEntry) -> None:
                # Only the selected directory's direct children belong in the
                # list.  Nested entries still take part in the size calculation.
                if entry.path.parent != self.directory:
                    return
                # Queue an immutable-in-practice snapshot. Folder entries are
                # emitted once when entered and again with their final size;
                # otherwise a fast scan could mutate the first event before
                # Tk has had a chance to display it.
                snapshot = _SizeEntry(entry.path, entry.kind, entry.size_bytes)
                self._messages.put(("entry", generation, snapshot))

            entries, total, errors = _collect_size_entries(self.directory, on_entry=publish)
            self._messages.put(("done", generation, (entries, total, errors)))
        except Exception as exc:  # Keep failures inside the report window.
            self._messages.put(("error", generation, str(exc)))

    def _poll_scan(self) -> None:
        if self._closed:
            return
        processed = 0
        needs_sort = False
        started_at = time.perf_counter()
        while (
            processed < _SIZE_SCAN_EVENTS_PER_TICK
            and time.perf_counter() - started_at < _SIZE_SCAN_FRAME_BUDGET_SECONDS
        ):
            try:
                message_type, generation, payload = self._messages.get_nowait()
            except queue.Empty:
                break
            processed += 1
            if generation != self._generation:
                continue
            if message_type == "entry":
                self._display_entry(payload)
                needs_sort = True
            elif message_type == "done":
                entries, total, errors = payload
                self._finish_scan(entries, total, errors)
            elif message_type == "error":
                self.summary_var.set("No se pudo completar el recuento.")
                self.status_var.set("Error")
                self._set_warnings(str(payload))

        if needs_sort and self._sort_column is not None:
            self._sort_visible_entries()

        try:
            self.window.after(_SIZE_SCAN_POLL_INTERVAL_MS, self._poll_scan)
        except tk.TclError:
            return

    def _display_entry(self, entry: _SizeEntry) -> None:
        self._live_entries[entry.path] = entry
        item_id = self._tree_ids.get(entry.path)
        is_new_entry = item_id is None
        values = (
            entry.kind,
            _format_size(entry.size_bytes),
            f"{entry.size_bytes:,}",
            _relative_entry_path(entry.path, self.directory),
        )
        if is_new_entry:
            item_id = f"size_{self._next_tree_id}"
            self._next_tree_id += 1
            self._tree_ids[entry.path] = item_id
            self.tree.insert(
                self._tree_ids.get(entry.path.parent, ""),
                "end",
                iid=item_id,
                text=entry.path.name or str(entry.path),
                values=values,
                open=True,
            )
        else:
            self.tree.item(item_id, values=values)

        if not is_new_entry:
            return

        if entry.kind == "carpeta":
            self._shown_folders += 1
        else:
            self._shown_files += 1
        shown_entries = len(self._live_entries)
        if shown_entries == 1 or shown_entries % _SIZE_SCAN_SUMMARY_INTERVAL == 0:
            self._refresh_live_summary(shown_entries)

    def _refresh_live_summary(self, shown_entries: int) -> None:
        root_entry = self._live_entries.get(self.directory)
        partial_total = root_entry.size_bytes if root_entry is not None else 0
        self.summary_var.set(
            f"Procesando: {_format_size(partial_total)} ({partial_total:,} bytes) · "
            f"{self._shown_files} fichero(s) · {self._shown_folders} carpeta(s)"
        )
        self.status_var.set(f"Mostrados {shown_entries} elementos")

    def _sort_by_column(self, column: str) -> None:
        if self._sort_column == column:
            self._sort_descending = not self._sort_descending
        else:
            self._sort_column = column
            self._sort_descending = False
        self._update_sort_headings()
        self._sort_visible_entries()

    def _sort_visible_entries(self) -> None:
        if self._sort_column is None:
            return
        ordered_entries = sorted(
            self._live_entries.values(),
            key=lambda entry: _size_entry_sort_key(entry, self.directory, self._sort_column),
            reverse=self._sort_descending,
        )
        for index, entry in enumerate(ordered_entries):
            item_id = self._tree_ids.get(entry.path)
            if item_id is not None:
                self.tree.move(item_id, "", index)

    def _update_sort_headings(self) -> None:
        for column, title in _SIZE_REPORT_COLUMN_TITLES.items():
            indicator = ""
            if column == self._sort_column:
                indicator = " ▼" if self._sort_descending else " ▲"
            self.tree.heading(column, text=f"{title}{indicator}")

    def _finish_scan(
        self,
        entries: list[_SizeEntry],
        total: int,
        errors: list[str],
    ) -> None:
        self._last_entries = _direct_size_entries(self.directory, entries)
        self._last_total = total
        self._last_errors = errors
        folders = sum(entry.kind == "carpeta" for entry in self._last_entries)
        files = sum(entry.kind != "carpeta" for entry in self._last_entries)
        self.summary_var.set(
            f"Total: {_format_size(total)} ({total:,} bytes) · "
            f"{files} fichero(s) · {folders} carpeta(s)"
        )
        self.status_var.set(f"Recuento terminado · {len(self._last_entries)} elementos directos")
        self._set_warnings("\n".join(f"Aviso: {error}" for error in errors))
        self._sort_visible_entries()

    def _copy_report(self) -> None:
        if not self._last_entries:
            self.status_var.set("Espera a que termine el recuento.")
            return
        report = _build_size_report(
            self.directory,
            self._last_entries,
            self._last_total,
            self._last_errors,
        )
        try:
            self.window.clipboard_clear()
            self.window.clipboard_append(report)
            self.window.update()
            self.status_var.set("Informe copiado al portapapeles")
        except tk.TclError as exc:
            self.status_var.set(f"No se pudo copiar el informe: {exc}")

    def _set_warnings(self, value: str) -> None:
        self.warning_text.configure(state=tk.NORMAL)
        self.warning_text.delete("1.0", tk.END)
        if value:
            self.warning_text.insert(tk.END, value)
        self.warning_text.configure(state=tk.DISABLED)

    def _bring_to_front(self) -> None:
        try:
            self.window.lift()
            self.window.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        self._closed = True
        try:
            self.window.destroy()
        except tk.TclError:
            pass


def _collect_size_entries(directory: Path, on_entry=None) -> tuple[list[_SizeEntry], int, list[str]]:
    """Collect each entry's allocated disk space without following symlinks."""
    entries: list[_SizeEntry] = []
    errors: list[str] = []
    total = _scan_size_entry(directory, entries, errors, on_entry=on_entry)
    return entries, total, errors


def _direct_size_entries(directory: Path, entries: list[_SizeEntry]) -> list[_SizeEntry]:
    """Return the elements that belong directly to the selected directory."""
    return [entry for entry in entries if entry.path.parent == directory]


def _size_entry_sort_key(entry: _SizeEntry, directory: Path, column: str) -> int | str:
    if column in {"size", "bytes"}:
        return entry.size_bytes
    if column == "kind":
        return entry.kind.casefold()
    if column == "relative":
        return _relative_entry_path(entry.path, directory).casefold()
    return entry.path.name.casefold()


def _scan_size_entry(
    path: Path,
    entries: list[_SizeEntry],
    errors: list[str],
    on_entry=None,
    *,
    file_stat: os.stat_result | None = None,
    existing_entry: _SizeEntry | None = None,
) -> int:
    if file_stat is None:
        try:
            file_stat = path.lstat()
        except OSError as exc:
            errors.append(f"No se pudo leer {path}: {exc}")
            return 0

    size = _allocated_size(file_stat)
    if not stat.S_ISDIR(file_stat.st_mode):
        kind = "enlace" if stat.S_ISLNK(file_stat.st_mode) else "fichero"
        if existing_entry is None:
            entry = _SizeEntry(path, kind, size)
            entries.append(entry)
            if on_entry is not None:
                on_entry(entry)
        else:
            existing_entry.size_bytes = size
        return size

    if existing_entry is None:
        folder_entry = _SizeEntry(path, "carpeta", size)
        entries.append(folder_entry)
        if on_entry is not None:
            on_entry(folder_entry)
    else:
        folder_entry = existing_entry
        folder_entry.size_bytes = size

    child_folders: list[tuple[Path, os.stat_result, _SizeEntry]] = []

    try:
        with os.scandir(path) as scanner:
            for child in scanner:
                child_path = Path(child.path)
                try:
                    child_stat = child.stat(follow_symlinks=False)
                except OSError as exc:
                    errors.append(f"No se pudo leer {child_path}: {exc}")
                    continue

                child_size = _allocated_size(child_stat)
                if stat.S_ISDIR(child_stat.st_mode):
                    child_entry = _SizeEntry(child_path, "carpeta", child_size)
                    entries.append(child_entry)
                    if on_entry is not None:
                        on_entry(child_entry)
                    child_folders.append((child_path, child_stat, child_entry))
                    continue

                kind = "enlace" if stat.S_ISLNK(child_stat.st_mode) else "fichero"
                child_entry = _SizeEntry(child_path, kind, child_size)
                entries.append(child_entry)
                if on_entry is not None:
                    on_entry(child_entry)
                size += child_size
    except OSError as exc:
        errors.append(f"No se pudo leer {path}: {exc}")
        return size

    for child_path, child_stat, child_entry in child_folders:
        size += _scan_size_entry(
            child_path,
            entries,
            errors,
            on_entry=on_entry,
            file_stat=child_stat,
            existing_entry=child_entry,
        )
    folder_entry.size_bytes = size
    if on_entry is not None:
        on_entry(folder_entry)
    return size


def _allocated_size(file_stat: os.stat_result) -> int:
    """Return allocated bytes when available, falling back to apparent size."""
    if hasattr(file_stat, "st_blocks"):
        # POSIX st_blocks is measured in 512-byte blocks, including macOS.
        return int(file_stat.st_blocks) * 512
    return int(file_stat.st_size)


def _format_size(size_bytes: int) -> str:
    size = float(size_bytes)
    units = ("B", "KiB", "MiB", "GiB", "TiB", "PiB")
    for unit in units:
        if abs(size) < 1024 or unit == units[-1]:
            if unit == "B":
                return f"{int(size)} B"
            return f"{size:.2f} {unit}"
        size /= 1024
    return f"{size_bytes} B"


def _relative_entry_path(path: Path, directory: Path) -> str:
    relative = path.relative_to(directory)
    return "." if not relative.parts else relative.as_posix()


def _decompress_file(value: str) -> str:
    archive = _resolve_path(value)
    if not archive.exists():
        raise FileNotFoundError(f"No existe el archivo: {archive}")
    if not archive.is_file():
        raise IsADirectoryError(f"No es un archivo: {archive}")

    archive_format = _detect_archive_format(archive)
    if archive_format in {"gz", "bz2", "xz"}:
        return _decompress_stream(archive, archive_format)

    rarfile = _load_rarfile() if archive_format == "rar" else None
    destination = _create_extraction_directory(archive)
    try:
        if archive_format == "zip":
            extracted_files = _extract_zip(archive, destination)
        elif archive_format == "tar":
            extracted_files = _extract_tar(archive, destination)
        elif archive_format == "rar":
            extracted_files = _extract_rar(archive, destination, rarfile)
        else:  # pragma: no cover - _detect_archive_format validates this branch.
            raise ValueError(f"Formato no soportado: {archive_format}")
    except ValueError:
        shutil.rmtree(destination, ignore_errors=True)
        raise
    except Exception as exc:
        shutil.rmtree(destination, ignore_errors=True)
        detail = str(exc).strip() or exc.__class__.__name__
        if exc.__class__.__name__ in {"RarCannotExec", "RarExecError", "NoRarFile"}:
            detail = "no se encontró un motor de extracción (instala bsdtar, unar, unrar o 7-Zip)"
        raise RuntimeError(f"No se pudo descomprimir {archive.name}: {detail}") from exc

    return (
        f"Archivo descomprimido: {archive}\n"
        f"Formato: {archive_format.upper()}\n"
        f"Destino: {destination}\n"
        f"Ficheros extraídos: {extracted_files}"
    )


def _decompress_rar(value: str) -> str:
    """Backward-compatible name for callers of the former RAR-only command."""
    return _decompress_file(value)


def _compress_archive(format_value: str, value: str = "", context=None) -> str:
    archive_format = _normalize_compression_format(format_value)
    source_value = value.strip()
    if not source_value:
        source_value = _choose_compression_source(context)
        if not source_value:
            return "Compresión cancelada."

    raw_source = Path(source_value).expanduser()
    if raw_source.is_symlink():
        raise ValueError(f"No se pueden comprimir enlaces simbólicos: {raw_source}")

    source = raw_source.resolve()
    if not source.exists():
        raise FileNotFoundError(f"No existe el archivo o directorio: {source}")
    if not source.is_file() and not source.is_dir():
        raise ValueError(f"No es un archivo o directorio compatible: {source}")

    entries = list(_compression_entries(source))
    destination = _create_compression_file(source, archive_format)
    try:
        if archive_format == "zip":
            _write_zip_archive(destination, entries)
        else:
            _write_rar_archive(destination, source)
    except Exception:
        destination.unlink(missing_ok=True)
        raise

    return (
        f"Archivo comprimido: {destination}\n"
        f"Formato: {archive_format.upper()}\n"
        f"Origen: {source}\n"
        f"Entradas comprimidas: {len(entries)}"
    )


def _normalize_compression_format(value: str) -> str:
    archive_format = value.strip().lower().lstrip(".")
    if archive_format not in {"zip", "rar"}:
        raise ValueError("Formato no válido. Usa ZIP o RAR.")
    return archive_format


def _choose_compression_source(context=None) -> str:
    parent = getattr(context, "root_window", None) if context is not None else None
    return filedialog.askopenfilename(
        parent=parent,
        title="Seleccionar archivo para comprimir",
        filetypes=(("Todos los archivos", "*.*"),),
    )


def _compression_entries(source: Path):
    if source.is_file():
        yield source, source.name
        return

    paths = [source, *source.rglob("*")]
    paths.sort(key=lambda path: path.relative_to(source.parent).as_posix().casefold())
    for path in paths:
        if path.is_symlink():
            raise ValueError(f"No se pueden comprimir enlaces simbólicos: {path}")
        if not path.is_file() and not path.is_dir():
            raise ValueError(f"Elemento no compatible dentro del directorio: {path}")
        yield path, path.relative_to(source.parent).as_posix()


def _create_compression_file(source: Path, archive_format: str) -> Path:
    suffix = f".{archive_format}"
    base_name = source.stem if source.is_file() else source.name
    candidate = source.parent / f"{base_name}{suffix}"
    counter = 2
    while candidate.exists():
        candidate = source.parent / f"{base_name}_{counter}{suffix}"
        counter += 1
    return candidate


def _write_zip_archive(destination: Path, entries) -> None:
    with zipfile.ZipFile(destination, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path, archive_name in entries:
            archive.write(path, arcname=archive_name)


def _write_rar_archive(destination: Path, source: Path) -> None:
    executable = _find_rar_compressor()
    if executable is None:
        raise RuntimeError(
            "No se encontró un compresor RAR. Instala 'rar' o WinRAR y vuelve a intentarlo."
        )

    command = [executable, "a", "-r", str(destination), source.name]

    try:
        result = subprocess.run(
            command,
            cwd=str(source.parent),
            capture_output=True,
            text=True,
            check=False,
        )
    except OSError as exc:
        raise RuntimeError(f"No se pudo iniciar el compresor RAR: {exc}") from exc

    if result.returncode != 0:
        detail = (result.stderr or result.stdout).strip() or f"código {result.returncode}"
        raise RuntimeError(f"No se pudo comprimir en RAR: {detail}")
    if not destination.is_file():
        raise RuntimeError("El compresor RAR terminó sin crear el archivo de salida.")


def _find_rar_compressor() -> str | None:
    for name in ("rar", "Rar", "winrar", "WinRAR"):
        executable = shutil.which(name)
        if executable:
            return executable
    return None


def _detect_archive_format(archive: Path) -> str:
    if zipfile.is_zipfile(archive):
        return "zip"
    if tarfile.is_tarfile(archive):
        return "tar"
    if _has_rar_signature(archive) or archive.suffix.lower() == ".rar":
        return "rar"
    if archive.suffix.lower() in {".gz", ".bz2", ".xz"}:
        return archive.suffix.lower()[1:]
    raise ValueError(
        f"No se reconoce el formato comprimido de {archive.name}. "
        "Formatos admitidos: ZIP, TAR, GZ, BZ2, XZ y RAR."
    )


def _has_rar_signature(archive: Path) -> bool:
    try:
        with archive.open("rb") as stream:
            signature = stream.read(8)
    except OSError:
        return False
    return signature.startswith((b"Rar!\x1a\x07\x00", b"Rar!\x1a\x07\x01\x00"))


def _extract_zip(archive: Path, destination: Path) -> int:
    extracted_files = 0
    with zipfile.ZipFile(archive) as zip_archive:
        members = zip_archive.infolist()
        targets = [(_safe_archive_target(destination, member.filename), member) for member in members]
        for target, member in targets:
            if member.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue

            target.parent.mkdir(parents=True, exist_ok=True)
            with zip_archive.open(member) as source, target.open("wb") as output:
                shutil.copyfileobj(source, output, length=1024 * 1024)
            extracted_files += 1
    return extracted_files


def _extract_tar(archive: Path, destination: Path) -> int:
    extracted_files = 0
    with tarfile.open(archive, mode="r:*") as tar_archive:
        members = tar_archive.getmembers()
        targets = [(_safe_archive_target(destination, member.name), member) for member in members]
        for target, member in targets:
            if member.isdir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            if not member.isreg():
                raise ValueError(f"El archivo contiene un enlace o elemento no regular: {member.name!r}")

            source = tar_archive.extractfile(member)
            if source is None:
                raise RuntimeError(f"No se pudo leer el elemento: {member.name}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with source, target.open("wb") as output:
                shutil.copyfileobj(source, output, length=1024 * 1024)
            extracted_files += 1
    return extracted_files


def _extract_rar(archive: Path, destination: Path, rarfile) -> int:
    extracted_files = 0
    with rarfile.RarFile(str(archive)) as rar_archive:
        members = rar_archive.infolist()
        targets = [(_safe_archive_target(destination, member.filename), member) for member in members]
        for target, member in targets:
            if member.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue

            target.parent.mkdir(parents=True, exist_ok=True)
            with rar_archive.open(member) as source, target.open("wb") as output:
                shutil.copyfileobj(source, output, length=1024 * 1024)
            extracted_files += 1
    return extracted_files


def _decompress_stream(archive: Path, compression: str) -> str:
    opener = {"gz": gzip.open, "bz2": bz2.open, "xz": lzma.open}[compression]
    destination = _create_decompressed_file(archive)
    try:
        with opener(archive, "rb") as source, destination.open("wb") as output:
            shutil.copyfileobj(source, output, length=1024 * 1024)
    except Exception as exc:
        destination.unlink(missing_ok=True)
        detail = str(exc).strip() or exc.__class__.__name__
        raise RuntimeError(f"No se pudo descomprimir {archive.name}: {detail}") from exc
    return (
        f"Archivo descomprimido: {archive}\n"
        f"Formato: {compression.upper()}\n"
        f"Destino: {destination}\n"
        "Ficheros extraídos: 1"
    )


def _load_rarfile():
    try:
        import rarfile
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "Falta la dependencia 'rarfile'. Instálala con: pip install rarfile"
        ) from exc
    return rarfile


def _create_extraction_directory(archive: Path) -> Path:
    base = _archive_base_path(archive)
    if not base.name:
        base = archive.parent / "extraido"
    candidate = base
    suffix = 2
    while True:
        try:
            candidate.mkdir()
        except FileExistsError:
            candidate = base.with_name(f"{base.name}_{suffix}")
            suffix += 1
            continue
        return candidate


def _safe_archive_target(destination: Path, member_name: str) -> Path:
    normalized = str(member_name).replace("\\", "/")
    relative = PurePosixPath(normalized)
    windows_relative = PureWindowsPath(normalized)
    if (
        not normalized
        or "\x00" in normalized
        or relative.is_absolute()
        or windows_relative.drive
        or ".." in relative.parts
        or not relative.parts
    ):
        raise ValueError(f"Ruta no segura dentro del archivo comprimido: {member_name!r}")

    target = destination.joinpath(*relative.parts)
    try:
        target.resolve().relative_to(destination.resolve())
    except ValueError as exc:
        raise ValueError(f"Ruta no segura dentro del archivo comprimido: {member_name!r}") from exc
    return target


def _create_decompressed_file(archive: Path) -> Path:
    base = _archive_base_path(archive)
    if not base.name:
        base = archive.parent / "descomprimido"
    candidate = base
    suffix = 2
    while candidate.exists():
        candidate = base.with_name(f"{base.stem}_{suffix}{base.suffix}")
        suffix += 1
    return candidate


def _archive_base_path(archive: Path) -> Path:
    lower_name = archive.name.lower()
    for suffix in (".tar.gz", ".tar.bz2", ".tar.xz"):
        if lower_name.endswith(suffix):
            return archive.with_name(archive.name[: -len(suffix)])
    return archive.with_suffix("")


def _resolve_path(value: str) -> Path:
    return Path(value).expanduser().resolve()
