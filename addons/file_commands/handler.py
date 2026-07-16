from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from command_palette.models import ParameterSuggestion
from command_palette.platform_actions import open_path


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
    window.title("Crear txt")
    window.geometry("640x420")
    window.minsize(420, 260)
    window.configure(bg="#202124")

    text = tk.Text(
        window,
        wrap=tk.WORD,
        bg="#111315",
        fg="#e8eaed",
        insertbackground="#e8eaed",
        relief=tk.FLAT,
        undo=True,
    )
    text.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 8))

    buttons = tk.Frame(window, bg="#202124")
    buttons.pack(fill=tk.X, padx=10, pady=(0, 10))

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

    save_button = tk.Button(
        buttons,
        text="Guardar",
        command=save,
        bg="#3c4043",
        fg="#f1f3f4",
        activebackground="#5f6368",
        activeforeground="#ffffff",
        relief=tk.FLAT,
        padx=14,
        pady=6,
    )
    save_button.pack(side=tk.RIGHT)

    cancel_button = tk.Button(
        buttons,
        text="Cancelar",
        command=cancel,
        bg="#303134",
        fg="#f1f3f4",
        activebackground="#5f6368",
        activeforeground="#ffffff",
        relief=tk.FLAT,
        padx=14,
        pady=6,
    )
    cancel_button.pack(side=tk.RIGHT, padx=(0, 8))

    window.protocol("WM_DELETE_WINDOW", cancel)
    window.transient()
    window.grab_set()
    text.focus_set()
    window.wait_window()
    return result["message"]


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


def _resolve_path(value: str) -> Path:
    return Path(value).expanduser().resolve()
