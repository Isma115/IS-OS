from __future__ import annotations

from pathlib import Path

from command_palette.platform_actions import open_path


def execute(command_id, parameters, raw_text, context):
    if command_id == "read_file":
        return _read_file(parameters["archivo"])
    if command_id == "open_file":
        return _open_file(parameters["archivo"])
    if command_id == "open_directory":
        return _open_directory(parameters["directorio"])
    raise ValueError(f"Comando no soportado: {command_id}")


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
