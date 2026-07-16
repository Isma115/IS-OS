from __future__ import annotations

from command_palette.platform_actions import (
    clear_clipboard,
    copy_path_to_clipboard,
    get_clipboard_text,
    open_url,
    set_clipboard_text,
)


def execute(command_id, parameters, raw_text, context):
    if command_id == "copy_path":
        path = copy_path_to_clipboard(parameters["ruta"])
        return f"Ruta copiada al portapapeles: {path}"

    if command_id == "read_clipboard":
        text = get_clipboard_text()
        if not text:
            return "El portapapeles esta vacio."
        if len(text) > 12000:
            return text[:12000] + "\n\n... contenido truncado ..."
        return text

    if command_id == "open_clipboard_url":
        url = open_url(get_clipboard_text())
        return f"URL del portapapeles abierta: {url}"

    if command_id == "clear_clipboard":
        clear_clipboard()
        return "Portapapeles limpiado."

    if command_id == "uppercase_text":
        text = parameters["texto"].upper()
        set_clipboard_text(text)
        return text

    raise ValueError(f"Comando no soportado: {command_id}")
