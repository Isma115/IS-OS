from __future__ import annotations

import tempfile
from pathlib import Path
from tkinter import simpledialog

from command_palette.knowledge_base import KnowledgeBaseError, KnowledgeImageStore
from command_palette.screen_capture import ScreenCaptureError, select_and_capture


def execute(command_id, parameters, raw_text, context):
    if command_id != "capture_knowledge_image":
        raise ValueError(f"Comando no soportado: {command_id}")

    palette = getattr(context, "root_window", None)
    if palette is None:
        raise RuntimeError("No se encontró la ventana de IS-OS para iniciar la captura.")

    with tempfile.TemporaryDirectory(prefix="is-os-captura-") as temporary_directory:
        temporary_image = Path(temporary_directory) / "seleccion.png"
        try:
            region = select_and_capture(palette.winfo_toplevel(), palette, temporary_image)
        except ScreenCaptureError as exc:
            raise RuntimeError(str(exc)) from exc
        if region is None:
            return "Captura cancelada."

        name = simpledialog.askstring(
            "Guardar imagen en conocimiento",
            "Nombre de la imagen:",
            parent=palette,
        )
        if name is None:
            return "Captura descartada: no se indicó un nombre."
        store = KnowledgeImageStore(context.app_root / "data" / "knowledge_base")
        try:
            item = store.save_capture(temporary_image, name, (region.x, region.y, region.width, region.height))
        except KnowledgeBaseError as exc:
            raise RuntimeError(str(exc)) from exc
    return f"Imagen guardada en la base de conocimiento: {item['name']} -> {item['filename']}"
