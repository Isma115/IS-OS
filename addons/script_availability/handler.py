from __future__ import annotations


def execute(command_id, parameters, raw_text, context):
    if command_id != "open_script_availability":
        raise ValueError(f"Comando no soportado: {command_id}")
    editor = getattr(context, "script_availability_editor", None)
    if not callable(editor):
        raise RuntimeError("La ventana de scripts disponibles no está disponible.")
    editor()
    return "Ventana de scripts disponibles abierta."
