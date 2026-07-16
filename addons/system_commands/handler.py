from __future__ import annotations

from tkinter import messagebox

from command_palette.platform_actions import empty_trash, lock_screen


def execute(command_id, parameters, raw_text, context):
    if command_id == "lock_screen":
        lock_screen()
        return "Pantalla bloqueada."

    if command_id == "empty_trash":
        if not messagebox.askyesno(
            "Vaciar papelera",
            "Esta accion eliminara definitivamente el contenido de la papelera. ¿Quieres continuar?",
        ):
            return "Operacion cancelada."
        empty_trash()
        return "Papelera vaciada."

    raise ValueError(f"Comando no soportado: {command_id}")
