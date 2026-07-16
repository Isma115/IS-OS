"""Metadata handler for scripts discovered dynamically by IS-OS."""


def execute(command_id, parameters, raw_text, context):
    raise RuntimeError(f"Comando dinamico no registrado: {command_id}")
