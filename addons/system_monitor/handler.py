from __future__ import annotations

import importlib.util
from pathlib import Path
import sys


def _load_monitor_window():
    module_name = "command_palette_addon_system_monitor_window"
    existing = sys.modules.get(module_name)
    if existing is not None:
        return existing

    path = Path(__file__).with_name("monitor_window.py")
    spec = importlib.util.spec_from_file_location(module_name, path)
    if spec is None or spec.loader is None:
        raise RuntimeError("No se pudo cargar la ventana de diagnostico.")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def execute(command_id, parameters, raw_text, context):
    if command_id != "execution_diagnostics":
        raise ValueError(f"Comando no soportado: {command_id}")

    _load_monitor_window().open_system_monitor(context.root_window)
    return "Diagnostico de ejecucion abierto. El analisis se actualiza automaticamente."
