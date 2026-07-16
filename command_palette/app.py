from __future__ import annotations

import argparse
import queue
import tkinter as tk
from pathlib import Path

from .addon_loader import load_addons
from .applications import ApplicationIndex, RunningApplicationIndex
from .favorites import FavoritePathStore
from .global_python import load_global_python_commands, python_scripts_addon_dir
from .history import CommandHistoryStore
from .hotkey import GlobalRightShiftDoubleListener
from .ui import FloatingCommandWindow


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Floating command palette")
    parser.add_argument("--addons-dir", default="addons", help="Directorio de addons")
    parser.add_argument("--visible", action="store_true", help="Mostrar ventana al arrancar")
    parser.add_argument("--no-global-hotkey", action="store_true", help="No iniciar listener global")
    parser.add_argument(
        "--no-python-addons",
        action="store_true",
        help="No cargar los scripts Python integrados en addons de IS-OS",
    )
    args = parser.parse_args(argv)

    app_root = Path(__file__).resolve().parent.parent
    addons_dir = (app_root / args.addons_dir).resolve()
    commands, load_errors = load_addons(addons_dir)
    if not args.no_python_addons:
        python_addons_dir = python_scripts_addon_dir(addons_dir)
        python_commands, python_errors = load_global_python_commands(python_addons_dir)
        commands.extend(python_commands)
        load_errors.extend(python_errors)
    favorite_store = FavoritePathStore(app_root / "data" / "favorite_paths.json")
    favorite_store.ensure_standard_directories()
    history_store = CommandHistoryStore(app_root / "data" / "history.json")
    application_index = ApplicationIndex()
    running_application_index = RunningApplicationIndex()

    root = tk.Tk()
    root.withdraw()

    trigger_queue: "queue.Queue[None]" = queue.Queue()
    window = FloatingCommandWindow(
        root,
        app_root,
        commands,
        load_errors,
        trigger_queue,
        favorite_store,
        history_store,
        application_index,
        running_application_index,
    )

    listener = None
    if not args.no_global_hotkey:
        listener = GlobalRightShiftDoubleListener(lambda: trigger_queue.put(None))
        listener_error = listener.start()
        if listener_error:
            window.status_var.set(listener_error)
            window.show()

    if args.visible:
        window.show()

    try:
        root.mainloop()
    finally:
        if listener is not None:
            listener.stop()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
