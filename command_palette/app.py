from __future__ import annotations

import argparse
import os
import queue
import sys
import tkinter as tk
from pathlib import Path

from .addon_loader import load_addons
from .applications import ApplicationIndex, RunningApplicationIndex
from .favorites import FavoritePathStore
from .global_python import load_global_python_commands, python_scripts_addon_dir
from .history import CommandHistoryStore
from .hotkey import GlobalRightShiftListener
from .runtime_paths import initialize_writable_root, resource_root, writable_root
from .script_availability import ScriptAvailabilityStore
from .ui import FloatingCommandWindow


def main(argv: list[str] | None = None) -> int:
    arguments = list(sys.argv[1:] if argv is None else argv)
    if arguments and arguments[0] == "--is-os-python-runner":
        from .global_python_runner import main as runner_main

        return runner_main(arguments[1:])
    if arguments and arguments[0] == "--is-os-embedded-script":
        from .global_python_runner import run_embedded_script

        if len(arguments) < 2:
            raise SystemExit("Falta el script Python integrado.")
        return run_embedded_script(Path(arguments[1]), arguments[2:])

    parser = argparse.ArgumentParser(description="Floating command palette")
    parser.add_argument("--addons-dir", default="addons", help="Directorio de addons")
    parser.add_argument("--visible", action="store_true", help="Mostrar ventana al arrancar")
    parser.add_argument("--no-global-hotkey", action="store_true", help="No iniciar listener global")
    parser.add_argument(
        "--no-python-addons",
        action="store_true",
        help="No cargar los scripts Python integrados en addons de IS-OS",
    )
    args = parser.parse_args(arguments)

    resources = resource_root()
    app_root = writable_root(resources)
    initialize_writable_root(resources, app_root)
    os.environ.setdefault("IS_OS_DATA_ROOT", str(app_root))
    os.environ.setdefault("IS_OS_RESOURCE_ROOT", str(resources))

    addons_dir = (resources / args.addons_dir).resolve()
    python_addons_dir = python_scripts_addon_dir(addons_dir)
    script_availability_store = ScriptAvailabilityStore(
        app_root / "data" / "script_availability.json"
    )
    commands, load_errors = load_addons(addons_dir)
    if not args.no_python_addons:
        python_commands, python_errors = load_global_python_commands(
            python_addons_dir,
            script_availability_store,
        )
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
        resources,
        script_availability_store=script_availability_store,
        python_scripts_dir=python_addons_dir,
        python_addons_enabled=not args.no_python_addons,
    )

    listener = None
    if not args.no_global_hotkey:
        listener = GlobalRightShiftListener(lambda: trigger_queue.put(None))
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
        window.close()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
