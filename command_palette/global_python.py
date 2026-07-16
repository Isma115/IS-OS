from __future__ import annotations

from collections import Counter
import os
from pathlib import Path
import re
import subprocess
import sys

from .models import CommandDefinition, ExecutionContext, Handler, LoadedCommand


SCRIPTS_ADDON_NAME = "global_python_scripts"
PYTHON_EXECUTABLE_ENV = "IS_OS_PYTHON_SCRIPTS_EXECUTABLE"
LEGACY_PYTHON_EXECUTABLE_ENV = "IS_OS_GLOBAL_PYTHON_EXECUTABLE"
ADDON_ID = "global_python"


def python_scripts_addon_dir(addons_dir: Path) -> Path:
    return (addons_dir.expanduser().resolve() / SCRIPTS_ADDON_NAME).resolve()


def load_global_python_commands(scripts_dir: Path | None) -> tuple[list[LoadedCommand], list[str]]:
    if scripts_dir is None:
        return [], []

    resolved_scripts = scripts_dir.expanduser().resolve()
    if not resolved_scripts.is_dir():
        return [], [f"Scripts Python de IS-OS: no existe el addon {resolved_scripts}"]

    try:
        scripts = discover_python_scripts(resolved_scripts)
    except OSError as exc:
        return [], [f"Scripts Python de IS-OS: no se pudieron leer los scripts: {exc}"]

    if not scripts:
        return [], [f"Scripts Python de IS-OS: no hay herramientas .py en {resolved_scripts}"]

    labels = {script: humanize_name(script.stem) for script in scripts}
    duplicate_labels = {
        label
        for label, count in Counter(value.casefold() for value in labels.values()).items()
        if count > 1
    }

    commands: list[LoadedCommand] = []
    used_ids: set[str] = set()
    for script in scripts:
        relative_path = script.relative_to(resolved_scripts)
        label = labels[script]
        category = humanize_name(" ".join(relative_path.parent.parts))
        primary = f"Python {category} {label}" if label.casefold() in duplicate_labels else f"Python {label}"
        category_alias = f"Python {category} {label}"
        aliases = () if category_alias.casefold() == primary.casefold() else (category_alias,)
        command_id = _unique_command_id(relative_path, used_ids)
        used_ids.add(command_id)

        commands.append(
            LoadedCommand(
                definition=CommandDefinition(
                    addon_id=ADDON_ID,
                    command_id=command_id,
                    title=primary,
                    description=f"Abre la herramienta de IS-OS {relative_path.as_posix()}.",
                    examples=(primary,),
                    aliases=aliases,
                ),
                handler=_script_handler(script, resolved_scripts, primary),
                addon_dir=script.parent,
            )
        )

    return commands, []


def discover_python_scripts(scripts_dir: Path) -> list[Path]:
    """Return user-facing scripts, excluding addon infrastructure and caches."""
    resolved_scripts = scripts_dir.expanduser().resolve()
    scripts: list[Path] = []
    for path in resolved_scripts.rglob("*.py"):
        if (
            not path.is_file()
            or path.name == "__init__.py"
            or path.name.startswith(".")
            or "__pycache__" in path.parts
        ):
            continue
        resolved_path = path.resolve()
        try:
            relative_path = resolved_path.relative_to(resolved_scripts)
        except ValueError:
            continue
        # handler.py, config_store.py and ui_widgets.py live at addon root.
        if len(relative_path.parts) < 2:
            continue
        scripts.append(resolved_path)
    return sorted(
        scripts,
        key=lambda path: path.relative_to(resolved_scripts).as_posix().casefold(),
    )


def humanize_name(value: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[_-]+", " ", value)).strip()


def launch_python_script(
    script: Path,
    scripts_root: Path,
    app_root: Path,
    *,
    python_executable: str | Path | None = None,
) -> subprocess.Popen[bytes]:
    resolved_script = script.expanduser().resolve()
    resolved_scripts = scripts_root.expanduser().resolve()
    resolved_app = app_root.expanduser().resolve()
    if not resolved_script.is_file() or resolved_script.suffix.lower() != ".py":
        raise FileNotFoundError(f"No existe el script Python: {resolved_script}")
    try:
        relative_path = resolved_script.relative_to(resolved_scripts)
    except ValueError as exc:
        raise ValueError(f"El script no pertenece al addon de IS-OS: {resolved_script}") from exc
    if len(relative_path.parts) < 2:
        raise ValueError(f"El archivo no es una herramienta ejecutable del addon: {resolved_script}")

    runner = (resolved_app / "command_palette" / "global_python_runner.py").resolve()
    if not runner.is_file():
        raise FileNotFoundError(f"No existe el lanzador de scripts Python: {runner}")

    interpreter = resolve_python_executable(resolved_app, python_executable)
    command = [
        str(interpreter),
        str(runner),
        "--app-root",
        str(resolved_app),
        "--scripts-root",
        str(resolved_scripts),
        "--script",
        str(resolved_script),
    ]
    if os.name == "nt":
        creation_flag = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        return subprocess.Popen(command, cwd=str(resolved_app), creationflags=creation_flag)
    return subprocess.Popen(command, cwd=str(resolved_app), start_new_session=True)


def resolve_python_executable(app_root: Path, configured: str | Path | None = None) -> Path:
    raw_configured = (
        configured
        or os.environ.get(PYTHON_EXECUTABLE_ENV, "").strip()
        or os.environ.get(LEGACY_PYTHON_EXECUTABLE_ENV, "").strip()
    )
    if raw_configured:
        executable = Path(raw_configured).expanduser().absolute()
        if not executable.is_file():
            raise FileNotFoundError(f"No existe el interprete para los scripts Python: {executable}")
        return executable

    candidates = (
        app_root / ".venv" / "bin" / "python",
        app_root / "venv" / "bin" / "python",
        app_root / ".venv" / "Scripts" / "python.exe",
        app_root / "venv" / "Scripts" / "python.exe",
    )
    for candidate in candidates:
        if candidate.is_file():
            # Preserve a venv's python symlink so Python can find pyvenv.cfg.
            return candidate.absolute()
    return Path(sys.executable).absolute()


def _unique_command_id(relative_path: Path, used_ids: set[str]) -> str:
    raw = relative_path.with_suffix("").as_posix()
    base = re.sub(r"[^a-z0-9]+", "_", raw.casefold()).strip("_") or "script"
    if base not in used_ids:
        return base

    index = 2
    while f"{base}_{index}" in used_ids:
        index += 1
    return f"{base}_{index}"


def _script_handler(script: Path, scripts_root: Path, command_title: str) -> Handler:
    def execute(
        _command_id: str,
        _parameters: dict[str, str],
        _raw_text: str,
        context: ExecutionContext,
    ) -> str:
        launch_python_script(script, scripts_root, context.app_root)
        return f"Ventana abierta: {command_title}"

    return execute
