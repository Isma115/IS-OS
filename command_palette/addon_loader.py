from __future__ import annotations

import importlib.util
import json
from pathlib import Path
from types import ModuleType
from typing import Iterable

from .models import CommandDefinition, LoadedCommand, ParameterDefinition


class AddonLoadError(Exception):
    pass


def load_addons(addons_dir: Path) -> tuple[list[LoadedCommand], list[str]]:
    commands: list[LoadedCommand] = []
    errors: list[str] = []
    addons_dir.mkdir(parents=True, exist_ok=True)

    # Addon discovery is a shallow read of one small directory.  Keep it
    # local so starting the palette does not spawn/build the directory-search
    # worker before the user has searched for a file or application.
    for addon_dir in _addon_dirs(addons_dir):
        try:
            commands.extend(load_addon(addon_dir))
        except Exception as exc:  # Keep other addons available if one is broken.
            errors.append(f"{addon_dir.name}: {exc}")

    return commands, errors


def _addon_dirs(addons_dir: Path) -> list[Path]:
    try:
        return sorted(
            (path for path in addons_dir.iterdir() if path.is_dir()),
            key=lambda path: path.name.casefold(),
        )
    except OSError:
        return []


def load_addon(addon_dir: Path) -> list[LoadedCommand]:
    manifest_path = addon_dir / "manifest.json"
    commands_path = addon_dir / "commands.json"

    if not manifest_path.exists():
        raise AddonLoadError("falta manifest.json")
    if not commands_path.exists():
        raise AddonLoadError("falta commands.json")

    manifest = _load_json(manifest_path)
    commands_data = _load_json(commands_path)

    addon_id = _require_str(manifest, "id", manifest_path)
    handler_file = _require_str(manifest, "handler", manifest_path)
    handler_path = (addon_dir / handler_file).resolve()
    if not handler_path.exists():
        raise AddonLoadError(f"falta handler {handler_file!r}")

    module = _load_module(addon_id, handler_path)
    execute = getattr(module, "execute", None)
    if not callable(execute):
        raise AddonLoadError("handler.py debe exponer execute(command_id, parameters, raw_text, context)")
    suggest = getattr(module, "suggest", None)
    if suggest is not None and not callable(suggest):
        raise AddonLoadError("suggest debe ser callable si existe")

    loaded: list[LoadedCommand] = []
    for item in _require_list(commands_data, "commands", commands_path):
        command_id = _require_str(item, "id", commands_path)
        title = _require_str(item, "title", commands_path)
        examples = _load_invocation_patterns(item, "examples", commands_path)
        if not examples:
            raise AddonLoadError(f"comando {command_id!r} no declara examples")
        aliases = _load_invocation_patterns(item, "aliases", commands_path)

        params = tuple(_load_parameters(item.get("parameters", []), commands_path))
        definition = CommandDefinition(
            addon_id=addon_id,
            command_id=command_id,
            title=title,
            description=str(item.get("description", "")),
            examples=examples,
            parameters=params,
            aliases=aliases,
        )
        loaded.append(LoadedCommand(definition=definition, handler=execute, addon_dir=addon_dir, suggester=suggest))

    return loaded


def _load_invocation_patterns(item: dict, key: str, source: Path) -> tuple[str, ...]:
    raw = item.get(key, [])
    if not isinstance(raw, list):
        raise AddonLoadError(f"{source}: {key} debe ser una lista")
    return tuple(_require_text_value(value, key[:-1], source) for value in raw)


def _load_parameters(raw: object, source: Path) -> Iterable[ParameterDefinition]:
    if not isinstance(raw, list):
        raise AddonLoadError(f"{source}: parameters debe ser una lista")

    for item in raw:
        if not isinstance(item, dict):
            raise AddonLoadError(f"{source}: cada parametro debe ser un objeto")
        name = _require_str(item, "name", source)
        label = str(item.get("label") or name)
        required = bool(item.get("required", True))
        kind = str(item.get("type") or item.get("kind") or "text").strip().lower()
        if kind not in {"text", "path", "file", "directory"}:
            raise AddonLoadError(f"{source}: tipo de parametro no soportado {kind!r}")
        yield ParameterDefinition(name=name, label=label, required=required, kind=kind)


def _load_json(path: Path) -> dict:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise AddonLoadError(f"{path.name} no es JSON valido: {exc}") from exc

    if not isinstance(data, dict):
        raise AddonLoadError(f"{path.name} debe contener un objeto JSON")
    return data


def _load_module(addon_id: str, handler_path: Path) -> ModuleType:
    module_name = f"command_palette_addon_{addon_id}"
    spec = importlib.util.spec_from_file_location(module_name, handler_path)
    if spec is None or spec.loader is None:
        raise AddonLoadError(f"no se puede cargar {handler_path}")

    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _require_str(data: dict, key: str, source: Path) -> str:
    value = data.get(key)
    if not isinstance(value, str) or not value.strip():
        raise AddonLoadError(f"{source}: falta texto obligatorio {key!r}")
    return value.strip()


def _require_list(data: dict, key: str, source: Path) -> list:
    value = data.get(key)
    if not isinstance(value, list):
        raise AddonLoadError(f"{source}: falta lista obligatoria {key!r}")
    return value


def _require_text_value(value: object, key: str, source: Path) -> str:
    if not isinstance(value, str) or not value.strip():
        raise AddonLoadError(f"{source}: {key!r} debe ser texto no vacio")
    return value.strip()
