from __future__ import annotations

from pathlib import Path

from command_palette.favorites import parse_aliases


def execute(command_id, parameters, raw_text, context):
    store = context.favorite_paths
    if store is None:
        raise RuntimeError("No se encontro la tienda de rutas preferidas.")

    if command_id == "add_favorite_path":
        aliases = parse_aliases(parameters["alias"])
        favorite = store.add(parameters["ruta"], aliases)
        return f"Ruta preferida guardada: {favorite.name} -> {favorite.path}"

    if command_id == "delete_favorite_path":
        key = parameters["alias"].strip()
        if store.delete(key):
            return f"Ruta preferida eliminada: {key}"
        return f"No se encontro ninguna ruta preferida para: {key}"

    if command_id == "list_favorite_paths":
        favorites = store.list()
        if not favorites:
            return "No hay rutas preferidas guardadas."
        return "\n".join(_format_favorite(item) for item in favorites)

    raise ValueError(f"Comando no soportado: {command_id}")


def _format_favorite(item) -> str:
    aliases = ", ".join(item.aliases)
    marker = "directorio" if item.kind == "directory" else "archivo" if item.kind == "file" else "ruta"
    return f"- {aliases} [{marker}]: {Path(item.path)}"
