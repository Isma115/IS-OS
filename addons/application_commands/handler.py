from __future__ import annotations

from pathlib import Path

from command_palette.models import ParameterSuggestion
from command_palette.platform_actions import (
    close_application,
    is_application_path,
    is_python_script_path,
    open_application,
)


def execute(command_id, parameters, raw_text, context):
    application = parameters["aplicacion"]
    if command_id == "open_application":
        resolved = _resolve_application(application, context)
        open_application(resolved)
        if is_python_script_path(resolved):
            return f"Fichero Python ejecutado: {resolved}"
        return f"Aplicacion abierta: {resolved}"

    if command_id == "close_application":
        resolved = _resolve_running_application(application, context)
        if not close_application(resolved):
            raise RuntimeError(f"No se pudo cerrar la aplicacion: {application}")
        return f"Aplicacion cerrada: {resolved}"

    raise ValueError(f"Comando no soportado: {command_id}")


def suggest(command_id, parameters, raw_text, context):
    if command_id == "open_application":
        index = getattr(context, "application_index", None)
        query = parameters.get("aplicacion", "").strip()
        if Path(query).expanduser().exists() and not is_application_path(query):
            return []
        suggestions = _suggest_from_favorites(getattr(context, "favorite_paths", None), query)
        suggestions.extend(_suggest_from_index(index, query))
        return suggestions[:6]

    if command_id == "close_application":
        index = getattr(context, "running_application_index", None)
        query = parameters.get("aplicacion", "").strip()
        if Path(query).expanduser().exists():
            return []
        return _suggest_from_index(index, query)

    return []


def _suggest_from_index(index, query: str):
    if index is None:
        return []
    # Avoid loading/scanning the installed-application index for the first
    # character typed in the palette.  The command matcher can still surface
    # the command itself; application values become useful from two chars on.
    if len(query.strip()) < 2:
        return []

    return [
        ParameterSuggestion(
            parameter="aplicacion",
            value=match.application.path,
            label=match.application.name,
            description=match.application.path,
            score=match.score,
        )
        for match in index.match(query, limit=6, min_score=0.45)
    ]


def _suggest_from_favorites(store, query: str):
    if store is None or len(query.strip()) < 2:
        return []

    suggestions: list[ParameterSuggestion] = []
    for match in store.match_referenced_paths(query, kind="file", limit=20, min_score=0.82):
        if not is_python_script_path(match.path):
            continue
        suggestions.append(
            ParameterSuggestion(
                parameter="aplicacion",
                value=match.path,
                label=Path(match.path).name or match.path,
                description=match.path,
                score=match.score,
            )
        )
    return suggestions[:6]


def _resolve_application(application: str, context) -> str:
    path = Path(application).expanduser()
    if path.exists():
        if not is_application_path(path):
            raise ValueError(f"La ruta no es una aplicacion: {application}")
        return str(path.resolve())

    store = getattr(context, "favorite_paths", None)
    if store is not None:
        match = store.best_referenced_path(application, kind="file", min_score=0.72)
        if match is not None and is_python_script_path(match.path):
            return str(Path(match.path).expanduser().resolve())

    index = getattr(context, "application_index", None)
    if index is None:
        return application

    match = index.best_match(application, min_score=0.72)
    if match is None:
        return application
    return match.application.path


def _resolve_running_application(application: str, context) -> str:
    path = Path(application).expanduser()
    if path.exists():
        return str(path)

    index = getattr(context, "running_application_index", None)
    if index is None:
        return application

    match = index.best_match(application, min_score=0.72)
    if match is None:
        return application
    return match.application.path
