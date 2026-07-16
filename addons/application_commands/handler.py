from __future__ import annotations

from pathlib import Path

from command_palette.models import ParameterSuggestion
from command_palette.platform_actions import close_application, open_application


def execute(command_id, parameters, raw_text, context):
    application = parameters["aplicacion"]
    if command_id == "open_application":
        resolved = _resolve_application(application, context)
        open_application(resolved)
        if Path(resolved).is_file() and Path(resolved).suffix.lower() == ".py":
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
        if Path(query).expanduser().exists():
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
    if store is None or not query:
        return []

    return [
        ParameterSuggestion(
            parameter="aplicacion",
            value=match.path,
            label=Path(match.path).name or match.path,
            description=match.path,
            score=match.score,
        )
        for match in store.match_referenced_paths(query, limit=6, min_score=0.45)
    ]


def _resolve_application(application: str, context) -> str:
    path = Path(application).expanduser()
    if path.exists():
        return str(path)

    store = getattr(context, "favorite_paths", None)
    if store is not None:
        match = store.best_referenced_path(application, min_score=0.72)
        if match is not None:
            return match.path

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
