from __future__ import annotations

import difflib

from command_palette.models import ParameterSuggestion


def execute(command_id, parameters, raw_text, context):
    service = getattr(context, "automation_service", None)
    if service is None:
        raise RuntimeError("El servicio de automatismos no está disponible.")

    if command_id == "open_automations":
        editor = getattr(context, "automation_editor", None)
        if not callable(editor):
            raise RuntimeError("El editor de automatismos no está disponible.")
        editor()
        return "Editor de automatismos abierto."

    if command_id == "run_automation":
        return service.run_by_name(parameters["automatismo"])

    if command_id == "cancel_automation":
        return service.cancel()

    raise ValueError(f"Comando no soportado: {command_id}")


def suggest(command_id, parameters, raw_text, context):
    if command_id != "run_automation":
        return []
    service = getattr(context, "automation_service", None)
    if service is None:
        return []
    query = parameters.get("automatismo", "").strip().casefold()
    suggestions = []
    for automation in service.store.list():
        name = automation.name.casefold()
        score = 0.9 if not query or name.startswith(query) else difflib.SequenceMatcher(None, query, name).ratio()
        if score < 0.4:
            continue
        suggestions.append(
            ParameterSuggestion(
                parameter="automatismo",
                value=automation.name,
                label=automation.name,
                description=automation.description,
                score=score,
            )
        )
    return sorted(suggestions, key=lambda item: item.score, reverse=True)
