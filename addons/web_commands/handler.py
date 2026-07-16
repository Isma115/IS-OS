from __future__ import annotations

from command_palette.platform_actions import (
    open_url,
    search_github,
    search_google,
    search_stackoverflow,
    search_youtube,
    translate_text,
)


def execute(command_id, parameters, raw_text, context):
    if command_id == "search_google":
        url = search_google(parameters["busqueda"])
        return f"Busqueda abierta: {url}"
    if command_id == "search_youtube":
        url = search_youtube(parameters["busqueda"])
        return f"Busqueda abierta: {url}"
    if command_id == "search_github":
        url = search_github(parameters["busqueda"])
        return f"Busqueda abierta: {url}"
    if command_id == "search_stackoverflow":
        url = search_stackoverflow(parameters["busqueda"])
        return f"Busqueda abierta: {url}"
    if command_id == "open_url":
        url = open_url(parameters["url"])
        return f"URL abierta: {url}"
    if command_id == "translate_text":
        url = translate_text(parameters["texto"])
        return f"Traduccion abierta: {url}"

    raise ValueError(f"Comando no soportado: {command_id}")
