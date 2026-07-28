"""Persistent per-tool settings for the Python scripts bundled with IS-OS."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any


_configured_root = os.environ.get("IS_OS_DATA_ROOT", "").strip()
APP_ROOT = (
    Path(_configured_root).expanduser().resolve()
    if _configured_root
    else Path(__file__).resolve().parents[2]
)
CONFIG_PATH = APP_ROOT / "data" / "python_scripts.json"
VIEWS_KEY = "views"


def _load() -> dict[str, Any]:
    if not CONFIG_PATH.is_file():
        return {VIEWS_KEY: {}}
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {VIEWS_KEY: {}}
    if not isinstance(data, dict):
        return {VIEWS_KEY: {}}
    data.setdefault(VIEWS_KEY, {})
    return data


def _save(config: dict[str, Any]) -> None:
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    temporary = CONFIG_PATH.with_name(f"{CONFIG_PATH.name}.{os.getpid()}.tmp")
    temporary.write_text(json.dumps(config, indent=2, ensure_ascii=False), encoding="utf-8")
    try:
        temporary.chmod(0o600)
    except OSError:
        pass
    temporary.replace(CONFIG_PATH)
    try:
        CONFIG_PATH.chmod(0o600)
    except OSError:
        pass


def get_view_config(view_key: str) -> dict[str, Any]:
    views = _load().get(VIEWS_KEY, {})
    if not isinstance(views, dict):
        return {}
    value = views.get(view_key, {})
    return value.copy() if isinstance(value, dict) else {}


def set_view_config(view_key: str, value: dict[str, Any]) -> None:
    config = _load()
    views = config.setdefault(VIEWS_KEY, {})
    if not isinstance(views, dict):
        views = {}
        config[VIEWS_KEY] = views
    views[view_key] = value
    _save(config)
