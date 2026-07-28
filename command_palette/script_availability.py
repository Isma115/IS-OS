"""Persistent profiles that control which bundled Python scripts are exposed."""

from __future__ import annotations

from dataclasses import dataclass
import json
import os
from pathlib import Path, PurePosixPath
from typing import Any, Mapping


CONFIG_VERSION = 1


class ScriptAvailabilityError(ValueError):
    """A script-availability configuration is invalid or cannot be saved."""


@dataclass(frozen=True)
class ScriptProfile:
    name: str
    scripts: dict[str, bool]
    description: str = ""

    @property
    def enabled_scripts(self) -> tuple[str, ...]:
        return tuple(sorted(path for path, enabled in self.scripts.items() if enabled))


class ScriptAvailabilityStore:
    """Reads and writes named script-availability profiles.

    The store deliberately knows nothing about the scripts directory.  This
    keeps startup cheap: loading the active profile only reads JSON and does
    not recurse through the scripts tree.  The complete tree is enumerated by
    the configuration window when the user asks to manage scripts.
    """

    def __init__(self, path: Path) -> None:
        self.path = path

    def list_profiles(self) -> list[ScriptProfile]:
        return [self._profile_from_item(item) for item in self._read()["profiles"]]

    def get(self, name: str) -> ScriptProfile | None:
        key = name.strip().casefold()
        if not key:
            return None
        return next((profile for profile in self.list_profiles() if profile.name.casefold() == key), None)

    def active_profile(self) -> ScriptProfile | None:
        data = self._read()
        active_name = str(data.get("active_profile", "")).strip()
        profiles = [self._profile_from_item(item) for item in data["profiles"]]
        if active_name:
            active = next(
                (profile for profile in profiles if profile.name.casefold() == active_name.casefold()),
                None,
            )
            if active is not None:
                return active
        return profiles[0] if profiles else None

    def active_profile_name(self) -> str | None:
        profile = self.active_profile()
        return profile.name if profile is not None else None

    def enabled_scripts(self) -> tuple[str, ...]:
        profile = self.active_profile()
        return profile.enabled_scripts if profile is not None else ()

    def save_profile(
        self,
        name: str,
        scripts: Mapping[str, bool],
        *,
        description: str = "",
        activate: bool = False,
    ) -> ScriptProfile:
        normalized_name = _normalize_profile_name(name)
        normalized_scripts = {
            _normalize_script_key(path): bool(enabled)
            for path, enabled in scripts.items()
        }
        data = self._read()
        profiles = list(data["profiles"])
        existing_index = next(
            (
                index
                for index, item in enumerate(profiles)
                if str(item.get("name", "")).strip().casefold() == normalized_name.casefold()
            ),
            None,
        )
        payload = {
            "name": normalized_name,
            "description": str(description or "").strip(),
            "scripts": dict(sorted(normalized_scripts.items())),
        }
        if existing_index is None:
            profiles.append(payload)
        else:
            profiles[existing_index] = payload

        previous_active = str(data.get("active_profile", "")).strip()
        if activate or not previous_active:
            active_profile = normalized_name
        else:
            active_profile = previous_active
        data["profiles"] = sorted(profiles, key=lambda item: str(item.get("name", "")).casefold())
        data["active_profile"] = active_profile
        self._write(data)
        return ScriptProfile(
            name=normalized_name,
            description=payload["description"],
            scripts=dict(normalized_scripts),
        )

    def set_active(self, name: str) -> ScriptProfile:
        normalized_name = _normalize_profile_name(name)
        data = self._read()
        profiles = [self._profile_from_item(item) for item in data["profiles"]]
        profile = next(
            (item for item in profiles if item.name.casefold() == normalized_name.casefold()),
            None,
        )
        if profile is None:
            raise ScriptAvailabilityError(f"No existe la configuración de scripts '{name}'.")
        data["active_profile"] = profile.name
        self._write(data)
        return profile

    def delete(self, name: str) -> bool:
        normalized_name = _normalize_profile_name(name)
        data = self._read()
        profiles = [self._profile_from_item(item) for item in data["profiles"]]
        remaining = [item for item in profiles if item.name.casefold() != normalized_name.casefold()]
        if len(remaining) == len(profiles):
            return False

        active_name = str(data.get("active_profile", "")).strip()
        if active_name.casefold() == normalized_name.casefold():
            active_name = remaining[0].name if remaining else ""
        data["profiles"] = [
            {
                "name": item.name,
                "description": item.description,
                "scripts": dict(sorted(item.scripts.items())),
            }
            for item in remaining
        ]
        data["active_profile"] = active_name
        self._write(data)
        return True

    def _read(self) -> dict[str, Any]:
        if not self.path.exists():
            return {"version": CONFIG_VERSION, "active_profile": "", "profiles": []}
        try:
            raw = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise ScriptAvailabilityError(
                f"{self.path.name} no contiene una configuración válida: {exc}"
            ) from exc
        if not isinstance(raw, dict) or not isinstance(raw.get("profiles"), list):
            raise ScriptAvailabilityError(
                f"{self.path.name} debe contener una lista 'profiles'."
            )
        # Validate every profile while it is read, so a broken entry never
        # reaches command discovery or the editor as an ambiguous value.
        profiles = [self._profile_from_item(item) for item in raw["profiles"]]
        names: set[str] = set()
        for profile in profiles:
            key = profile.name.casefold()
            if key in names:
                raise ScriptAvailabilityError(
                    f"Hay configuraciones de scripts repetidas: '{profile.name}'."
                )
            names.add(key)
        return {
            "version": CONFIG_VERSION,
            "active_profile": str(raw.get("active_profile", "") or "").strip(),
            "profiles": [
                {
                    "name": profile.name,
                    "description": profile.description,
                    "scripts": dict(sorted(profile.scripts.items())),
                }
                for profile in profiles
            ],
        }

    def _profile_from_item(self, item: Any) -> ScriptProfile:
        if not isinstance(item, dict):
            raise ScriptAvailabilityError("Cada configuración de scripts debe ser un objeto.")
        name = _normalize_profile_name(str(item.get("name", "")))
        raw_scripts = item.get("scripts", {})
        scripts: dict[str, bool] = {}
        if isinstance(raw_scripts, dict):
            entries = raw_scripts.items()
        elif isinstance(raw_scripts, list):
            # Accept a simple list of enabled paths for hand-written/older
            # files; the editor always writes the explicit boolean mapping.
            entries = ((value, True) for value in raw_scripts)
        else:
            raise ScriptAvailabilityError(
                f"La configuración '{name}' tiene un campo scripts inválido."
            )
        for raw_path, enabled in entries:
            if not isinstance(raw_path, str):
                raise ScriptAvailabilityError(
                    f"La configuración '{name}' contiene una ruta de script inválida."
                )
            scripts[_normalize_script_key(raw_path)] = bool(enabled)
        description = str(item.get("description", "") or "").strip()
        return ScriptProfile(name=name, scripts=scripts, description=description)

    def _write(self, data: dict[str, Any]) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_name(f"{self.path.name}.{os.getpid()}.tmp")
        try:
            temporary.write_text(
                json.dumps(data, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            try:
                temporary.chmod(0o600)
            except OSError:
                pass
            temporary.replace(self.path)
            try:
                self.path.chmod(0o600)
            except OSError:
                pass
        except OSError as exc:
            raise ScriptAvailabilityError(
                f"No se pudo guardar {self.path.name}: {exc}"
            ) from exc


def _normalize_profile_name(value: str) -> str:
    normalized = value.strip()
    if not normalized:
        raise ScriptAvailabilityError("La configuración debe tener un nombre.")
    if len(normalized) > 100:
        raise ScriptAvailabilityError("El nombre de la configuración no puede superar 100 caracteres.")
    return normalized


def _normalize_script_key(value: str) -> str:
    raw = value.strip().replace("\\", "/")
    if not raw:
        raise ScriptAvailabilityError("Una ruta de script no puede estar vacía.")
    path = PurePosixPath(raw)
    if path.is_absolute() or ".." in path.parts or "." in path.parts:
        raise ScriptAvailabilityError(f"Ruta de script no válida: {value!r}.")
    if len(path.parts) < 2 or path.suffix.casefold() != ".py":
        raise ScriptAvailabilityError(f"Ruta de script no válida: {value!r}.")
    if path.name in {"__init__.py", "handler.py"} and len(path.parts) == 1:
        raise ScriptAvailabilityError(f"Ruta de script no válida: {value!r}.")
    return path.as_posix()
