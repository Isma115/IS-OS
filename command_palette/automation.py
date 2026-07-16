from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable


ACTION_LABELS = {
    "wait": "Esperar",
    "mouse_move": "Mover ratón",
    "mouse_click": "Clic de ratón",
    "mouse_scroll": "Desplazar rueda",
    "image_click": "Click en imagen",
    "key": "Pulsar tecla/atajo",
    "text": "Escribir texto",
    "command": "Comando IS-OS",
}

_NAME_RE = re.compile(r"^[a-z0-9][a-z0-9_-]*$", re.IGNORECASE)


class AutomationError(ValueError):
    """An automation is malformed or cannot be executed."""


@dataclass(frozen=True)
class Automation:
    name: str
    description: str
    initial_delay: float
    steps: tuple[dict[str, Any], ...]


class AutomationStore:
    def __init__(self, path: Path) -> None:
        self.path = path

    def list(self) -> list[Automation]:
        data = self._read()
        return [_coerce_automation(item) for item in data["automations"]]

    def get(self, name: str) -> Automation | None:
        normalized = normalize_automation_name(name)
        for automation in self.list():
            if automation.name.casefold() == normalized.casefold():
                return automation
        return None

    def save(self, automation: Automation) -> Automation:
        normalized = _coerce_automation(_automation_to_dict(automation))
        data = self._read()
        previous = [item for item in data["automations"] if str(item.get("name", "")).casefold() != normalized.name.casefold()]
        previous.append(_automation_to_dict(normalized))
        data["automations"] = sorted(previous, key=lambda item: str(item["name"]).casefold())
        self._write(data)
        return normalized

    def delete(self, name: str) -> bool:
        normalized = normalize_automation_name(name)
        data = self._read()
        remaining = [item for item in data["automations"] if str(item.get("name", "")).casefold() != normalized.casefold()]
        if len(remaining) == len(data["automations"]):
            return False
        data["automations"] = remaining
        self._write(data)
        return True

    def _read(self) -> dict[str, Any]:
        if not self.path.exists():
            return {"version": 1, "automations": []}
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise AutomationError(f"{self.path.name} no contiene JSON válido: {exc}") from exc
        if not isinstance(data, dict) or not isinstance(data.get("automations"), list):
            raise AutomationError(f"{self.path.name} debe contener una lista 'automations'.")
        return data

    def _write(self, data: dict[str, Any]) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temp_path = self.path.with_suffix(".tmp")
        temp_path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        temp_path.replace(self.path)


class AutomationService:
    """Runs one automation at a time, yielding to Tk between every action."""

    def __init__(
        self,
        root,
        store: AutomationStore,
        execute_command: Callable[[str, dict[str, str]], Any],
        report: Callable[[str], None] | None = None,
        visible_window: Callable[[], Any] | None = None,
    ) -> None:
        self.root = root
        self.store = store
        self.execute_command = execute_command
        self.report = report or (lambda _message: None)
        self.visible_window = visible_window
        self._after_id: str | None = None
        self._running: Automation | None = None
        self._step_index = 0
        self._results: list[str] = []
        self._window_hidden_for_image_match = False

    @property
    def running_name(self) -> str | None:
        return self._running.name if self._running is not None else None

    def run_by_name(self, name: str) -> str:
        automation = self.store.get(name)
        if automation is None:
            available = ", ".join(item.name for item in self.store.list()) or "ninguno"
            raise AutomationError(f"No existe el automatismo '{name}'. Disponibles: {available}")
        return self.run(automation)

    def run(self, automation: Automation) -> str:
        if self._running is not None:
            raise AutomationError(f"Ya se está ejecutando '{self._running.name}'. Pulsa Cancelar antes de iniciar otro.")
        self._running = automation
        self._step_index = 0
        self._results = []
        delay_ms = max(0, round(automation.initial_delay * 1000))
        self.report(f"Automatismo '{automation.name}' iniciado. Pausa de seguridad: {automation.initial_delay:g} s.")
        self._schedule(delay_ms)
        return f"Automatismo iniciado: {automation.name} ({len(automation.steps)} acciones)."

    def cancel(self) -> str:
        if self._running is None:
            return "No hay ningún automatismo en ejecución."
        name = self._running.name
        if self._after_id is not None:
            self.root.after_cancel(self._after_id)
        self._after_id = None
        self._running = None
        self._restore_window_after_image_match()
        self.report(f"Automatismo cancelado: {name}.")
        return f"Automatismo cancelado: {name}."

    def _schedule(self, milliseconds: int) -> None:
        self._after_id = self.root.after(milliseconds, self._run_next)

    def _run_next(self) -> None:
        self._after_id = None
        automation = self._running
        if automation is None:
            return
        if self._step_index >= len(automation.steps):
            self._finish()
            return
        step_number = self._step_index + 1
        step = automation.steps[self._step_index]
        self._step_index += 1
        try:
            delay = self._execute_step(step)
        except Exception as exc:
            name = automation.name
            self._running = None
            self._restore_window_after_image_match()
            self.report(f"Automatismo '{name}' detenido en la acción {step_number}: {exc}")
            return
        self._schedule(delay)

    def _finish(self) -> None:
        automation = self._running
        if automation is None:
            return
        self._running = None
        self._restore_window_after_image_match()
        suffix = f" Resultados: {' | '.join(self._results[-3:])}" if self._results else ""
        self.report(f"Automatismo completado: {automation.name}.{suffix}")

    def _execute_step(self, step: dict[str, Any]) -> int:
        action_type = step["type"]
        if action_type == "wait":
            return max(0, round(float(step["seconds"]) * 1000))
        if action_type == "command":
            result = self.execute_command(step["command_id"], dict(step.get("parameters", {})))
            if result is not None:
                self._results.append(str(result))
            return 1

        mouse, keyboard = _input_controllers()
        if action_type == "mouse_move":
            mouse.position = (int(step["x"]), int(step["y"]))
            return max(1, round(float(step.get("duration", 0)) * 1000))
        if action_type == "mouse_click":
            mouse.position = (int(step["x"]), int(step["y"]))
            mouse.click(_mouse_button(step.get("button", "left")), int(step.get("clicks", 1)))
            return max(1, round(float(step.get("interval", 0)) * 1000))
        if action_type == "mouse_scroll":
            mouse.scroll(int(step.get("dx", 0)), int(step.get("dy", 0)))
            return 1
        if action_type == "key":
            keys = [_keyboard_key(value) for value in step["keys"]]
            for key in keys:
                keyboard.press(key)
            for key in reversed(keys):
                keyboard.release(key)
            return 1
        if action_type == "text":
            interval = max(0.0, float(step.get("interval", 0)))
            for char in str(step["text"]):
                keyboard.type(char)
                if interval:
                    time.sleep(interval)
            return 1
        if action_type == "image_click":
            from .image_matching import ImageMatchError, click_image_on_screen
            from .knowledge_base import KnowledgeImageStore

            image = KnowledgeImageStore(self.store.path.parent / "knowledge_base").find_image(step["image_id"])
            if image is None:
                raise AutomationError(f"No existe la imagen de conocimiento '{step['image_id']}'.")
            self._hide_window_for_image_match()
            if self._window_hidden_for_image_match:
                self.root.update_idletasks()
                try:
                    self.root.update()
                except Exception:
                    pass
                time.sleep(0.25)
            try:
                match = click_image_on_screen(
                    self.store.path.parent / "knowledge_base" / image["filename"],
                    confidence=float(step["confidence"]),
                    mouse=mouse,
                    logical_screen_size=(self.root.winfo_screenwidth(), self.root.winfo_screenheight()),
                    button=_mouse_button(step.get("button", "left")),
                    clicks=int(step.get("clicks", 1)),
                )
            except ImageMatchError as exc:
                raise AutomationError(str(exc)) from exc
            self._results.append(
                f"Imagen '{image['name']}' encontrada ({match.score:.0%}) "
                f"en ({match.center_x}, {match.center_y})"
            )
            return 1
        raise AutomationError(f"Tipo de acción no soportado: {action_type}")

    def _hide_window_for_image_match(self) -> None:
        if self._window_hidden_for_image_match or self.visible_window is None:
            return
        window = self.visible_window()
        if window is None:
            return
        try:
            window.withdraw()
            self._window_hidden_for_image_match = True
        except Exception:
            # A visual match can still work when the command palette is unavailable.
            pass

    def _restore_window_after_image_match(self) -> None:
        if not self._window_hidden_for_image_match or self.visible_window is None:
            return
        self._window_hidden_for_image_match = False
        window = self.visible_window()
        if window is None:
            return
        try:
            window.deiconify()
            window.lift()
            window.focus_force()
        except Exception:
            pass


def normalize_automation_name(value: str) -> str:
    name = value.strip()
    if not _NAME_RE.fullmatch(name):
        raise AutomationError("El nombre solo puede incluir letras, números, guion y guion bajo.")
    return name


def automation_from_values(name: str, description: str, initial_delay: str | float, steps: list[dict[str, Any]]) -> Automation:
    try:
        delay = float(initial_delay)
    except (TypeError, ValueError) as exc:
        raise AutomationError("La pausa de seguridad debe ser un número.") from exc
    return _coerce_automation({"name": name, "description": description, "initial_delay": delay, "steps": steps})


def step_summary(step: dict[str, Any]) -> str:
    action_type = step.get("type", "")
    if action_type == "wait":
        return f"{step['seconds']} s"
    if action_type == "mouse_move":
        return f"x={step['x']}, y={step['y']}"
    if action_type == "mouse_click":
        return f"x={step['x']}, y={step['y']}, {step.get('button', 'left')}"
    if action_type == "mouse_scroll":
        return f"horizontal={step.get('dx', 0)}, vertical={step.get('dy', 0)}"
    if action_type == "image_click":
        return f"{step['image_id']} ({step['confidence']:.0%})"
    if action_type == "key":
        return " + ".join(step["keys"])
    if action_type == "text":
        value = str(step["text"])
        return value if len(value) <= 48 else value[:45] + "..."
    if action_type == "command":
        return step["command_id"]
    return ""


def _coerce_automation(value: Any) -> Automation:
    if not isinstance(value, dict):
        raise AutomationError("Cada automatismo debe ser un objeto.")
    name = normalize_automation_name(str(value.get("name", "")))
    description = str(value.get("description", "")).strip()
    try:
        initial_delay = float(value.get("initial_delay", 2))
    except (TypeError, ValueError) as exc:
        raise AutomationError(f"{name}: pausa de seguridad inválida.") from exc
    if initial_delay < 0 or initial_delay > 60:
        raise AutomationError(f"{name}: la pausa de seguridad debe estar entre 0 y 60 segundos.")
    raw_steps = value.get("steps")
    if not isinstance(raw_steps, list):
        raise AutomationError(f"{name}: steps debe ser una lista.")
    if not raw_steps:
        raise AutomationError(f"{name}: añade al menos una acción.")
    return Automation(name, description, initial_delay, tuple(_coerce_step(item) for item in raw_steps))


def _coerce_step(value: Any) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise AutomationError("Cada acción debe ser un objeto.")
    action_type = str(value.get("type", "")).strip()
    if action_type not in ACTION_LABELS:
        raise AutomationError(f"Tipo de acción desconocido: {action_type or '(vacío)'}")
    if action_type == "wait":
        return {"type": action_type, "seconds": _number(value, "seconds", minimum=0, maximum=3600)}
    if action_type == "mouse_move":
        return {"type": action_type, "x": _integer(value, "x"), "y": _integer(value, "y"), "duration": _number(value, "duration", minimum=0, maximum=30, default=0)}
    if action_type == "mouse_click":
        button = str(value.get("button", "left")).lower()
        if button not in {"left", "right", "middle"}:
            raise AutomationError("El botón debe ser left, right o middle.")
        return {"type": action_type, "x": _integer(value, "x"), "y": _integer(value, "y"), "button": button, "clicks": _integer(value, "clicks", minimum=1, maximum=10, default=1), "interval": _number(value, "interval", minimum=0, maximum=10, default=0)}
    if action_type == "mouse_scroll":
        return {"type": action_type, "dx": _integer(value, "dx", default=0), "dy": _integer(value, "dy", default=0)}
    if action_type == "image_click":
        image_id = str(value.get("image_id", "")).strip()
        if not image_id:
            raise AutomationError("La acción Click en imagen necesita una imagen de la base de conocimiento.")
        button = str(value.get("button", "left")).lower()
        if button not in {"left", "right", "middle"}:
            raise AutomationError("El botón debe ser left, right o middle.")
        return {
            "type": action_type,
            "image_id": image_id,
            "confidence": _number(value, "confidence", minimum=0.1, maximum=1.0, default=0.5),
            "button": button,
            "clicks": _integer(value, "clicks", minimum=1, maximum=10, default=1),
        }
    if action_type == "key":
        raw_keys = value.get("keys", [])
        if isinstance(raw_keys, str):
            raw_keys = [part.strip() for part in raw_keys.split(",") if part.strip()]
        if not isinstance(raw_keys, list) or not raw_keys:
            raise AutomationError("La acción de tecla necesita una o más teclas.")
        return {"type": action_type, "keys": [str(item).strip() for item in raw_keys if str(item).strip()]}
    if action_type == "text":
        text = str(value.get("text", ""))
        if not text:
            raise AutomationError("La acción de texto no puede estar vacía.")
        return {"type": action_type, "text": text, "interval": _number(value, "interval", minimum=0, maximum=2, default=0)}
    command_id = str(value.get("command_id", "")).strip()
    if not command_id:
        raise AutomationError("La acción de comando necesita un comando IS-OS.")
    parameters = value.get("parameters", {})
    if not isinstance(parameters, dict):
        raise AutomationError("Los parámetros del comando deben ser un objeto.")
    return {"type": action_type, "command_id": command_id, "parameters": {str(key): str(item) for key, item in parameters.items()}}


def _number(value: dict[str, Any], key: str, *, minimum: float, maximum: float, default: float | None = None) -> float:
    raw = value.get(key, default)
    try:
        number = float(raw)
    except (TypeError, ValueError) as exc:
        raise AutomationError(f"'{key}' debe ser un número.") from exc
    if not minimum <= number <= maximum:
        raise AutomationError(f"'{key}' debe estar entre {minimum:g} y {maximum:g}.")
    return number


def _integer(value: dict[str, Any], key: str, *, minimum: int | None = None, maximum: int | None = None, default: int | None = None) -> int:
    raw = value.get(key, default)
    try:
        number = int(raw)
    except (TypeError, ValueError) as exc:
        raise AutomationError(f"'{key}' debe ser un entero.") from exc
    if minimum is not None and number < minimum or maximum is not None and number > maximum:
        raise AutomationError(f"'{key}' tiene un valor fuera de rango.")
    return number


def _automation_to_dict(automation: Automation) -> dict[str, Any]:
    return {"name": automation.name, "description": automation.description, "initial_delay": automation.initial_delay, "steps": list(automation.steps)}


def _input_controllers():
    try:
        from pynput import keyboard, mouse
    except Exception as exc:
        raise AutomationError("No se pudo iniciar pynput. Concede el permiso de Accesibilidad a IS-OS.") from exc
    return mouse.Controller(), keyboard.Controller()


def _mouse_button(name: str):
    from pynput.mouse import Button

    return getattr(Button, name)


def _keyboard_key(value: str):
    from pynput.keyboard import Key

    normalized = value.strip().lower()
    aliases = {"cmd": "cmd", "command": "cmd", "control": "ctrl", "option": "alt", "escape": "esc", "return": "enter", "spacebar": "space"}
    normalized = aliases.get(normalized, normalized)
    return getattr(Key, normalized, value)
