from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable


Handler = Callable[[str, dict[str, str], str, "ExecutionContext"], Any]
Suggester = Callable[[str, dict[str, str], str, "ExecutionContext"], Any]


@dataclass(frozen=True)
class ParameterDefinition:
    name: str
    label: str
    required: bool = True
    kind: str = "text"

    @property
    def is_path_like(self) -> bool:
        return self.kind in {"path", "file", "directory"}


@dataclass(frozen=True)
class CommandDefinition:
    addon_id: str
    command_id: str
    title: str
    description: str
    examples: tuple[str, ...]
    parameters: tuple[ParameterDefinition, ...] = ()

    @property
    def full_id(self) -> str:
        return f"{self.addon_id}.{self.command_id}"


@dataclass(frozen=True)
class LoadedCommand:
    definition: CommandDefinition
    handler: Handler
    addon_dir: Path
    suggester: Suggester | None = None


@dataclass(frozen=True)
class CommandMatch:
    command: LoadedCommand
    score: float
    example: str
    parameters: dict[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class ExecutionContext:
    app_root: Path
    addon_dir: Path
    favorite_paths: Any = None
    application_index: Any = None
    running_application_index: Any = None


@dataclass(frozen=True)
class ParameterSuggestion:
    parameter: str
    value: str
    label: str
    description: str = ""
    score: float = 1.0
