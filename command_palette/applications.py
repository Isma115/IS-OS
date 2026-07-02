from __future__ import annotations

from dataclasses import dataclass
import difflib
from pathlib import Path
import platform
import re
import unicodedata


@dataclass(frozen=True)
class ApplicationCandidate:
    name: str
    path: str
    aliases: tuple[str, ...]


@dataclass(frozen=True)
class ApplicationMatch:
    application: ApplicationCandidate
    score: float
    matched_alias: str


class ApplicationIndex:
    def __init__(self) -> None:
        self._loaded = False
        self._applications: list[ApplicationCandidate] = []

    def list(self) -> list[ApplicationCandidate]:
        self._ensure_loaded()
        return list(self._applications)

    def match(self, query: str, limit: int = 6, min_score: float = 0.28) -> list[ApplicationMatch]:
        self._ensure_loaded()
        normalized_query = _normalize(query)
        if not normalized_query:
            return [
                ApplicationMatch(app, 0.6, app.name)
                for app in sorted(self._applications, key=lambda item: item.name.lower())[:limit]
            ]

        matches: list[ApplicationMatch] = []
        for app in self._applications:
            best_score = 0.0
            best_alias = app.name
            labels = list(app.aliases) + [app.name, app.path]
            for label in labels:
                score = _score(normalized_query, _normalize(label))
                if score > best_score:
                    best_score = score
                    best_alias = label
            if best_score >= min_score:
                matches.append(ApplicationMatch(app, best_score, best_alias))

        return sorted(matches, key=lambda item: item.score, reverse=True)[:limit]

    def best_match(self, query: str, min_score: float = 0.72) -> ApplicationMatch | None:
        matches = self.match(query, limit=1, min_score=min_score)
        return matches[0] if matches else None

    def _ensure_loaded(self) -> None:
        if self._loaded:
            return
        self._applications = _scan_applications()
        self._loaded = True


class RunningApplicationIndex:
    def list(self) -> list[ApplicationCandidate]:
        return _scan_running_applications()

    def match(self, query: str, limit: int = 6, min_score: float = 0.28) -> list[ApplicationMatch]:
        applications = self.list()
        normalized_query = _normalize(query)
        if not normalized_query:
            return [
                ApplicationMatch(app, 0.6, app.name)
                for app in sorted(applications, key=lambda item: item.name.lower())[:limit]
            ]

        matches: list[ApplicationMatch] = []
        for app in applications:
            best_score = 0.0
            best_alias = app.name
            labels = list(app.aliases) + [app.name, app.path]
            for label in labels:
                score = _score(normalized_query, _normalize(label))
                if score > best_score:
                    best_score = score
                    best_alias = label
            if best_score >= min_score:
                matches.append(ApplicationMatch(app, best_score, best_alias))

        return sorted(matches, key=lambda item: item.score, reverse=True)[:limit]

    def best_match(self, query: str, min_score: float = 0.72) -> ApplicationMatch | None:
        matches = self.match(query, limit=1, min_score=min_score)
        return matches[0] if matches else None


def _scan_applications() -> list[ApplicationCandidate]:
    if platform.system() != "Darwin":
        return []

    roots = [
        Path("/Applications"),
        Path("/System/Applications"),
        Path("/System/Applications/Utilities"),
        Path.home() / "Applications",
    ]
    applications: dict[str, ApplicationCandidate] = {}
    for root in roots:
        if not root.exists():
            continue
        for path in _iter_apps(root):
            real_path = str(path)
            if real_path in applications:
                continue
            name = path.stem
            applications[real_path] = ApplicationCandidate(
                name=name,
                path=real_path,
                aliases=tuple(_aliases_for_name(name)),
            )
    return list(applications.values())


def _scan_running_applications() -> list[ApplicationCandidate]:
    if platform.system() != "Darwin":
        return []

    try:
        from AppKit import NSApplicationActivationPolicyRegular, NSWorkspace
    except Exception:
        return []

    applications: dict[str, ApplicationCandidate] = {}
    workspace = NSWorkspace.sharedWorkspace()
    for app in workspace.runningApplications():
        try:
            if app.activationPolicy() != NSApplicationActivationPolicyRegular:
                continue
            name = str(app.localizedName() or "").strip()
            url = app.bundleURL()
            path = str(url.path()) if url is not None else ""
        except Exception:
            continue

        if not name:
            continue
        key = path or name
        if key in applications:
            continue
        applications[key] = ApplicationCandidate(
            name=name,
            path=path or name,
            aliases=tuple(_aliases_for_name(name)),
        )
    return list(applications.values())


def _iter_apps(root: Path):
    try:
        for child in root.iterdir():
            if not child.is_dir():
                continue
            if child.suffix == ".app":
                yield child
                continue
            yield from _iter_apps(child)
    except OSError:
        return


def _aliases_for_name(name: str) -> list[str]:
    aliases = [name]
    compact = re.sub(r"[\s._-]+", "", name)
    if compact and compact != name:
        aliases.append(compact)
    spaced = re.sub(r"([a-z])([A-Z])", r"\1 \2", name)
    if spaced != name:
        aliases.append(spaced)
    return aliases


def _score(query: str, candidate: str) -> float:
    if not candidate:
        return 0.0
    if query == candidate:
        return 1.0
    if candidate.startswith(query):
        return 0.94
    if query in candidate:
        return 0.82
    if query.startswith(candidate):
        return 0.76
    return difflib.SequenceMatcher(None, query, candidate).ratio()


def _normalize(value: str) -> str:
    without_accents = "".join(
        char
        for char in unicodedata.normalize("NFKD", value.lower())
        if not unicodedata.combining(char)
    )
    return re.sub(r"[\s._-]+", " ", without_accents).strip()
