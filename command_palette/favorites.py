from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import difflib
import json
from pathlib import Path
import re
import unicodedata
from uuid import uuid4


@dataclass(frozen=True)
class FavoritePath:
    id: str
    path: str
    aliases: tuple[str, ...]
    kind: str
    created_at: str

    @property
    def name(self) -> str:
        return self.aliases[0] if self.aliases else Path(self.path).name


@dataclass(frozen=True)
class FavoritePathMatch:
    favorite: FavoritePath
    score: float
    matched_alias: str


class FavoritePathStore:
    def __init__(self, storage_path: Path) -> None:
        self.storage_path = storage_path
        self._items: list[FavoritePath] = []
        self.reload()

    def reload(self) -> None:
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.storage_path.exists():
            self._items = []
            return

        try:
            raw = json.loads(self.storage_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            self._items = []
            return

        items: list[FavoritePath] = []
        for item in raw.get("favorite_paths", []):
            if not isinstance(item, dict):
                continue
            path = str(item.get("path") or "").strip()
            aliases = _normalize_aliases(item.get("aliases") or [])
            kind = str(item.get("kind") or "path").strip().lower()
            if not path or not aliases:
                continue
            if kind not in {"path", "file", "directory"}:
                kind = "path"
            items.append(
                FavoritePath(
                    id=str(item.get("id") or uuid4()),
                    path=path,
                    aliases=tuple(aliases),
                    kind=kind,
                    created_at=str(item.get("created_at") or _now_iso()),
                )
            )
        self._items = items

    def list(self) -> list[FavoritePath]:
        return list(self._items)

    def add(self, path: str | Path, aliases: list[str] | tuple[str, ...] | str, kind: str | None = None) -> FavoritePath:
        route = str(Path(path).expanduser().resolve())
        clean_aliases = _normalize_aliases(aliases)
        if not clean_aliases:
            clean_aliases = [Path(route).name or route]

        route_kind = _detect_kind(route, kind)
        favorite = FavoritePath(
            id=str(uuid4()),
            path=route,
            aliases=tuple(clean_aliases),
            kind=route_kind,
            created_at=_now_iso(),
        )
        self._items = [item for item in self._items if item.path != route]
        self._items.append(favorite)
        self._save()
        return favorite

    def delete(self, key: str) -> bool:
        normalized = _normalize_text(key)
        before = len(self._items)
        self._items = [
            item
            for item in self._items
            if item.id != key
            and item.path != key
            and normalized not in {_normalize_text(alias) for alias in item.aliases}
        ]
        changed = len(self._items) != before
        if changed:
            self._save()
        return changed

    def match(self, query: str, kind: str | None = None, limit: int = 5, min_score: float = 0.35) -> list[FavoritePathMatch]:
        normalized_query = _normalize_text(query)
        if not normalized_query:
            candidates = [item for item in self._items if _kind_matches(item.kind, kind)]
            return [FavoritePathMatch(item, 0.6, item.name) for item in candidates[:limit]]

        matches: list[FavoritePathMatch] = []
        for item in self._items:
            if not _kind_matches(item.kind, kind):
                continue
            best_score = 0.0
            best_alias = item.name
            labels = list(item.aliases) + [Path(item.path).name, item.path]
            for label in labels:
                score = _score_text(normalized_query, _normalize_text(label))
                if score > best_score:
                    best_score = score
                    best_alias = label
            if best_score >= min_score:
                matches.append(FavoritePathMatch(item, best_score, best_alias))

        return sorted(matches, key=lambda item: item.score, reverse=True)[:limit]

    def best_match(self, query: str, kind: str | None = None, min_score: float = 0.72) -> FavoritePathMatch | None:
        matches = self.match(query, kind=kind, limit=1, min_score=min_score)
        return matches[0] if matches else None

    def _save(self) -> None:
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "favorite_paths": [
                {
                    "id": item.id,
                    "path": item.path,
                    "aliases": list(item.aliases),
                    "kind": item.kind,
                    "created_at": item.created_at,
                }
                for item in self._items
            ]
        }
        self.storage_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def parse_aliases(value: str) -> list[str]:
    return _normalize_aliases(re.split(r"[,;]", value))


def _detect_kind(path: str, kind: str | None) -> str:
    if kind in {"path", "file", "directory"}:
        return kind
    route = Path(path)
    if route.is_file():
        return "file"
    if route.is_dir():
        return "directory"
    return "path"


def _kind_matches(item_kind: str, requested_kind: str | None) -> bool:
    if not requested_kind or requested_kind == "path":
        return True
    return item_kind in {requested_kind, "path"}


def _normalize_aliases(raw: list[str] | tuple[str, ...] | str) -> list[str]:
    values = re.split(r"[,;]", raw) if isinstance(raw, str) else list(raw)
    aliases: list[str] = []
    seen: set[str] = set()
    for value in values:
        alias = str(value).strip()
        normalized = _normalize_text(alias)
        if not alias or normalized in seen:
            continue
        aliases.append(alias)
        seen.add(normalized)
    return aliases


def _score_text(query: str, candidate: str) -> float:
    if not candidate:
        return 0.0
    if query == candidate:
        return 1.0
    if candidate.startswith(query):
        return 0.92
    if query in candidate:
        return 0.78
    if query.startswith(candidate):
        return 0.74
    return difflib.SequenceMatcher(None, query, candidate).ratio()


def _normalize_text(value: str) -> str:
    without_accents = "".join(
        char
        for char in unicodedata.normalize("NFKD", value.lower())
        if not unicodedata.combining(char)
    )
    return re.sub(r"\s+", " ", without_accents).strip()


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()
