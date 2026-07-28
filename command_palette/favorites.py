from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import difflib
import json
from pathlib import Path
import re
import time
import unicodedata
from uuid import uuid4

from .search_service import DirectoryEntry, get_search_service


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
    resolved_path: str | None = None

    @property
    def path(self) -> str:
        return self.resolved_path or self.favorite.path


class FavoritePathStore:
    MAX_DIRECTORY_SCAN_DEPTH = 4
    MAX_DIRECTORY_SCAN_ENTRIES = 2000
    DIRECTORY_SCAN_CACHE_TTL = 1.5

    def __init__(self, storage_path: Path) -> None:
        self.storage_path = storage_path
        self._items: list[FavoritePath] = []
        self._directory_scan_cache: dict[
            tuple[str, bool, int, int], tuple[float, tuple[DirectoryEntry, ...]]
        ] = {}
        self.reload()

    def reload(self) -> None:
        self._clear_directory_scan_cache()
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

    def ensure_standard_directories(self, home: Path | None = None) -> list[FavoritePath]:
        """Add the user's standard folders to favorites when they exist.

        The paths are resolved from the current user's home directory so the
        favorites file remains portable across machines and user accounts.
        Existing entries are left untouched, including any custom aliases.
        """
        home_path = (home or Path.home()).expanduser().resolve()
        existing_paths = {item.path for item in self._items}
        added: list[FavoritePath] = []

        for directory_name, aliases in _standard_directory_specs():
            directory = home_path / directory_name
            if not directory.is_dir():
                continue
            route = str(directory.resolve())
            if route in existing_paths:
                continue
            added.append(self.add(route, aliases, kind="directory"))
            existing_paths.add(route)

        return added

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
        self._clear_directory_scan_cache()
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
            self._clear_directory_scan_cache()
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

    def match_referenced_paths(
        self,
        query: str,
        kind: str | None = None,
        limit: int = 5,
        min_score: float = 0.35,
    ) -> list[FavoritePathMatch]:
        matches = self.match(query, kind=kind, limit=limit, min_score=min_score)
        matches.extend(self._match_children_in_favorite_directories(query, kind, limit, min_score))

        best_by_path: dict[str, FavoritePathMatch] = {}
        for match in matches:
            current = best_by_path.get(match.path)
            if current is None or match.score > current.score:
                best_by_path[match.path] = match

        return sorted(best_by_path.values(), key=lambda item: item.score, reverse=True)[:limit]

    def best_referenced_path(
        self,
        query: str,
        kind: str | None = None,
        min_score: float = 0.72,
    ) -> FavoritePathMatch | None:
        matches = self.match_referenced_paths(query, kind=kind, limit=1, min_score=min_score)
        return matches[0] if matches else None

    def _match_children_in_favorite_directories(
        self,
        query: str,
        kind: str | None,
        limit: int,
        min_score: float,
    ) -> list[FavoritePathMatch]:
        normalized_query = _normalize_text(query)
        if len(normalized_query) < 2:
            return []

        matches: list[FavoritePathMatch] = []
        include_hidden = normalized_query.startswith(".")
        for favorite in self._items:
            root = Path(favorite.path).expanduser()
            if not root.is_dir():
                continue

            cache_key = (
                str(root.resolve()),
                include_hidden,
                self.MAX_DIRECTORY_SCAN_DEPTH,
                self.MAX_DIRECTORY_SCAN_ENTRIES,
            )
            cached = self._directory_scan_cache.get(cache_key)
            now = time.monotonic()
            if cached is not None and cached[0] > now:
                directory_entries = cached[1]
            else:
                directory_entries = tuple(
                    get_search_service().scan_directory(
                        root,
                        max_depth=self.MAX_DIRECTORY_SCAN_DEPTH,
                        max_entries=self.MAX_DIRECTORY_SCAN_ENTRIES,
                        include_hidden=include_hidden,
                    )
                )
                self._directory_scan_cache[cache_key] = (
                    now + self.DIRECTORY_SCAN_CACHE_TTL,
                    directory_entries,
                )

            for child in directory_entries:
                if not _kind_matches(child.kind, kind):
                    continue

                relative_path = child.relative_path
                labels = [child.name, relative_path, child.path]
                for alias in favorite.aliases:
                    labels.append(f"{alias} {relative_path}")
                    labels.append(f"{alias}/{relative_path}")

                best_score = 0.0
                best_alias = relative_path
                for label in labels:
                    score = _score_text(normalized_query, _normalize_text(label))
                    if score > best_score:
                        best_score = score
                        best_alias = label

                if best_score >= min_score:
                    matches.append(
                        FavoritePathMatch(
                            favorite=favorite,
                            score=best_score,
                            matched_alias=best_alias,
                            resolved_path=child.path,
                        )
                    )

        return sorted(matches, key=lambda item: item.score, reverse=True)[:limit]

    def _clear_directory_scan_cache(self) -> None:
        self._directory_scan_cache.clear()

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


def _standard_directory_specs() -> list[tuple[str, list[str]]]:
    """Return common user folders and Spanish/English lookup aliases."""
    return [
        ("Downloads", ["Downloads", "Descargas"]),
        ("Documents", ["Documents", "Documentos"]),
        ("Desktop", ["Desktop", "Escritorio"]),
        ("Pictures", ["Pictures", "Imágenes", "Imagenes", "Fotos"]),
        ("Music", ["Music", "Música", "Musica"]),
        ("Movies", ["Movies", "Películas", "Peliculas", "Vídeos", "Videos"]),
        ("Public", ["Public", "Público", "Publico"]),
    ]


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
