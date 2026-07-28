from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import json
import math
from pathlib import Path


@dataclass(frozen=True)
class CommandHistoryEntry:
    command_id: str
    uses: int
    last_used: str
    last_query: str = ""


class CommandHistoryStore:
    MAX_RECENT_QUERIES = 50

    def __init__(self, storage_path: Path) -> None:
        self.storage_path = storage_path
        self._entries: dict[str, CommandHistoryEntry] = {}
        self._recent_queries: list[str] = []
        self.reload()

    def reload(self) -> None:
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.storage_path.exists():
            self._entries = {}
            self._recent_queries = []
            return

        try:
            raw = json.loads(self.storage_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            self._entries = {}
            self._recent_queries = []
            return

        entries: dict[str, CommandHistoryEntry] = {}
        for item in raw.get("command_history", []):
            if not isinstance(item, dict):
                continue
            command_id = str(item.get("command_id") or "").strip()
            if not command_id:
                continue
            entries[command_id] = CommandHistoryEntry(
                command_id=command_id,
                uses=max(0, int(item.get("uses") or 0)),
                last_used=str(item.get("last_used") or ""),
                last_query=str(item.get("last_query") or ""),
            )
        self._entries = entries
        raw_recent_queries = raw.get("recent_queries")
        if isinstance(raw_recent_queries, list):
            recent_queries = [str(item).strip() for item in raw_recent_queries if str(item).strip()]
        else:
            recent_queries = [
                item.last_query.strip()
                for item in sorted(entries.values(), key=lambda item: item.last_used)
                if item.last_query.strip()
            ]
        self._recent_queries = _unique_recent_queries(recent_queries)[-self.MAX_RECENT_QUERIES :]

    def list(self) -> list[CommandHistoryEntry]:
        return sorted(
            self._entries.values(),
            key=lambda item: (item.uses, item.last_used),
            reverse=True,
        )

    def record(self, command_id: str, query: str = "") -> None:
        clean_id = command_id.strip()
        if not clean_id:
            return

        clean_query = query.strip()
        if clean_query:
            self._recent_queries = [item for item in self._recent_queries if item != clean_query]
            self._recent_queries.append(clean_query)
            self._recent_queries = self._recent_queries[-self.MAX_RECENT_QUERIES :]

        current = self._entries.get(clean_id)
        uses = 1 if current is None else current.uses + 1
        self._entries[clean_id] = CommandHistoryEntry(
            command_id=clean_id,
            uses=uses,
            last_used=_now_iso(),
            last_query=clean_query,
        )
        self._save()

    def recent_queries(self, limit: int | None = None) -> list[str]:
        """Return previously executed queries, newest first."""
        queries = list(reversed(self._recent_queries))
        if limit is None:
            return queries
        return queries[: max(0, limit)]

    def score_boost(self, command_id: str) -> float:
        entry = self._entries.get(command_id)
        if entry is None or entry.uses <= 0:
            return 0.0

        uses_boost = min(0.12, math.log1p(entry.uses) * 0.035)
        recency_boost = _recency_boost(entry.last_used)
        return min(0.18, uses_boost + recency_boost)

    def _save(self) -> None:
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "command_history": [
                {
                    "command_id": item.command_id,
                    "uses": item.uses,
                    "last_used": item.last_used,
                    "last_query": item.last_query,
                }
                for item in self.list()
            ],
            "recent_queries": list(self._recent_queries),
        }
        self.storage_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _unique_recent_queries(queries: list[str]) -> list[str]:
    unique: list[str] = []
    seen: set[str] = set()
    for query in queries:
        if query in seen:
            continue
        seen.add(query)
        unique.append(query)
    return unique


def _recency_boost(value: str) -> float:
    try:
        used_at = datetime.fromisoformat(value)
    except ValueError:
        return 0.0

    if used_at.tzinfo is None:
        used_at = used_at.replace(tzinfo=timezone.utc)

    age = datetime.now(timezone.utc) - used_at
    if age.days < 1:
        return 0.06
    if age.days < 7:
        return 0.04
    if age.days < 30:
        return 0.02
    return 0.0
