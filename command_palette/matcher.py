from __future__ import annotations

import difflib
from collections import OrderedDict
import re
import unicodedata

from .models import CommandMatch, LoadedCommand

PLACEHOLDER_RE = re.compile(r"\[([A-Za-z_][A-Za-z0-9_]*)\]")
QUOTED_OR_UNQUOTED_VALUE_RE = r'"(?:[^"\\]|\\.)*"|\'(?:[^\'\\]|\\.)*\'|.+?'
SEARCH_CACHE_SIZE = 128


class CommandMatcher:
    def __init__(self, commands: list[LoadedCommand]) -> None:
        self._examples: list[ExampleMatcher] = []
        self._search_cache: OrderedDict[tuple[str, int], tuple[CommandMatch, ...]] = OrderedDict()
        for command in commands:
            for example in command.definition.invocation_patterns:
                self._examples.append(ExampleMatcher(command, example))

    def search(self, query: str, limit: int = 6) -> list[CommandMatch]:
        clean_query = query.strip()
        if not clean_query:
            return []

        cache_key = (clean_query, limit)
        cached = self._search_cache.get(cache_key)
        if cached is not None:
            self._search_cache.move_to_end(cache_key)
            return list(cached)

        normalized_query = _normalize(clean_query)

        best_by_command: dict[str, CommandMatch] = {}
        for matcher in self._examples:
            match = matcher.match(clean_query, normalized_query)
            if match.score < 0.25:
                continue

            key = match.command.definition.full_id
            current = best_by_command.get(key)
            if current is None or match.score > current.score:
                best_by_command[key] = match

        result = tuple(sorted(best_by_command.values(), key=lambda item: item.score, reverse=True)[:limit])
        self._search_cache[cache_key] = result
        self._search_cache.move_to_end(cache_key)
        if len(self._search_cache) > SEARCH_CACHE_SIZE:
            self._search_cache.popitem(last=False)
        return list(result)


class ExampleMatcher:
    def __init__(self, command: LoadedCommand, example: str) -> None:
        self.command = command
        self.example = example
        self.regex = _template_to_regex(example)
        self.search_phrase = _normalize(PLACEHOLDER_RE.sub("", example)).strip()
        self.prefix = example.split("[", 1)[0].strip()
        self.normalized_prefix = _normalize(self.prefix)

    def match(self, query: str, normalized_query: str | None = None) -> CommandMatch:
        clean_query = query.strip()
        direct = self.regex.fullmatch(clean_query)
        if direct:
            parameters = {key: _strip_quotes(value.strip()) for key, value in direct.groupdict().items()}
            return CommandMatch(self.command, 1.0, self.example, parameters)

        normalized_query = _normalize(clean_query) if normalized_query is None else normalized_query
        if not normalized_query:
            return CommandMatch(self.command, 0.0, self.example, {})

        ratio = difflib.SequenceMatcher(None, self.search_phrase, normalized_query).ratio()
        score = ratio * 0.72

        if self.search_phrase.startswith(normalized_query):
            score = max(score, 0.62 + min(len(normalized_query) / max(len(self.search_phrase), 1), 1) * 0.25)

        if normalized_query.startswith(self.search_phrase):
            score = max(score, 0.82)

        if self.normalized_prefix and normalized_query.startswith(self.normalized_prefix):
            score = max(score, 0.9)

        parameters = self._extract_parameters_from_prefix(query)
        if parameters and any(parameters.values()):
            score = min(0.98, score + 0.08)

        return CommandMatch(self.command, score, self.example, parameters)

    def _extract_parameters_from_prefix(self, query: str) -> dict[str, str]:
        placeholders = PLACEHOLDER_RE.findall(self.example)
        if not placeholders or not self.prefix:
            return {}

        pattern = _literal_to_regex(self.prefix) + r"\s*(?P<value>.+)?\s*$"
        match = re.match(pattern, query.strip(), flags=re.IGNORECASE)
        if not match:
            return {}

        value = _strip_quotes((match.group("value") or "").strip())
        if not value:
            return {}
        return {placeholders[0]: value}


def _template_to_regex(template: str) -> re.Pattern[str]:
    parts: list[str] = ["^\\s*"]
    position = 0
    for match in PLACEHOLDER_RE.finditer(template):
        parts.append(_literal_to_regex(template[position : match.start()]))
        parts.append(f"(?P<{match.group(1)}>{QUOTED_OR_UNQUOTED_VALUE_RE})")
        position = match.end()
    parts.append(_literal_to_regex(template[position:]))
    parts.append("\\s*$")
    return re.compile("".join(parts), flags=re.IGNORECASE)


def _literal_to_regex(text: str) -> str:
    escaped = re.escape(text)
    escaped = re.sub(r"\\\s+", r"\\s+", escaped)
    return escaped


def _normalize(value: str) -> str:
    without_accents = "".join(
        char
        for char in unicodedata.normalize("NFKD", value.lower())
        if not unicodedata.combining(char)
    )
    without_placeholders = PLACEHOLDER_RE.sub("", without_accents)
    return re.sub(r"\s+", " ", without_placeholders).strip()


def _strip_quotes(value: str) -> str:
    if len(value) >= 2 and value[0] == value[-1] and value[0] in {'"', "'"}:
        return value[1:-1]
    return value
