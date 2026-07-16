#!/usr/bin/env python3
"""Visor Tkinter de tablas MySQL y registros relacionados."""

from __future__ import annotations

import os
import queue
import random
import re
import tempfile
import threading
import tkinter as tk
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable

import pymysql

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
except Exception:  # pragma: no cover - permite ejecutar el script fuera del shell PyScripts
    FlatButton = None  # type: ignore[assignment]

try:
    from addons.global_python_scripts.config_store import get_view_config, set_view_config
except Exception:  # pragma: no cover - permite ejecutar el script fuera del shell PyScripts
    get_view_config = None  # type: ignore[assignment]
    set_view_config = None  # type: ignore[assignment]

try:
    from dotenv import dotenv_values
except Exception:  # pragma: no cover - fallback para entornos sin python-dotenv
    dotenv_values = None


IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
TRUTHY = {"1", "true", "yes", "on"}
DEFAULT_SAMPLE_LIMIT = 50
MAX_SQL_ROWS = 500
MAX_RELATED_TABLES = 24
BINARY_SAMPLE_TYPES = {
    "binary",
    "varbinary",
    "tinyblob",
    "blob",
    "mediumblob",
    "longblob",
}
SPATIAL_TYPES = {
    "geometry",
    "point",
    "linestring",
    "polygon",
    "multipoint",
    "multilinestring",
    "multipolygon",
    "geometrycollection",
}
READ_ONLY_SQL_START = {"select", "with", "show", "describe", "desc", "explain"}
FORBIDDEN_SQL_WORDS = re.compile(
    r"\b(insert|update|delete|drop|alter|create|truncate|replace|grant|revoke|call|set|use|"
    r"lock|unlock|commit|rollback|start|begin|load|handler|analyze|optimize|repair)\b",
    re.IGNORECASE,
)
SQL_IDENT_PATTERN = r"`[^`]+`|[A-Za-z_][A-Za-z0-9_]*"
SQL_QUALIFIED_IDENT_PATTERN = rf"(?:{SQL_IDENT_PATTERN})(?:\s*\.\s*(?:{SQL_IDENT_PATTERN}))?"
SQL_SELECT_SOURCE_RE = re.compile(rf"\bFROM\s+(?P<table>{SQL_QUALIFIED_IDENT_PATTERN})(?=\s|$)", re.IGNORECASE)
SQL_MULTI_SOURCE_RE = re.compile(r"\b(JOIN|UNION|INTERSECT|EXCEPT)\b", re.IGNORECASE)
TRIGGER_SOURCE_COLUMN_RE = re.compile(rf"\b(?:NEW|OLD)\s*\.\s*({SQL_IDENT_PATTERN})", re.IGNORECASE)
TRIGGER_EXACT_SOURCE_COLUMN_RE = re.compile(rf"^\s*(?:NEW|OLD)\s*\.\s*({SQL_IDENT_PATTERN})\s*$", re.IGNORECASE)
TRIGGER_COMPARE_TO_SOURCE_RE = re.compile(
    rf"(?:{SQL_QUALIFIED_IDENT_PATTERN}\s*\.\s*)?({SQL_IDENT_PATTERN})\s*=\s*\b(?:NEW|OLD)\s*\.\s*({SQL_IDENT_PATTERN})",
    re.IGNORECASE,
)
TRIGGER_SOURCE_TO_COMPARE_RE = re.compile(
    rf"\b(?:NEW|OLD)\s*\.\s*({SQL_IDENT_PATTERN})\s*=\s*(?:{SQL_QUALIFIED_IDENT_PATTERN}\s*\.\s*)?({SQL_IDENT_PATTERN})",
    re.IGNORECASE,
)
COLORS = {
    "bg": "#0a1320",
    "panel": "#0f1b2d",
    "panel_alt": "#142235",
    "panel_soft": "#18283c",
    "card": "#0f1b2d",
    "card_alt": "#142235",
    "border": "#2a3c55",
    "border_soft": "#1d2d43",
    "text": "#f3f7fb",
    "muted": "#a8b5c6",
    "muted_soft": "#718197",
    "accent": "#35c28f",
    "accent_hover": "#42d6a2",
    "accent_soft": "#12382f",
    "danger": "#c2410c",
    "input": "#08111d",
    "input_alt": "#0c1725",
    "row": "#0d1928",
    "row_alt": "#111f31",
}


@dataclass(frozen=True)
class ColumnInfo:
    name: str
    data_type: str


@dataclass(frozen=True)
class ForeignKey:
    table_schema: str
    table: str
    column: str
    referenced_schema: str
    referenced_table: str
    referenced_column: str


@dataclass(frozen=True)
class TriggerLink:
    trigger_schema: str
    trigger_name: str
    source_schema: str
    source_table: str
    target_schema: str
    target_table: str
    source_column: str
    target_column: str
    action_timing: str
    event_manipulation: str


@dataclass(frozen=True)
class RelationPoint:
    selected_column: str
    related_column: str
    kind: str


@dataclass(frozen=True)
class RelatedTable:
    schema: str
    table: str
    selected_column: str
    related_column: str
    kind: str
    points: tuple[RelationPoint, ...] = ()

    def join_points(self) -> tuple[RelationPoint, ...]:
        if self.points:
            return self.points
        if self.selected_column and self.related_column:
            return (RelationPoint(self.selected_column, self.related_column, self.kind),)
        return ()


@dataclass
class DatabaseMetadata:
    tables: list[str]
    columns: dict[str, list[ColumnInfo]]
    primary_keys: dict[str, list[str]]
    foreign_keys: list[ForeignKey]
    trigger_links: list[TriggerLink]


@dataclass
class DisplayedSample:
    title: str
    columns: list[str]
    rows: list[dict[str, Any]]
    caption: str = ""
    table_name: str | None = None
    schema_name: str | None = None
    load_all: bool = False
    search_text: str = ""


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        values[key] = value
    return values


def validate_identifier(value: str, label: str) -> str:
    text = (value or "").strip()
    if not text or not IDENT_RE.fullmatch(text):
        raise ValueError(f"{label} invalido: {value!r}")
    return text


def q_ident(identifier: str) -> str:
    return f"`{validate_identifier(identifier, 'Identificador SQL')}`"


def q_table(schema: str, table: str) -> str:
    return f"{q_ident(schema)}.{q_ident(table)}"


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float, Decimal)):
        return str(value)
    if isinstance(value, bytes):
        return "X'" + value.hex() + "'"
    escaped = str(value).replace("\\", "\\\\").replace("'", "''")
    return f"'{escaped}'"


def display_value(value: Any, max_len: int = 180) -> str:
    if value is None:
        return ""
    if isinstance(value, bytes):
        text = "0x" + value.hex()
    else:
        text = str(value)
    text = text.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    if len(text) > max_len:
        return text[: max_len - 1] + "..."
    return text


def load_connection_env(env_file: str) -> dict[str, Any]:
    if not env_file:
        raise ValueError("Debes seleccionar un archivo .env.")
    path = Path(env_file).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"No existe el .env: {path}")

    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host:
        raise ValueError("Falta AZURE_MYSQL_HOST en el .env.")
    if not user or not password:
        raise ValueError("Faltan credenciales. Usa AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE.")

    env["_ENV_PATH"] = str(path)
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = str(env.get("AZURE_MYSQL_SSL", "")).strip().lower() in TRUTHY
    if not ssl_enabled:
        return None, None

    pem_text = str(env.get("PEM_CERTIFICATE_DDBB") or "").strip()
    if pem_text:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(pem_text.replace("\\n", "\n"))
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            raise
        return {"ca": temp_path}, temp_path

    return {}, None


def connect_mysql(env: dict[str, Any], database: str | None = None) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": int(env.get("MYSQL_CONNECT_TIMEOUT") or 10),
        "read_timeout": int(env.get("MYSQL_READ_TIMEOUT") or 600),
        "write_timeout": int(env.get("MYSQL_WRITE_TIMEOUT") or 600),
    }
    if database:
        kwargs["database"] = validate_identifier(database, "Base de datos")
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def close_connection(conn: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if conn is not None:
        conn.close()
    if temp_pem:
        try:
            os.unlink(temp_pem)
        except OSError:
            pass


def strip_sql_comments(sql: str) -> str:
    lines: list[str] = []
    for line in sql.splitlines():
        stripped = line.strip()
        if stripped.startswith("--") or stripped.startswith("#"):
            continue
        lines.append(line)
    return "\n".join(lines).strip()


def validate_read_only_sql(sql: str) -> str:
    clean = strip_sql_comments(sql)
    if not clean:
        raise ValueError("Escribe una consulta SQL.")
    if ";" in clean.rstrip().rstrip(";"):
        raise ValueError("Solo se permite una consulta SQL cada vez.")
    clean = clean.rstrip().rstrip(";").strip()
    first_match = re.match(r"([A-Za-z]+)", clean)
    first = first_match.group(1).lower() if first_match else ""
    if first not in READ_ONLY_SQL_START:
        raise ValueError("Solo se permiten consultas de lectura: SELECT, WITH, SHOW, DESCRIBE o EXPLAIN.")
    if FORBIDDEN_SQL_WORDS.search(clean):
        raise ValueError("Consulta bloqueada: la consola no permite sentencias de escritura o DDL.")
    return clean


def is_spatial_column(col: ColumnInfo) -> bool:
    return col.data_type.lower() in SPATIAL_TYPES


def is_opaque_sample_column(col: ColumnInfo) -> bool:
    lower_name = col.name.strip().lower()
    lower_type = col.data_type.strip().lower()
    if lower_type in SPATIAL_TYPES or lower_type in BINARY_SAMPLE_TYPES:
        return True
    return any(token in lower_name for token in ("blob", "imagen", "image", "foto", "photo", "archivo", "file"))


def clean_sql_identifier(value: str) -> str:
    text = value.strip()
    if text.startswith("`") and text.endswith("`"):
        text = text[1:-1].replace("``", "`")
    return text


def split_qualified_sql_identifier(value: str, default_schema: str) -> tuple[str, str]:
    parts = [clean_sql_identifier(part) for part in re.split(r"\s*\.\s*", value.strip()) if part.strip()]
    if len(parts) >= 2:
        return parts[-2], parts[-1]
    if parts:
        return default_schema, parts[0]
    return default_schema, ""


def infer_direct_select_source(sql: str, default_schema: str) -> tuple[str, str] | None:
    clean = sql.strip()
    if not re.match(r"^SELECT\b", clean, re.IGNORECASE):
        return None
    if SQL_MULTI_SOURCE_RE.search(clean):
        return None
    match = SQL_SELECT_SOURCE_RE.search(clean)
    if not match:
        return None
    schema, table = split_qualified_sql_identifier(match.group("table"), default_schema)
    if not IDENT_RE.fullmatch(schema) or not IDENT_RE.fullmatch(table):
        return None
    return schema, table


def split_sql_arguments(text: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    depth = 0
    quote: str | None = None
    index = 0
    while index < len(text):
        char = text[index]
        if quote is not None:
            current.append(char)
            if char == quote:
                if index + 1 < len(text) and text[index + 1] == quote:
                    current.append(text[index + 1])
                    index += 1
                else:
                    quote = None
            elif char == "\\" and index + 1 < len(text):
                current.append(text[index + 1])
                index += 1
        else:
            if char in ("'", '"', "`"):
                quote = char
                current.append(char)
            elif char == "(":
                depth += 1
                current.append(char)
            elif char == ")":
                depth = max(0, depth - 1)
                current.append(char)
            elif char == "," and depth == 0:
                parts.append("".join(current).strip())
                current = []
            else:
                current.append(char)
        index += 1
    if current or text.strip():
        parts.append("".join(current).strip())
    return parts


def exact_trigger_source_column(expression: str) -> str | None:
    match = TRIGGER_EXACT_SOURCE_COLUMN_RE.fullmatch(expression)
    if not match:
        return None
    column = clean_sql_identifier(match.group(1))
    return column if IDENT_RE.fullmatch(column) else None


def find_statement_end(sql: str, start: int) -> int:
    quote: str | None = None
    index = start
    while index < len(sql):
        char = sql[index]
        if quote is not None:
            if char == quote:
                if index + 1 < len(sql) and sql[index + 1] == quote:
                    index += 1
                else:
                    quote = None
            elif char == "\\":
                index += 1
        else:
            if char in ("'", '"', "`"):
                quote = char
            elif char == ";":
                return index
        index += 1
    return len(sql)


def trigger_target_sort_key(link: TriggerLink) -> tuple[str, str, str, str, str]:
    return (
        link.target_schema.lower(),
        link.target_table.lower(),
        link.target_column.lower(),
        link.trigger_name.lower(),
        link.source_column.lower(),
    )


def extract_trigger_links(
    *,
    default_schema: str,
    trigger_schema: str,
    trigger_name: str,
    source_schema: str,
    source_table: str,
    action_statement: str,
    action_timing: str,
    event_manipulation: str,
    known_columns: dict[str, list[ColumnInfo]],
) -> list[TriggerLink]:
    links: dict[tuple[str, str, str, str], TriggerLink] = {}

    def target_columns_for(target_schema: str, target_table: str) -> set[str]:
        if target_schema != default_schema:
            return set()
        return {col.name for col in known_columns.get(target_table, [])}

    def add_link(target_schema: str, target_table: str, source_column: str, target_column: str) -> None:
        if target_schema == source_schema and target_table == source_table:
            return
        if not all(IDENT_RE.fullmatch(value or "") for value in (target_schema, target_table, source_column, target_column)):
            return
        key = (target_schema, target_table, source_column, target_column)
        links[key] = TriggerLink(
            trigger_schema=trigger_schema,
            trigger_name=trigger_name,
            source_schema=source_schema,
            source_table=source_table,
            target_schema=target_schema,
            target_table=target_table,
            source_column=source_column,
            target_column=target_column,
            action_timing=action_timing,
            event_manipulation=event_manipulation,
        )

    def add_target_only_if_needed(target_schema: str, target_table: str) -> None:
        if target_schema == source_schema and target_table == source_table:
            return
        if not all(IDENT_RE.fullmatch(value or "") for value in (target_schema, target_table)):
            return
        if any(key[0] == target_schema and key[1] == target_table for key in links):
            return
        key = (target_schema, target_table, "", "")
        links[key] = TriggerLink(
            trigger_schema=trigger_schema,
            trigger_name=trigger_name,
            source_schema=source_schema,
            source_table=source_table,
            target_schema=target_schema,
            target_table=target_table,
            source_column="",
            target_column="",
            action_timing=action_timing,
            event_manipulation=event_manipulation,
        )

    def add_comparison_links(segment: str, target_schema: str, target_table: str) -> None:
        for match in TRIGGER_COMPARE_TO_SOURCE_RE.finditer(segment):
            target_column = clean_sql_identifier(match.group(1))
            source_column = clean_sql_identifier(match.group(2))
            add_link(target_schema, target_table, source_column, target_column)
        for match in TRIGGER_SOURCE_TO_COMPARE_RE.finditer(segment):
            source_column = clean_sql_identifier(match.group(1))
            target_column = clean_sql_identifier(match.group(2))
            add_link(target_schema, target_table, source_column, target_column)

    def add_same_name_fallback(segment: str, target_schema: str, target_table: str) -> None:
        target_columns = target_columns_for(target_schema, target_table)
        if not target_columns:
            return
        for match in TRIGGER_SOURCE_COLUMN_RE.finditer(segment):
            source_column = clean_sql_identifier(match.group(1))
            if source_column in target_columns:
                add_link(target_schema, target_table, source_column, source_column)

    dml_target_re = re.compile(
        rf"\b(?P<verb>INSERT|REPLACE)\b(?:\s+(?:LOW_PRIORITY|DELAYED|HIGH_PRIORITY|IGNORE))*"
        rf"\s+INTO\s+(?P<table>{SQL_QUALIFIED_IDENT_PATTERN})(?:\s*\((?P<columns>[^)]*)\))?",
        re.IGNORECASE | re.DOTALL,
    )
    for match in dml_target_re.finditer(action_statement):
        target_schema, target_table = split_qualified_sql_identifier(match.group("table"), default_schema)
        statement_end = find_statement_end(action_statement, match.end())
        segment = action_statement[match.start() : statement_end]
        columns_text = match.group("columns") or ""
        target_columns = [clean_sql_identifier(part) for part in split_sql_arguments(columns_text)]
        values_match = re.search(r"\bVALUES\s*\((?P<values>.*?)\)", segment, re.IGNORECASE | re.DOTALL)
        if target_columns and values_match:
            values = split_sql_arguments(values_match.group("values"))
            for target_column, expression in zip(target_columns, values):
                source_column = exact_trigger_source_column(expression)
                if source_column:
                    add_link(target_schema, target_table, source_column, target_column)
        add_comparison_links(segment, target_schema, target_table)
        add_same_name_fallback(segment, target_schema, target_table)
        add_target_only_if_needed(target_schema, target_table)

    update_re = re.compile(
        rf"\bUPDATE\b(?:\s+(?:LOW_PRIORITY|IGNORE))*\s+(?P<table>{SQL_QUALIFIED_IDENT_PATTERN})"
        rf"(?:\s+(?:AS\s+)?(?:{SQL_IDENT_PATTERN}))?\s+SET\b",
        re.IGNORECASE | re.DOTALL,
    )
    for match in update_re.finditer(action_statement):
        target_schema, target_table = split_qualified_sql_identifier(match.group("table"), default_schema)
        statement_end = find_statement_end(action_statement, match.end())
        segment = action_statement[match.start() : statement_end]
        add_comparison_links(segment, target_schema, target_table)
        add_same_name_fallback(segment, target_schema, target_table)
        add_target_only_if_needed(target_schema, target_table)

    delete_re = re.compile(
        rf"\bDELETE\b(?:\s+(?:LOW_PRIORITY|QUICK|IGNORE))*\s+FROM\s+(?P<table>{SQL_QUALIFIED_IDENT_PATTERN})",
        re.IGNORECASE | re.DOTALL,
    )
    for match in delete_re.finditer(action_statement):
        target_schema, target_table = split_qualified_sql_identifier(match.group("table"), default_schema)
        statement_end = find_statement_end(action_statement, match.end())
        segment = action_statement[match.start() : statement_end]
        add_comparison_links(segment, target_schema, target_table)
        add_same_name_fallback(segment, target_schema, target_table)
        add_target_only_if_needed(target_schema, target_table)

    return sorted(links.values(), key=trigger_target_sort_key)


class ScrollableFrame(ttk.Frame):
    SCROLL_FRAME_MS = 8
    WHEEL_PIXELS_PER_NOTCH = 72.0
    TRACKPAD_PIXEL_SCALE = 2.4
    MAX_PIXELS_PER_FRAME = 180.0

    def __init__(self, parent: tk.Widget) -> None:
        super().__init__(parent, style="Rel.TFrame")
        self._pending_scroll_pixels = 0.0
        self._scroll_flush_job: str | None = None
        self._scrollregion_job: str | None = None
        self._wheel_bind_ids: dict[str, str] = {}
        self._active_wheel_tree: ttk.Treeview | None = None
        self.canvas = tk.Canvas(self, bg=COLORS["bg"], highlightthickness=0, yscrollincrement=1)
        self.scrollbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.canvas.yview)
        self.content = tk.Frame(self.canvas, bg=COLORS["bg"])
        self.window_id = self.canvas.create_window((0, 0), window=self.content, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.content.bind("<Configure>", self._on_content_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<Button-1>", lambda _event: self.deactivate_wheel_tree(), add="+")
        self.content.bind("<Button-1>", lambda _event: self.deactivate_wheel_tree(), add="+")
        self._bind_mousewheel_to_toplevel()
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _on_content_configure(self, _event: tk.Event) -> None:
        if self._scrollregion_job is None:
            self._scrollregion_job = self.after_idle(self._flush_scrollregion)

    def _flush_scrollregion(self) -> None:
        self._scrollregion_job = None
        if not self.winfo_exists():
            return
        bbox = self.canvas.bbox("all")
        if bbox is not None:
            self.canvas.configure(scrollregion=bbox)

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self.window_id, width=event.width)

    def _bind_mousewheel_to_toplevel(self) -> None:
        if self._wheel_bind_ids:
            return
        root = self.winfo_toplevel()
        self._wheel_bind_ids["<MouseWheel>"] = root.bind("<MouseWheel>", self._on_mousewheel, add="+")
        self._wheel_bind_ids["<Button-4>"] = root.bind("<Button-4>", self._on_mousewheel_up, add="+")
        self._wheel_bind_ids["<Button-5>"] = root.bind("<Button-5>", self._on_mousewheel_down, add="+")

    def _unbind_mousewheel_from_toplevel(self) -> None:
        root = self.winfo_toplevel()
        for sequence, bind_id in list(self._wheel_bind_ids.items()):
            try:
                root.unbind(sequence, bind_id)
            except tk.TclError:
                pass
        self._wheel_bind_ids.clear()

    def _pointer_inside(self) -> bool:
        pointer_x = self.winfo_pointerx()
        pointer_y = self.winfo_pointery()
        root_x = self.canvas.winfo_rootx()
        root_y = self.canvas.winfo_rooty()
        return (
            root_x <= pointer_x <= root_x + self.canvas.winfo_width()
            and root_y <= pointer_y <= root_y + self.canvas.winfo_height()
        )

    def _active_tree_exists(self) -> bool:
        try:
            return self._active_wheel_tree is not None and bool(self._active_wheel_tree.winfo_exists())
        except tk.TclError:
            self._active_wheel_tree = None
            return False

    def activate_wheel_tree(self, tree: ttk.Treeview) -> None:
        self._active_wheel_tree = tree

    def deactivate_wheel_tree(self) -> None:
        self._active_wheel_tree = None

    def _on_mousewheel(self, event: tk.Event) -> str:
        if not self._pointer_inside():
            return ""
        if self._active_tree_exists():
            self._scroll_tree_from_delta(event.delta)
            return "break"
        if event.delta == 0:
            return "break"
        self._queue_pixel_scroll(self._event_delta_to_pixels(event.delta))
        return "break"

    def _on_mousewheel_up(self, event: tk.Event) -> str:
        if not self._pointer_inside():
            return ""
        if self._active_tree_exists():
            self._scroll_active_tree(-1)
            return "break"
        self._queue_pixel_scroll(-self.WHEEL_PIXELS_PER_NOTCH)
        return "break"

    def _on_mousewheel_down(self, event: tk.Event) -> str:
        if not self._pointer_inside():
            return ""
        if self._active_tree_exists():
            self._scroll_active_tree(1)
            return "break"
        self._queue_pixel_scroll(self.WHEEL_PIXELS_PER_NOTCH)
        return "break"

    def _scroll_tree_from_delta(self, delta: int) -> None:
        if delta == 0:
            return
        if abs(delta) >= 120:
            units = int(-(delta / 120.0))
        else:
            units = -1 if delta > 0 else 1
        self._scroll_active_tree(units)

    def _scroll_active_tree(self, units: int) -> None:
        if not self._active_tree_exists() or units == 0:
            return
        assert self._active_wheel_tree is not None
        try:
            self._active_wheel_tree.yview_scroll(units, "units")
        except tk.TclError:
            self._active_wheel_tree = None

    def _event_delta_to_pixels(self, delta: int) -> float:
        # Precision trackpads emit small deltas; wheel mice usually emit +/-120.
        if abs(delta) >= 120:
            return -(delta / 120.0) * self.WHEEL_PIXELS_PER_NOTCH
        return -float(delta) * self.TRACKPAD_PIXEL_SCALE

    def _queue_pixel_scroll(self, pixels: float) -> None:
        self._pending_scroll_pixels += pixels
        if self._scroll_flush_job is None:
            self._scroll_flush_job = self.after(self.SCROLL_FRAME_MS, self._flush_pixel_scroll)

    def _flush_pixel_scroll(self) -> None:
        self._scroll_flush_job = None
        pixels = self._pending_scroll_pixels
        if abs(pixels) < 0.5:
            self._pending_scroll_pixels = 0.0
            return
        if pixels > self.MAX_PIXELS_PER_FRAME:
            pixels_to_apply = self.MAX_PIXELS_PER_FRAME
        elif pixels < -self.MAX_PIXELS_PER_FRAME:
            pixels_to_apply = -self.MAX_PIXELS_PER_FRAME
        else:
            pixels_to_apply = pixels
        self._pending_scroll_pixels -= pixels_to_apply
        self._scroll_by_pixels(pixels_to_apply)
        if abs(self._pending_scroll_pixels) >= 0.5 and self._scroll_flush_job is None:
            self._scroll_flush_job = self.after(self.SCROLL_FRAME_MS, self._flush_pixel_scroll)

    def _scroll_by_pixels(self, pixels: float) -> None:
        bbox = self.canvas.bbox("all")
        if bbox is None:
            return
        content_height = max(1.0, float(bbox[3] - bbox[1]))
        viewport_height = float(self.canvas.winfo_height())
        max_scroll = max(0.0, content_height - viewport_height)
        if max_scroll <= 0:
            self.canvas.yview_moveto(0.0)
            return
        first, _last = self.canvas.yview()
        current_top = first * content_height
        next_top = min(max(current_top + pixels, 0.0), max_scroll)
        self.canvas.yview_moveto(next_top / content_height)

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        for job in (self._scroll_flush_job, self._scrollregion_job):
            if job is not None:
                try:
                    self.after_cancel(job)
                except tk.TclError:
                    pass
        self._scroll_flush_job = None
        self._scrollregion_job = None
        self._pending_scroll_pixels = 0.0
        self._unbind_mousewheel_from_toplevel()


class TablePreview(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        title: str,
        columns: list[str],
        rows: list[dict[str, Any]],
        on_row_open: Callable[[dict[str, Any]], None] | None = None,
        on_load_all: Callable[[], None] | None = None,
        on_search: Callable[[str], None] | None = None,
        on_mousewheel: Callable[[tk.Event], str] | None = None,
        on_mousewheel_up: Callable[[tk.Event], str] | None = None,
        on_mousewheel_down: Callable[[tk.Event], str] | None = None,
        on_tree_activate: Callable[[ttk.Treeview], None] | None = None,
        on_background_click: Callable[[], None] | None = None,
        caption: str = "",
        search_text: str = "",
    ) -> None:
        super().__init__(
            parent,
            bg=COLORS["panel"],
            padx=12,
            pady=10,
            highlightthickness=1,
            highlightbackground=COLORS["border_soft"],
        )
        self.rows_by_iid: dict[str, dict[str, Any]] = {}
        self.on_row_open = on_row_open
        self.on_load_all = on_load_all
        self.on_search = on_search
        self.on_mousewheel = on_mousewheel
        self.on_mousewheel_up = on_mousewheel_up
        self.on_mousewheel_down = on_mousewheel_down
        self.on_tree_activate = on_tree_activate
        self.on_background_click = on_background_click
        self.search_var = tk.StringVar(value=search_text)
        self._search_after_id: str | None = None
        self.search_entry: tk.Entry | None = None
        self.grid_columnconfigure(0, weight=1)
        self._bind_background_click(self)

        header = tk.Frame(self, bg=COLORS["panel"])
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)
        self._bind_background_click(header)
        title_label = tk.Label(header, text=title, bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 12, "bold"))
        title_label.grid(row=0, column=0, sticky="w")
        self._bind_background_click(title_label)
        tools = tk.Frame(header, bg=COLORS["panel"])
        tools.grid(row=0, column=1, sticky="e", padx=(12, 0))
        self._bind_background_click(tools)
        if self.on_load_all is not None:
            load_button = self._small_button(tools, "Todas", self.on_load_all)
            load_button.grid(row=0, column=0, sticky="e", padx=(0, 8))
            self._bind_background_click(load_button)
        if self.on_search is not None:
            self.search_entry = tk.Entry(
                tools,
                textvariable=self.search_var,
                bg=COLORS["input"],
                fg=COLORS["text"],
                insertbackground=COLORS["text"],
                relief=tk.FLAT,
                highlightthickness=1,
                highlightbackground=COLORS["border_soft"],
                highlightcolor=COLORS["accent"],
                font=("Arial", 10),
                width=24,
            )
            self.search_entry.grid(row=0, column=1, sticky="e", ipady=4)
            self._bind_background_click(self.search_entry)
            self.search_var.trace_add("write", self._on_search_change)
        if caption:
            caption_label = tk.Label(
                header,
                text=caption,
                bg=COLORS["panel"],
                fg=COLORS["muted"],
                font=("Arial", 10),
                anchor="e",
                justify=tk.RIGHT,
                wraplength=760,
            )
            caption_label.grid(
                row=1, column=0, columnspan=2, sticky="ew", pady=(5, 0)
            )
            self._bind_background_click(caption_label)

        box = tk.Frame(self, bg=COLORS["panel"])
        box.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
        self._bind_background_click(box)
        box.grid_columnconfigure(0, weight=1)
        box.grid_rowconfigure(0, weight=1)
        height = max(3, min(12, len(rows) + 1))
        self.tree = ttk.Treeview(box, columns=columns, show="headings", height=height, style="Rel.Treeview")
        y_scroll = ttk.Scrollbar(box, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(box, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        y_scroll.bind("<Button-1>", self._activate_tree_scroll, add="+")
        x_scroll.bind("<Button-1>", self._activate_tree_scroll, add="+")
        self.tree.tag_configure("odd", background=COLORS["row"])
        self.tree.tag_configure("even", background=COLORS["row_alt"])

        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=max(92, min(220, len(col) * 11)), stretch=True)
        for index, row in enumerate(rows):
            iid = str(index)
            self.rows_by_iid[iid] = row
            tag = "even" if index % 2 == 0 else "odd"
            self.tree.insert("", tk.END, iid=iid, values=[display_value(row.get(col)) for col in columns], tags=(tag,))
        self.tree.bind("<Button-1>", self._activate_tree_scroll, add="+")
        self.tree.bind("<Double-1>", self._open_selected)
        if self.on_mousewheel is not None:
            self.tree.bind("<MouseWheel>", self.on_mousewheel)
        if self.on_mousewheel_up is not None:
            self.tree.bind("<Button-4>", self.on_mousewheel_up)
        if self.on_mousewheel_down is not None:
            self.tree.bind("<Button-5>", self.on_mousewheel_down)

    def _bind_background_click(self, widget: tk.Widget) -> None:
        if self.on_background_click is not None:
            widget.bind("<Button-1>", lambda _event: self.on_background_click(), add="+")

    def _activate_tree_scroll(self, _event: tk.Event) -> None:
        if self.on_tree_activate is not None:
            self.on_tree_activate(self.tree)

    def _small_button(self, parent: tk.Widget, text: str, command: Callable[[], None]) -> tk.Widget:
        if FlatButton is not None:
            return FlatButton(
                parent,
                text=text,
                command=command,
                bg=COLORS["panel_soft"],
                hover_bg=COLORS["border"],
                fg=COLORS["text"],
                padx=10,
                pady=5,
                font=("Arial", 10, "bold"),
            )
        return tk.Button(parent, text=text, command=command, bg=COLORS["panel_soft"], fg=COLORS["text"], relief=tk.FLAT)

    def _on_search_change(self, *_args: object) -> None:
        if self.on_search is None:
            return
        if self._search_after_id is not None:
            try:
                self.after_cancel(self._search_after_id)
            except tk.TclError:
                pass
        self._search_after_id = self.after(500, self._run_search)

    def _run_search(self) -> None:
        self._search_after_id = None
        if self.on_search is not None:
            self.on_search(self.search_var.get())

    def _open_selected(self, _event: tk.Event) -> str:
        if self.on_row_open is None:
            return "break"
        selected = self.tree.selection()
        if selected:
            row = self.rows_by_iid.get(selected[0])
            if row is not None:
                self.on_row_open(row)
        return "break"


class DatabaseRelationViewerFrame(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        env_path_var: tk.StringVar | None = None,
        config_key: str = "visor_bbdd_relacional",
    ) -> None:
        super().__init__(parent, bg=COLORS["bg"])
        self.config_key = config_key
        self._config_data = self._load_config_data()
        self._loading_config = True
        self._save_config_job: str | None = None
        self._restore_requested = False
        self._restoring = False
        self.env_path_var = env_path_var or tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
        self.env: dict[str, Any] | None = None
        self.metadata: DatabaseMetadata | None = None
        self.visible_databases: list[str] = []
        self.external_columns: dict[tuple[str, str], list[ColumnInfo]] = {}
        self.external_primary_keys: dict[tuple[str, str], list[str]] = {}
        self._notified_external_schemas: set[str] = set()
        self.current_database = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecciona un .env y conecta.")
        self.table_filter_var = tk.StringVar()
        self.table_count_var = tk.StringVar(value="Tablas")
        self.results_title_var = tk.StringVar(value="Resultados")
        self.current_samples: list[DisplayedSample] = []
        self.worker_messages: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._table_select_after: str | None = None
        self._build_styles()
        self._build_ui()
        self.after(120, self._build_styles)
        self.after(350, self._build_styles)
        self.after(100, self._poll_worker_messages)
        self.bind("<Destroy>", self._on_destroy, add="+")
        self._loading_config = False
        self.after(250, self._restore_last_session)

    def _build_styles(self) -> None:
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Rel.TFrame", background=COLORS["bg"], borderwidth=0)
        style.configure(
            "Rel.Treeview",
            background=COLORS["input"],
            fieldbackground=COLORS["input"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border_soft"],
            lightcolor=COLORS["border_soft"],
            darkcolor=COLORS["border_soft"],
            rowheight=26,
            font=("Arial", 10),
        )
        style.configure(
            "Rel.Treeview.Heading",
            background=COLORS["panel_soft"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border_soft"],
            lightcolor=COLORS["border_soft"],
            darkcolor=COLORS["border_soft"],
            font=("Arial", 10, "bold"),
            borderwidth=1,
            relief=tk.RAISED,
        )
        style.map(
            "Rel.Treeview",
            background=[("selected", COLORS["accent_soft"])],
            foreground=[("selected", COLORS["text"])],
        )
        style.configure(
            "Rel.TCombobox",
            fieldbackground=COLORS["input"],
            background=COLORS["input"],
            foreground=COLORS["text"],
            arrowcolor=COLORS["muted"],
            bordercolor=COLORS["border_soft"],
            lightcolor=COLORS["border_soft"],
            darkcolor=COLORS["border_soft"],
            focuscolor=COLORS["border"],
            padding=(8, 4),
        )
        style.map(
            "Rel.TCombobox",
            fieldbackground=[("readonly", COLORS["input"]), ("!disabled", COLORS["input"])],
            background=[("readonly", COLORS["input"]), ("active", COLORS["panel_soft"])],
            foreground=[("readonly", COLORS["text"]), ("disabled", COLORS["muted_soft"])],
            arrowcolor=[("active", COLORS["text"]), ("!active", COLORS["muted"])],
        )

    def _button(self, parent: tk.Widget, text: str, command: Callable[[], None], *, variant: str = "secondary") -> tk.Widget:
        if variant == "primary":
            bg = COLORS["accent"]
            hover = COLORS["accent_hover"]
            fg = "#062014"
        else:
            bg = COLORS["panel_soft"]
            hover = COLORS["border"]
            fg = COLORS["text"]
        if FlatButton is not None:
            return FlatButton(
                parent,
                text=text,
                command=command,
                bg=bg,
                hover_bg=hover,
                fg=fg,
                padx=14,
                pady=7,
                font=("Arial", 11, "bold"),
            )
        return tk.Button(parent, text=text, command=command, bg=bg, fg=fg, relief=tk.FLAT, padx=14, pady=7)

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        top = tk.Frame(self, bg=COLORS["panel"], padx=16, pady=12, highlightthickness=1, highlightbackground=COLORS["border_soft"])
        top.grid(row=0, column=0, sticky="ew")
        top.grid_columnconfigure(1, weight=3)
        top.grid_columnconfigure(5, weight=2)

        tk.Label(top, text="ENV", bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="w")
        tk.Entry(
            top,
            textvariable=self.env_path_var,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=COLORS["border_soft"],
            highlightcolor=COLORS["accent"],
            font=("Arial", 11),
        ).grid(row=0, column=1, sticky="ew", padx=(8, 8), ipady=7)
        self._button(top, "Buscar", self._browse_env).grid(row=0, column=2, padx=(0, 8))
        self._button(top, "Conectar", self.connect_and_load_databases, variant="primary").grid(row=0, column=3, padx=(0, 18))
        tk.Label(top, text="BBDD", bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 10, "bold")).grid(row=0, column=4, sticky="e")
        self.database_combo = ttk.Combobox(top, textvariable=self.current_database, state="readonly", width=28, style="Rel.TCombobox")
        self.database_combo.grid(row=0, column=5, sticky="ew", padx=(8, 8), ipady=3)
        self.database_combo.bind("<<ComboboxSelected>>", lambda _event: self.load_selected_database())
        self._button(top, "Cargar tablas", self.load_selected_database).grid(row=0, column=6)

        console = tk.Frame(self, bg=COLORS["panel"], padx=16, pady=12, highlightthickness=1, highlightbackground=COLORS["border_soft"])
        console.grid(row=1, column=0, sticky="ew", pady=(10, 10))
        console.grid_columnconfigure(0, weight=1)
        console_header = tk.Frame(console, bg=COLORS["panel"])
        console_header.grid(row=0, column=0, columnspan=2, sticky="ew")
        console_header.grid_columnconfigure(0, weight=1)
        tk.Label(console_header, text="Consola SQL", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 12, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tk.Label(
            console_header,
            text="solo lectura",
            bg=COLORS["accent_soft"],
            fg=COLORS["accent_hover"],
            font=("Arial", 10, "bold"),
            padx=10,
            pady=3,
        ).grid(row=0, column=1, sticky="e")
        sql_box = tk.Frame(console, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        sql_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        sql_box.grid_columnconfigure(0, weight=1)
        self.sql_text = tk.Text(
            sql_box,
            height=3,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            bd=0,
            padx=10,
            pady=8,
            font=("Menlo", 12),
            wrap=tk.WORD,
        )
        sql_scroll = ttk.Scrollbar(sql_box, orient=tk.VERTICAL, command=self.sql_text.yview)
        self.sql_text.configure(yscrollcommand=sql_scroll.set)
        self.sql_text.grid(row=0, column=0, sticky="ew")
        sql_scroll.grid(row=0, column=1, sticky="ns")
        saved_sql = str(self._config_data.get("sql_text") or "SELECT * FROM tabla LIMIT 50")
        self.sql_text.insert("1.0", saved_sql)
        self.sql_text.bind("<KeyRelease>", lambda _event: self._notify_config_changed())
        console_actions = tk.Frame(console, bg=COLORS["panel"])
        console_actions.grid(row=1, column=1, sticky="ns", padx=(12, 0), pady=(8, 0))
        console_actions.grid_columnconfigure(0, weight=1)
        console_actions.grid_rowconfigure(0, weight=1)
        console_actions.grid_rowconfigure(1, weight=1)
        self._button(console_actions, "Ejecutar SQL", self.execute_sql_query, variant="primary").grid(
            row=0, column=0, sticky="nsew", pady=(0, 6)
        )
        self._button(console_actions, "Copiar muestras", self.copy_current_samples).grid(
            row=1, column=0, sticky="nsew"
        )

        body = tk.PanedWindow(self, orient=tk.HORIZONTAL, bg=COLORS["bg"], bd=0, sashwidth=6, showhandle=False, relief=tk.FLAT)
        body.grid(row=2, column=0, sticky="nsew")

        left = tk.Frame(body, bg=COLORS["panel"], padx=14, pady=14, highlightthickness=1, highlightbackground=COLORS["border_soft"])
        left.grid_rowconfigure(2, weight=1)
        left.grid_columnconfigure(0, weight=1)
        tk.Label(left, textvariable=self.table_count_var, bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 13, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tk.Entry(
            left,
            textvariable=self.table_filter_var,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=COLORS["border_soft"],
            highlightcolor=COLORS["accent"],
            font=("Arial", 11),
        ).grid(row=1, column=0, sticky="ew", pady=(10, 10), ipady=7)
        list_box = tk.Frame(left, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        list_box.grid(row=2, column=0, sticky="nsew")
        list_box.grid_columnconfigure(0, weight=1)
        list_box.grid_rowconfigure(0, weight=1)
        self.table_list = tk.Listbox(
            list_box,
            bg=COLORS["input"],
            fg=COLORS["text"],
            selectbackground=COLORS["accent_soft"],
            selectforeground=COLORS["text"],
            activestyle="none",
            relief=tk.FLAT,
            bd=0,
            highlightthickness=0,
            exportselection=False,
            font=("Arial", 11),
        )
        table_scroll = ttk.Scrollbar(list_box, orient=tk.VERTICAL, command=self.table_list.yview)
        self.table_list.configure(yscrollcommand=table_scroll.set)
        self.table_list.grid(row=0, column=0, sticky="nsew", padx=(0, 2), pady=2)
        table_scroll.grid(row=0, column=1, sticky="ns")
        saved_filter = str(self._config_data.get("table_filter") or "")
        if saved_filter:
            self.table_filter_var.set(saved_filter)
        self.table_filter_var.trace_add("write", self._on_table_filter_changed)
        self.table_list.bind("<<ListboxSelect>>", self._schedule_table_open)
        body.add(left, minsize=260, width=330)

        right = tk.Frame(body, bg=COLORS["bg"])
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)
        result_header = tk.Frame(right, bg=COLORS["bg"])
        result_header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        result_header.grid_columnconfigure(0, weight=1)
        tk.Label(result_header, textvariable=self.results_title_var, bg=COLORS["bg"], fg=COLORS["text"], font=("Arial", 15, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tk.Label(result_header, text="muestras y relaciones", bg=COLORS["bg"], fg=COLORS["muted"], font=("Arial", 10)).grid(
            row=0, column=1, sticky="e"
        )
        self.results = ScrollableFrame(right)
        self.results.grid(row=1, column=0, sticky="nsew")
        body.add(right, minsize=520)

        self._empty_results("Sin tabla seleccionada", "La muestra de datos aparecerá aquí.")

        status = tk.Label(
            self,
            textvariable=self.status_var,
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            anchor="w",
            padx=12,
            pady=7,
            highlightthickness=1,
            highlightbackground=COLORS["border_soft"],
        )
        status.grid(row=3, column=0, sticky="ew", pady=(10, 0))

    def _load_config_data(self) -> dict[str, Any]:
        if get_view_config is None:
            return {}
        return get_view_config(self.config_key)

    def _export_config_data(self) -> dict[str, Any]:
        try:
            sql_text = self.sql_text.get("1.0", tk.END).rstrip("\n") if hasattr(self, "sql_text") else ""
        except tk.TclError:
            sql_text = str(self._config_data.get("sql_text") or "")
        return {
            "database": self.current_database.get().strip(),
            "table_filter": self.table_filter_var.get(),
            "sql_text": sql_text,
            "last_table": str(self._config_data.get("last_table") or ""),
            "last_action": str(self._config_data.get("last_action") or ""),
        }

    def _save_config_now(self) -> None:
        self._save_config_job = None
        if set_view_config is None:
            return
        self._config_data.update(self._export_config_data())
        set_view_config(self.config_key, self._config_data)

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
            self._save_config_job = None
        self._save_config_now()

    def _notify_config_changed(self) -> None:
        if self._loading_config:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
        self._save_config_job = self.after(350, self._save_config_now)

    def _remember_last_action(self, action: str, table: str = "") -> None:
        self._config_data["last_action"] = action
        if table:
            self._config_data["last_table"] = table
        self._notify_config_changed()

    def _on_table_filter_changed(self, *_args: object) -> None:
        self._refresh_table_list()
        self._notify_config_changed()

    def _restore_last_session(self) -> None:
        if self._restore_requested:
            return
        env_path = self.env_path_var.get().strip()
        if not env_path:
            return
        if not str(self._config_data.get("database") or "").strip() and not str(self._config_data.get("last_action") or "").strip():
            return
        self._restore_requested = True
        self._restoring = True
        self.connect_and_load_databases(restore_after=True)

    def _restore_after_metadata_loaded(self) -> None:
        self._restoring = False
        if self.metadata is None:
            return
        last_action = str(self._config_data.get("last_action") or "").strip()
        last_table = str(self._config_data.get("last_table") or "").strip()
        if last_action == "sql":
            try:
                validate_read_only_sql(self.sql_text.get("1.0", tk.END))
            except Exception:
                return
            self.execute_sql_query()
            return
        if last_table and last_table in self.metadata.tables:
            self._select_table_in_list(last_table)
            self.load_table_context(last_table)

    def _select_table_in_list(self, table: str) -> None:
        for index in range(self.table_list.size()):
            if self.table_list.get(index) == table:
                self.table_list.selection_clear(0, tk.END)
                self.table_list.selection_set(index)
                self.table_list.see(index)
                return

    def _browse_env(self) -> None:
        path = filedialog.askopenfilename(title="Seleccionar .env", filetypes=(("Env", ".env*"), ("Todos", "*.*")))
        if path:
            self.env_path_var.set(path)
            self._notify_config_changed()

    def _set_status(self, text: str) -> None:
        self.status_var.set(text)
        self.update_idletasks()

    def _run_worker(self, label: str, work: Callable[[], Any], done: Callable[[Any], None]) -> None:
        self._set_status(label)

        def target() -> None:
            try:
                self.worker_messages.put(("ok", (done, work())))
            except Exception as exc:
                self.worker_messages.put(("error", exc))

        threading.Thread(target=target, daemon=True).start()

    def _poll_worker_messages(self) -> None:
        try:
            while True:
                kind, payload = self.worker_messages.get_nowait()
                if kind == "ok":
                    done, result = payload
                    done(result)
                else:
                    self._set_status(f"Error: {payload}")
                    messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        self.after(120, self._poll_worker_messages)

    def connect_and_load_databases(self, restore_after: bool = False) -> None:
        def work() -> tuple[dict[str, Any], list[str]]:
            env = load_connection_env(self.env_path_var.get().strip())
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(env)
                with conn.cursor() as cursor:
                    cursor.execute("SHOW DATABASES")
                    rows = cursor.fetchall()
                databases = sorted(str(next(iter(row.values()))) for row in rows if row and next(iter(row.values()), ""))
                return env, [db for db in databases if IDENT_RE.fullmatch(db)]
            finally:
                close_connection(conn, temp_pem)

        def done(result: tuple[dict[str, Any], list[str]]) -> None:
            env, databases = result
            self.env = env
            self.visible_databases = databases
            self.database_combo["values"] = databases
            saved_database = str(self._config_data.get("database") or "").strip()
            preferred = saved_database or str(env.get("AZURE_MYSQL_DATABASE_HS_IS") or env.get("AZURE_MYSQL_DATABASE") or "").strip()
            if preferred in databases:
                self.current_database.set(preferred)
                self.load_selected_database(restore_after=restore_after)
            elif databases:
                self.current_database.set(databases[0])
                self._set_status(f"Conexion correcta. {len(databases)} bases disponibles.")
                self._notify_config_changed()
            else:
                self._set_status("Conexion correcta, pero no hay bases visibles.")

        self._run_worker("Conectando a MySQL...", work, done)

    def load_selected_database(self, restore_after: bool = False) -> None:
        if self.env is None:
            try:
                self.env = load_connection_env(self.env_path_var.get().strip())
            except Exception as exc:
                messagebox.showerror("Error", str(exc))
                return
        schema = self.current_database.get().strip()
        if not schema:
            messagebox.showwarning("BBDD", "Selecciona una base de datos.")
            return
        schema = validate_identifier(schema, "Base de datos")

        def work() -> DatabaseMetadata:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(self.env or {}, schema)
                return self._fetch_metadata(conn, schema)
            finally:
                close_connection(conn, temp_pem)

        def done(metadata: DatabaseMetadata) -> None:
            self.metadata = metadata
            self.external_columns = {}
            self.external_primary_keys = {}
            self._notified_external_schemas = set()
            self._refresh_table_list()
            self._clear_results()
            self.results_title_var.set("Resultados")
            self._empty_results("Sin tabla seleccionada", "La muestra de datos aparecerá aquí.")
            self._set_status(f"{schema}: {len(metadata.tables)} tablas cargadas. Pulsa una tabla para ver muestra y relaciones.")
            if not restore_after:
                self._config_data["last_action"] = "database"
                self._config_data["last_table"] = ""
            self._notify_config_changed()
            if restore_after:
                self.after(100, self._restore_after_metadata_loaded)

        self._run_worker(f"Cargando tablas de {schema}...", work, done)

    def _fetch_metadata(self, conn: pymysql.connections.Connection, schema: str) -> DatabaseMetadata:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT TABLE_NAME
                FROM information_schema.TABLES
                WHERE TABLE_SCHEMA = %s AND TABLE_TYPE = 'BASE TABLE'
                ORDER BY TABLE_NAME
                """,
                (schema,),
            )
            tables = [str(row["TABLE_NAME"]) for row in cursor.fetchall()]

            cursor.execute(
                """
                SELECT TABLE_NAME, COLUMN_NAME, DATA_TYPE
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                ORDER BY TABLE_NAME, ORDINAL_POSITION
                """,
                (schema,),
            )
            columns: dict[str, list[ColumnInfo]] = {}
            for row in cursor.fetchall():
                columns.setdefault(str(row["TABLE_NAME"]), []).append(
                    ColumnInfo(str(row["COLUMN_NAME"]), str(row["DATA_TYPE"]))
                )

            cursor.execute(
                """
                SELECT TABLE_NAME, COLUMN_NAME
                FROM information_schema.KEY_COLUMN_USAGE
                WHERE TABLE_SCHEMA = %s AND CONSTRAINT_NAME = 'PRIMARY'
                ORDER BY TABLE_NAME, ORDINAL_POSITION
                """,
                (schema,),
            )
            primary_keys: dict[str, list[str]] = {}
            for row in cursor.fetchall():
                primary_keys.setdefault(str(row["TABLE_NAME"]), []).append(str(row["COLUMN_NAME"]))

            cursor.execute(
                """
                SELECT
                    TABLE_SCHEMA,
                    TABLE_NAME,
                    COLUMN_NAME,
                    REFERENCED_TABLE_SCHEMA,
                    REFERENCED_TABLE_NAME,
                    REFERENCED_COLUMN_NAME
                FROM information_schema.KEY_COLUMN_USAGE
                WHERE (TABLE_SCHEMA = %s OR REFERENCED_TABLE_SCHEMA = %s)
                  AND REFERENCED_TABLE_NAME IS NOT NULL
                  AND REFERENCED_TABLE_SCHEMA IS NOT NULL
                  AND REFERENCED_COLUMN_NAME IS NOT NULL
                ORDER BY TABLE_NAME, COLUMN_NAME
                """,
                (schema, schema),
            )
            foreign_keys = [
                ForeignKey(
                    str(row["TABLE_SCHEMA"]),
                    str(row["TABLE_NAME"]),
                    str(row["COLUMN_NAME"]),
                    str(row["REFERENCED_TABLE_SCHEMA"]),
                    str(row["REFERENCED_TABLE_NAME"]),
                    str(row["REFERENCED_COLUMN_NAME"]),
                )
                for row in cursor.fetchall()
            ]

            cursor.execute(
                """
                SELECT
                    TRIGGER_SCHEMA,
                    TRIGGER_NAME,
                    EVENT_OBJECT_SCHEMA,
                    EVENT_OBJECT_TABLE,
                    ACTION_STATEMENT,
                    ACTION_TIMING,
                    EVENT_MANIPULATION
                FROM information_schema.TRIGGERS
                WHERE EVENT_OBJECT_SCHEMA = %s
                ORDER BY EVENT_OBJECT_TABLE, TRIGGER_NAME
                """,
                (schema,),
            )
            trigger_links: list[TriggerLink] = []
            for row in cursor.fetchall():
                trigger_links.extend(
                    extract_trigger_links(
                        default_schema=schema,
                        trigger_schema=str(row["TRIGGER_SCHEMA"]),
                        trigger_name=str(row["TRIGGER_NAME"]),
                        source_schema=str(row["EVENT_OBJECT_SCHEMA"]),
                        source_table=str(row["EVENT_OBJECT_TABLE"]),
                        action_statement=str(row.get("ACTION_STATEMENT") or ""),
                        action_timing=str(row.get("ACTION_TIMING") or ""),
                        event_manipulation=str(row.get("EVENT_MANIPULATION") or ""),
                        known_columns=columns,
                    )
                )

        return DatabaseMetadata(
            tables=tables,
            columns=columns,
            primary_keys=primary_keys,
            foreign_keys=foreign_keys,
            trigger_links=trigger_links,
        )

    def _refresh_table_list(self) -> None:
        self.table_list.delete(0, tk.END)
        if self.metadata is None:
            self.table_count_var.set("Tablas")
            return
        needle = self.table_filter_var.get().strip().lower()
        visible = 0
        for table in self.metadata.tables:
            if not needle or needle in table.lower():
                self.table_list.insert(tk.END, table)
                visible += 1
        total = len(self.metadata.tables)
        self.table_count_var.set(f"Tablas ({visible}/{total})" if needle else f"Tablas ({total})")

    def _schedule_table_open(self, _event: tk.Event) -> None:
        if self._table_select_after is not None:
            self.after_cancel(self._table_select_after)
        self._table_select_after = self.after(180, self.open_selected_table)

    def open_selected_table(self) -> None:
        self._table_select_after = None
        selected = self.table_list.curselection()
        if not selected:
            return
        table = str(self.table_list.get(selected[0]))
        self.load_table_context(table)

    def related_tables_for(self, table: str, schema: str | None = None) -> list[RelatedTable]:
        if self.metadata is None:
            return []
        current_schema = validate_identifier(schema or self.current_database.get(), "Base de datos")
        related: dict[tuple[str, str, str, str, str], RelatedTable] = {}
        trigger_points: dict[tuple[str, str], list[RelationPoint]] = {}
        trigger_point_seen: set[tuple[str, str, str, str, str]] = set()
        for fk in self.metadata.foreign_keys:
            if fk.table_schema == current_schema and fk.table == table:
                related[(fk.referenced_schema, fk.referenced_table, fk.column, fk.referenced_column, "FK")] = RelatedTable(
                    fk.referenced_schema,
                    fk.referenced_table,
                    fk.column,
                    fk.referenced_column,
                    "FK",
                    (RelationPoint(fk.column, fk.referenced_column, "FK"),),
                )
            elif fk.referenced_schema == current_schema and fk.referenced_table == table:
                related[(fk.table_schema, fk.table, fk.referenced_column, fk.column, "FK inversa")] = RelatedTable(
                    fk.table_schema,
                    fk.table,
                    fk.referenced_column,
                    fk.column,
                    "FK inversa",
                    (RelationPoint(fk.referenced_column, fk.column, "FK inversa"),),
                )
        for link in self.metadata.trigger_links:
            if link.source_schema != current_schema or link.source_table != table:
                continue
            trigger_label = f"Trigger {link.trigger_name}"
            if link.action_timing or link.event_manipulation:
                trigger_label += f" ({' '.join(part for part in (link.action_timing, link.event_manipulation) if part)})"
            point_key = (link.target_schema, link.target_table, link.source_column, link.target_column, trigger_label)
            if point_key in trigger_point_seen:
                continue
            trigger_point_seen.add(point_key)
            trigger_points.setdefault((link.target_schema, link.target_table), []).append(
                RelationPoint(link.source_column, link.target_column, trigger_label)
            )
        for (target_schema, target_table), points in trigger_points.items():
            first_point = points[0]
            related[(target_schema, target_table, "", "", "Trigger")] = RelatedTable(
                target_schema,
                target_table,
                first_point.selected_column,
                first_point.related_column,
                "Trigger",
                tuple(points),
            )

        values = list(related.values())
        values.sort(
            key=lambda item: (
                0 if item.kind.startswith("FK") else 1,
                item.schema.lower(),
                item.table.lower(),
                item.related_column.lower(),
            )
        )
        return values[:MAX_RELATED_TABLES]

    def record_related_tables_for(self, schema: str, table: str, row: dict[str, Any]) -> list[RelatedTable]:
        candidates = self.related_tables_for(table, schema)
        useful: list[RelatedTable] = []
        seen: set[tuple[str, str, tuple[tuple[str, str, str], ...]]] = set()
        for relation in candidates:
            points = tuple(
                point
                for point in relation.join_points()
                if point.selected_column and point.related_column and row.get(point.selected_column) not in (None, "")
            )
            if not points:
                continue
            key = (
                relation.schema,
                relation.table,
                tuple((point.selected_column, point.related_column, point.kind) for point in points),
            )
            if key in seen:
                continue
            seen.add(key)
            useful.append(relation)
        return useful[:MAX_RELATED_TABLES]

    def _display_table_title(self, schema: str, table: str) -> str:
        current_schema = self.current_database.get().strip()
        return table if schema == current_schema else f"{schema}.{table}"

    def _relation_caption_prefix(self, relation: RelatedTable, target: str) -> str:
        points = relation.join_points()
        if not points:
            return f"{relation.kind}: afecta a {target}"
        return "; ".join(
            f"{point.kind}: {point.selected_column} -> {target}.{point.related_column}"
            for point in points
        )

    def _table_exists(self, conn: pymysql.connections.Connection, schema: str, table: str) -> bool:
        sql = """
            SELECT COUNT(*) AS cnt
            FROM information_schema.TABLES
            WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND TABLE_TYPE = 'BASE TABLE'
        """
        with conn.cursor() as cursor:
            cursor.execute(sql, (schema, table))
            row = cursor.fetchone()
        return bool(row and int(row.get("cnt", 0)) > 0)

    def _resolve_existing_schema(self, conn: pymysql.connections.Connection, preferred_schema: str, table: str) -> str:
        if self._table_exists(conn, preferred_schema, table):
            return preferred_schema
        for candidate in self.visible_databases:
            if candidate == preferred_schema:
                continue
            if self._table_exists(conn, candidate, table):
                return candidate
        return preferred_schema

    def _fetch_table_columns(self, conn: pymysql.connections.Connection, schema: str, table: str) -> list[ColumnInfo]:
        sql = """
            SELECT COLUMN_NAME, DATA_TYPE
            FROM information_schema.COLUMNS
            WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
            ORDER BY ORDINAL_POSITION
        """
        with conn.cursor() as cursor:
            cursor.execute(sql, (schema, table))
            rows = cursor.fetchall()
        return [ColumnInfo(str(row["COLUMN_NAME"]), str(row["DATA_TYPE"])) for row in rows]

    def _fetch_table_primary_keys(self, conn: pymysql.connections.Connection, schema: str, table: str) -> list[str]:
        sql = """
            SELECT COLUMN_NAME
            FROM information_schema.KEY_COLUMN_USAGE
            WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND CONSTRAINT_NAME = 'PRIMARY'
            ORDER BY ORDINAL_POSITION
        """
        with conn.cursor() as cursor:
            cursor.execute(sql, (schema, table))
            rows = cursor.fetchall()
        return [str(row["COLUMN_NAME"]) for row in rows]

    def _ensure_table_metadata(self, conn: pymysql.connections.Connection, schema: str, table: str) -> None:
        current_schema = self.current_database.get().strip()
        if schema == current_schema:
            return
        key = (schema, table)
        if key not in self.external_columns:
            self.external_columns[key] = self._fetch_table_columns(conn, schema, table)
        if key not in self.external_primary_keys:
            self.external_primary_keys[key] = self._fetch_table_primary_keys(conn, schema, table)

    def _columns_for(self, schema: str, table: str) -> list[ColumnInfo]:
        current_schema = self.current_database.get().strip()
        if schema == current_schema and self.metadata is not None:
            return self.metadata.columns.get(table, [])
        return self.external_columns.get((schema, table), [])

    def _primary_keys_for(self, schema: str, table: str) -> list[str]:
        current_schema = self.current_database.get().strip()
        if schema == current_schema and self.metadata is not None:
            return self.metadata.primary_keys.get(table, [])
        return self.external_primary_keys.get((schema, table), [])

    def load_table_context(self, table: str) -> None:
        schema = validate_identifier(self.current_database.get(), "Base de datos")
        table = validate_identifier(table, "Tabla")
        related = self.related_tables_for(table, schema)

        def work() -> list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]]:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(self.env or {}, schema)
                previews: list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]] = []
                columns, rows, total = self._fetch_sample_rows(conn, schema, table)
                previews.append((schema, table, columns, rows, f"{len(rows)} de {total}", None))
                for relation in related:
                    relation_schema = self._resolve_existing_schema(conn, relation.schema, relation.table)
                    columns, rows, total = self._fetch_sample_rows(conn, relation_schema, relation.table)
                    target = self._display_table_title(relation_schema, relation.table)
                    caption = f"{self._relation_caption_prefix(relation, target)}; {len(rows)} de {total}"
                    previews.append((relation_schema, relation.table, columns, rows, caption, relation))
                return previews
            finally:
                close_connection(conn, temp_pem)

        def done(previews: list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]]) -> None:
            self._render_previews(table, previews)
            self._remember_last_action("table", table)
            self._set_status(f"{table}: muestra de 50 filas y {max(0, len(previews) - 1)} tablas relacionadas.")

        self._run_worker(f"Cargando muestra de {table}...", work, done)

    def _fetch_sample_rows(
        self,
        conn: pymysql.connections.Connection,
        schema: str,
        table: str,
        limit: int | None = DEFAULT_SAMPLE_LIMIT,
        search_text: str = "",
    ) -> tuple[list[str], list[dict[str, Any]], int]:
        metadata = self.metadata
        if metadata is None:
            return [], [], 0
        self._ensure_table_metadata(conn, schema, table)
        cols = self._columns_for(schema, table)
        col_names = [col.name for col in cols]
        if not col_names:
            return [], [], 0
        select_sql = self._select_sql(schema, table, cols)
        order_cols = self._primary_keys_for(schema, table)
        where_sql, params = self._build_text_search_where(cols, search_text)
        total = self._fetch_count(conn, schema, table, where_sql, tuple(params))
        offset = random.randint(0, max(0, total - limit)) if limit is not None and not where_sql and total > limit else 0
        sql = f"{select_sql} FROM {q_table(schema, table)}"
        if where_sql:
            sql += f" WHERE {where_sql}"
        if order_cols:
            sql += " ORDER BY " + ", ".join(q_ident(col) for col in order_cols)
        query_params: list[Any] = list(params)
        if limit is not None:
            sql += " LIMIT %s OFFSET %s"
            query_params.extend([limit, offset])
        with conn.cursor() as cursor:
            cursor.execute(sql, tuple(query_params))
            rows = list(cursor.fetchall())
        return col_names, rows, total

    def _fetch_count(self, conn: pymysql.connections.Connection, schema: str, table: str, where_sql: str = "", params: tuple[Any, ...] = ()) -> int:
        sql = f"SELECT COUNT(*) AS cnt FROM {q_table(schema, table)}"
        if where_sql:
            sql += f" WHERE {where_sql}"
        with conn.cursor() as cursor:
            cursor.execute(sql, params)
            row = cursor.fetchone()
        return int(row.get("cnt", 0)) if row else 0

    def _build_text_search_where(self, cols: list[ColumnInfo], search_text: str) -> tuple[str, list[Any]]:
        text = search_text.strip()
        if not text:
            return "", []
        escaped = text.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
        like_value = f"%{escaped}%"
        predicates: list[str] = []
        params: list[Any] = []
        for col in cols:
            quoted = q_ident(col.name)
            lower_type = col.data_type.strip().lower()
            if lower_type in BINARY_SAMPLE_TYPES:
                continue
            if is_spatial_column(col):
                predicates.append(f"ST_AsText({quoted}) LIKE %s ESCAPE '\\\\'")
            else:
                predicates.append(f"CAST({quoted} AS CHAR) LIKE %s ESCAPE '\\\\'")
            params.append(like_value)
        if not predicates:
            return "1 = 0", []
        return "(" + " OR ".join(predicates) + ")", params

    def _select_sql(self, schema: str, table: str, cols: list[ColumnInfo]) -> str:
        parts: list[str] = []
        for col in cols:
            quoted = q_ident(col.name)
            if is_spatial_column(col):
                parts.append(f"CASE WHEN {quoted} IS NULL THEN NULL ELSE ST_AsText({quoted}) END AS {quoted}")
            else:
                parts.append(quoted)
        return "SELECT " + ", ".join(parts)

    def _render_previews(
        self,
        focus_table: str,
        previews: list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]],
    ) -> None:
        self.results_title_var.set(f"Resultados - {focus_table}")
        self.current_samples = [
            DisplayedSample(
                title=self._display_table_title(schema, table),
                columns=columns,
                rows=rows,
                caption=caption,
                table_name=table,
                schema_name=schema,
            )
            for schema, table, columns, rows, caption, _relation in previews
        ]
        self._render_current_samples(focus_table)

    def _render_current_samples(
        self,
        focus_table: str | None = None,
        focus_search: tuple[str, str] | None = None,
    ) -> None:
        self._clear_results(clear_samples=False)
        if focus_table:
            self.results_title_var.set(f"Resultados - {focus_table}")
        for sample in self.current_samples:
            schema = sample.schema_name or self.current_database.get().strip()
            table = sample.table_name or sample.title
            preview = TablePreview(
                self.results.content,
                title=sample.title,
                columns=sample.columns,
                rows=sample.rows,
                caption=sample.caption,
                search_text=sample.search_text,
                on_row_open=lambda row, schema=schema, table=table: self.load_record_context(schema, table, row),
                on_load_all=lambda schema=schema, table=table: self.reload_table_sample(schema, table, load_all=True),
                on_search=lambda text, schema=schema, table=table: self.reload_table_sample(schema, table, search_text=text),
                on_mousewheel=self.results._on_mousewheel,
                on_mousewheel_up=self.results._on_mousewheel_up,
                on_mousewheel_down=self.results._on_mousewheel_down,
                on_tree_activate=self.results.activate_wheel_tree,
                on_background_click=self.results.deactivate_wheel_tree,
            )
            preview.pack(fill=tk.X, padx=2, pady=(0, 10))
            if focus_search == (schema, table) and preview.search_entry is not None:
                self.after_idle(lambda entry=preview.search_entry: (entry.focus_set(), entry.icursor(tk.END)))
        if not self.current_samples:
            self._empty_results(focus_table or "Resultados", "Sin datos para mostrar.")
        self._show_external_schema_notice()

    def reload_table_sample(
        self,
        schema: str,
        table: str,
        *,
        load_all: bool | None = None,
        search_text: str | None = None,
    ) -> None:
        schema = validate_identifier(schema, "Base de datos")
        table = validate_identifier(table, "Tabla")
        existing = next(
            (
                sample
                for sample in self.current_samples
                if sample.schema_name == schema and sample.table_name == table
            ),
            None,
        )
        next_load_all = bool(load_all) if load_all is not None else bool(existing.load_all if existing else False)
        next_search_text = search_text if search_text is not None else str(existing.search_text if existing else "")
        limit = None if next_load_all else DEFAULT_SAMPLE_LIMIT

        def work() -> tuple[list[str], list[dict[str, Any]], int]:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(self.env or {}, schema)
                return self._fetch_sample_rows(conn, schema, table, limit=limit, search_text=next_search_text)
            finally:
                close_connection(conn, temp_pem)

        def done(result: tuple[list[str], list[dict[str, Any]], int]) -> None:
            columns, rows, total = result
            caption = self._sample_caption(len(rows), total, next_load_all, next_search_text)
            replacement = DisplayedSample(
                title=self._display_table_title(schema, table),
                columns=columns,
                rows=rows,
                caption=caption,
                table_name=table,
                schema_name=schema,
                load_all=next_load_all,
                search_text=next_search_text,
            )
            replaced = False
            for index, sample in enumerate(self.current_samples):
                if sample.schema_name == schema and sample.table_name == table:
                    self.current_samples[index] = replacement
                    replaced = True
                    break
            if not replaced:
                self.current_samples.append(replacement)
            focus_search = (schema, table) if search_text is not None else None
            self._render_current_samples(table, focus_search=focus_search)
            self._set_status(f"{self._display_table_title(schema, table)}: {len(rows)} de {total} registros cargados.")

        action = "Cargando todos los registros" if next_load_all else "Filtrando registros"
        self._run_worker(f"{action} de {self._display_table_title(schema, table)}...", work, done)

    def _sample_caption(self, row_count: int, total: int, load_all: bool, search_text: str = "") -> str:
        if search_text.strip():
            suffix = " (todas)" if load_all else ""
            return f"{row_count} de {total} filtrados por {search_text.strip()!r}{suffix}"
        return f"{row_count} de {total} (todas)" if load_all else f"{row_count} de {total}"

    def _show_external_schema_notice(self) -> None:
        current_schema = self.current_database.get().strip()
        external_schemas = sorted(
            {
                str(sample.schema_name)
                for sample in self.current_samples
                if sample.schema_name and sample.schema_name != current_schema
            }
        )
        new_schemas = [schema for schema in external_schemas if schema not in self._notified_external_schemas]
        if not new_schemas:
            return
        self._notified_external_schemas.update(new_schemas)
        messagebox.showinfo(
            "Tablas relacionadas en otra BBDD",
            "Se han recogido tablas relacionadas de: " + ", ".join(new_schemas),
        )

    def _sql_result_source(self, clean_sql: str, result_columns: list[str]) -> tuple[str, str] | None:
        if self.metadata is None:
            return None
        default_schema = self.current_database.get().strip()
        if not default_schema:
            return None
        source = infer_direct_select_source(clean_sql, default_schema)
        if source is None:
            return None
        schema, table = source
        if schema == default_schema:
            if table not in self.metadata.tables:
                return None
            table_columns = {col.name for col in self.metadata.columns.get(table, [])}
            if table_columns and not any(column in table_columns for column in result_columns):
                return None
        return schema, table

    def load_record_context(self, schema: str, table: str, row: dict[str, Any]) -> None:
        schema = validate_identifier(schema, "Base de datos")
        table = validate_identifier(table, "Tabla")
        related = self.record_related_tables_for(schema, table, row)

        def work() -> list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]]:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(self.env or {}, schema)
                previews: list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]] = []
                cols, rows = self._fetch_exact_or_matching_rows(conn, schema, table, row, table)
                previews.append((schema, table, cols, rows, f"registro seleccionado; {len(rows)} filas", None))
                grouped: dict[tuple[str, str], list[tuple[RelatedTable, RelationPoint, Any]]] = {}
                for relation in related:
                    relation_schema = self._resolve_existing_schema(conn, relation.schema, relation.table)
                    for point in relation.join_points():
                        selected_value = row.get(point.selected_column)
                        if selected_value is None or selected_value == "":
                            continue
                        grouped.setdefault((relation_schema, relation.table), []).append((relation, point, selected_value))
                for (relation_schema, relation_table), relation_values in grouped.items():
                    cols, rows, total = self._fetch_related_rows_grouped(
                        conn, relation_schema, relation_table, relation_values
                    )
                    caption_parts = [
                        f"{point.kind}: {point.related_column} = {display_value(value, 60)}"
                        for _relation, point, value in relation_values
                        if point.related_column
                    ]
                    caption = "; ".join(caption_parts) + f"; {len(rows)} de {total}" if caption_parts else f"{len(rows)} de {total}"
                    previews.append((relation_schema, relation_table, cols, rows, caption, relation_values[0][0]))
                return previews
            finally:
                close_connection(conn, temp_pem)

        def done(previews: list[tuple[str, str, list[str], list[dict[str, Any]], str, RelatedTable | None]]) -> None:
            self._render_previews(table, previews)
            self._remember_last_action("table", table)
            self._set_status(f"{table}: vista filtrada por registro seleccionado.")

        self._run_worker(f"Cargando relaciones del registro en {table}...", work, done)

    def copy_current_samples(self) -> None:
        if not self.current_samples:
            messagebox.showinfo("Copiar muestras", "No hay muestras de tablas para copiar.")
            return
        text = self._build_samples_clipboard_text()
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()
        rows_count = sum(len(sample.rows) for sample in self.current_samples)
        self._set_status(f"Copiadas {len(self.current_samples)} muestras con {rows_count} filas al portapapeles.")

    def _build_samples_clipboard_text(self) -> str:
        database = self.current_database.get().strip() or "-"
        lines: list[str] = []
        for sample in self.current_samples:
            sample_schema = sample.schema_name or database
            table_label = f"{sample_schema}.{sample.table_name}" if sample.table_name else sample.title
            lines.append(f"## {table_label}")
            if sample.caption:
                lines.append(f"Muestra\t{self._clipboard_cell(sample.caption)}")
            self._append_table_key_metadata(lines, sample.schema_name, sample.table_name)
            if sample.columns:
                lines.append("\t".join(self._clipboard_cell(col) for col in sample.columns))
                if sample.rows:
                    for row in sample.rows:
                        lines.append(
                            "\t".join(
                                self._clipboard_cell(self._clipboard_value(sample.schema_name, sample.table_name, col, row.get(col)))
                                for col in sample.columns
                            )
                        )
                else:
                    lines.append("(sin filas)")
            else:
                lines.append("(sin columnas)")
            lines.append("")
        return "\n".join(lines).rstrip() + "\n"

    def _append_table_key_metadata(self, lines: list[str], schema_name: str | None, table_name: str | None) -> None:
        if not schema_name or not table_name or self.metadata is None:
            return
        if not self._columns_for(schema_name, table_name):
            return
        primary_keys = self._primary_keys_for(schema_name, table_name)
        lines.append(f"Clave primaria\t{', '.join(primary_keys) if primary_keys else '-'}")

        outgoing = [fk for fk in self.metadata.foreign_keys if fk.table_schema == schema_name and fk.table == table_name]
        lines.append("Claves foraneas")
        if outgoing:
            for fk in outgoing:
                lines.append(f"-\t{fk.column} -> {fk.referenced_schema}.{fk.referenced_table}.{fk.referenced_column}")
        else:
            lines.append("-\t-")

        incoming = [
            fk for fk in self.metadata.foreign_keys if fk.referenced_schema == schema_name and fk.referenced_table == table_name
        ]
        if incoming:
            lines.append("Referenciada por")
            for fk in incoming:
                lines.append(f"-\t{fk.table_schema}.{fk.table}.{fk.column} -> {schema_name}.{table_name}.{fk.referenced_column}")

        outgoing_columns = {fk.column for fk in outgoing}
        primary_key_set = set(primary_keys)
        columns = self._columns_for(schema_name, table_name)
        if columns:
            lines.append("Columnas")
            for col in columns:
                flags: list[str] = []
                if col.name in primary_key_set:
                    flags.append("PK")
                if col.name in outgoing_columns:
                    flags.append("FK")
                if is_opaque_sample_column(col):
                    flags.append("opaca=?")
                suffix = f" [{', '.join(flags)}]" if flags else ""
                lines.append(f"-\t{col.name}\t{col.data_type}{suffix}")

    def _clipboard_value(self, schema_name: str | None, table_name: str | None, column: str, value: Any) -> str:
        if isinstance(value, bytes):
            return "?"
        if schema_name and table_name and self.metadata is not None:
            column_info = next((col for col in self._columns_for(schema_name, table_name) if col.name == column), None)
            if column_info is not None and is_opaque_sample_column(column_info):
                return "?"
        return display_value(value, max_len=500)

    def _clipboard_cell(self, value: Any) -> str:
        text = display_value(value, max_len=500)
        return text.replace("\t", " ").replace("\n", " ").replace("\r", " ")

    def _fetch_exact_or_matching_rows(
        self,
        conn: pymysql.connections.Connection,
        schema: str,
        table: str,
        row: dict[str, Any],
        label: str,
    ) -> tuple[list[str], list[dict[str, Any]]]:
        if self.metadata is None:
            return [], []
        self._ensure_table_metadata(conn, schema, table)
        cols = self._columns_for(schema, table)
        col_names = [col.name for col in cols]
        if not col_names:
            return [], []
        col_name_set = set(col_names)
        predicates: list[str] = []
        params: list[Any] = []
        key_cols = self._primary_keys_for(schema, table)
        for col in key_cols:
            if col not in col_name_set:
                continue
            value = row.get(col)
            if value is None:
                predicates.append(f"{q_ident(col)} IS NULL")
            else:
                predicates.append(f"{q_ident(col)} = %s")
                params.append(value)
        if not predicates:
            for col in col_names:
                if col not in row:
                    continue
                value = row.get(col)
                if value is None:
                    continue
                predicates.append(f"{q_ident(col)} = %s")
                params.append(value)
                if len(predicates) >= 4:
                    break
        if not predicates:
            raise ValueError(f"No se puede filtrar el registro seleccionado en {label}.")
        sql = f"{self._select_sql(schema, table, cols)} FROM {q_table(schema, table)} WHERE {' AND '.join(predicates)} LIMIT %s"
        params.append(DEFAULT_SAMPLE_LIMIT)
        with conn.cursor() as cursor:
            cursor.execute(sql, tuple(params))
            return col_names, list(cursor.fetchall())

    def _fetch_related_rows(
        self,
        conn: pymysql.connections.Connection,
        schema: str,
        table: str,
        column: str,
        value: Any,
    ) -> tuple[list[str], list[dict[str, Any]], int]:
        if self.metadata is None:
            return [], [], 0
        self._ensure_table_metadata(conn, schema, table)
        cols = self._columns_for(schema, table)
        col_names = [col.name for col in cols]
        if not col_names or column not in set(col_names):
            return [], [], 0
        where_sql = f"{q_ident(column)} = %s"
        total = self._fetch_count(conn, schema, table, where_sql, (value,))
        sql = f"{self._select_sql(schema, table, cols)} FROM {q_table(schema, table)} WHERE {where_sql}"
        order_cols = self._primary_keys_for(schema, table)
        if order_cols:
            sql += " ORDER BY " + ", ".join(q_ident(col) for col in order_cols)
        sql += " LIMIT %s"
        with conn.cursor() as cursor:
            cursor.execute(sql, (value, DEFAULT_SAMPLE_LIMIT))
            rows = list(cursor.fetchall())
        return col_names, rows, total

    def _fetch_related_rows_grouped(
        self,
        conn: pymysql.connections.Connection,
        schema: str,
        table: str,
        relation_values: list[tuple[RelatedTable, RelationPoint, Any]],
    ) -> tuple[list[str], list[dict[str, Any]], int]:
        if self.metadata is None or not relation_values:
            return [], [], 0
        self._ensure_table_metadata(conn, schema, table)
        cols = self._columns_for(schema, table)
        col_names = [col.name for col in cols]
        if not col_names:
            return [], [], 0
        col_name_set = set(col_names)

        predicates: list[str] = []
        params: list[Any] = []
        seen: set[tuple[str, Any]] = set()
        trigger_groups: dict[str, list[tuple[str, Any]]] = {}
        for _relation, point, value in relation_values:
            if not point.related_column or point.related_column not in col_name_set:
                continue
            if point.kind.startswith("Trigger"):
                trigger_groups.setdefault(point.kind, []).append((point.related_column, value))
                continue
            key = (point.related_column, value)
            if key in seen:
                continue
            seen.add(key)
            predicates.append(f"{q_ident(point.related_column)} = %s")
            params.append(value)
        for pairs in trigger_groups.values():
            trigger_predicates: list[str] = []
            trigger_params: list[Any] = []
            trigger_seen: set[tuple[str, Any]] = set()
            for column, value in pairs:
                key = (column, value)
                if key in trigger_seen:
                    continue
                trigger_seen.add(key)
                trigger_predicates.append(f"{q_ident(column)} = %s")
                trigger_params.append(value)
            if not trigger_predicates:
                continue
            if len(trigger_predicates) == 1:
                predicates.append(trigger_predicates[0])
            else:
                predicates.append("(" + " AND ".join(trigger_predicates) + ")")
            params.extend(trigger_params)
        if not predicates:
            return [], [], 0

        where_sql = "(" + " OR ".join(predicates) + ")"
        total = self._fetch_count(conn, schema, table, where_sql, tuple(params))
        sql = f"{self._select_sql(schema, table, cols)} FROM {q_table(schema, table)} WHERE {where_sql}"
        order_cols = self._primary_keys_for(schema, table)
        if order_cols:
            sql += " ORDER BY " + ", ".join(q_ident(col) for col in order_cols)
        sql += " LIMIT %s"
        query_params = [*params, DEFAULT_SAMPLE_LIMIT]
        with conn.cursor() as cursor:
            cursor.execute(sql, tuple(query_params))
            rows = list(cursor.fetchall())
        return col_names, rows, total

    def execute_sql_query(self) -> None:
        if self.env is None:
            try:
                self.env = load_connection_env(self.env_path_var.get().strip())
            except Exception as exc:
                messagebox.showerror("Error", str(exc))
                return
        schema = self.current_database.get().strip() or None
        sql = self.sql_text.get("1.0", tk.END)
        try:
            clean_sql = validate_read_only_sql(sql)
        except Exception as exc:
            messagebox.showwarning("Consulta no permitida", str(exc))
            return

        def work() -> tuple[list[str], list[dict[str, Any]]]:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(self.env or {}, schema)
                with conn.cursor() as cursor:
                    cursor.execute(clean_sql)
                    if cursor.description is None:
                        return ["mensaje"], [{"mensaje": "Consulta ejecutada sin filas devueltas."}]
                    columns = [str(item[0]) for item in cursor.description]
                    rows = list(cursor.fetchmany(MAX_SQL_ROWS))
                return columns, rows
            finally:
                close_connection(conn, temp_pem)

        def done(result: tuple[list[str], list[dict[str, Any]]]) -> None:
            columns, rows = result
            sql_source = self._sql_result_source(clean_sql, columns)
            self._clear_results()
            self.results_title_var.set("Resultado SQL")
            self.current_samples = [
                DisplayedSample(
                    title="Resultado SQL",
                    columns=columns,
                    rows=rows,
                    caption=f"{len(rows)} filas maximo {MAX_SQL_ROWS}",
                    table_name=sql_source[1] if sql_source else None,
                    schema_name=sql_source[0] if sql_source else None,
                )
            ]
            on_row_open = (
                (lambda row, schema=sql_source[0], table=sql_source[1]: self.load_record_context(schema, table, row))
                if sql_source
                else None
            )
            preview = TablePreview(
                self.results.content,
                title="Resultado SQL",
                columns=columns,
                rows=rows,
                caption=f"{len(rows)} filas maximo {MAX_SQL_ROWS}",
                on_row_open=on_row_open,
                on_mousewheel=self.results._on_mousewheel,
                on_mousewheel_up=self.results._on_mousewheel_up,
                on_mousewheel_down=self.results._on_mousewheel_down,
                on_tree_activate=self.results.activate_wheel_tree,
                on_background_click=self.results.deactivate_wheel_tree,
            )
            preview.pack(fill=tk.X, padx=2, pady=(0, 10))
            self._remember_last_action("sql")
            self._set_status(f"Consulta ejecutada. Mostrando {len(rows)} filas.")

        self._run_worker("Ejecutando consulta SQL...", work, done)

    def _clear_results(self, clear_samples: bool = True) -> None:
        if clear_samples:
            self.current_samples = []
        for child in self.results.content.winfo_children():
            child.destroy()

    def _empty_results(self, title: str, message: str) -> None:
        frame = tk.Frame(
            self.results.content,
            bg=COLORS["panel"],
            padx=24,
            pady=22,
            highlightthickness=1,
            highlightbackground=COLORS["border_soft"],
        )
        frame.pack(fill=tk.X)
        tk.Label(frame, text=title, bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).pack(anchor="w")
        tk.Label(frame, text=message, bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 11)).pack(anchor="w", pady=(8, 0))


def create_database_relation_viewer(parent: tk.Widget, _view: Any = None, env_path_var: tk.StringVar | None = None) -> tk.Frame:
    config_key = str(getattr(_view, "key", "") or "visor_bbdd_relacional")
    frame = DatabaseRelationViewerFrame(parent, env_path_var, config_key=config_key)
    frame.grid(row=0, column=0, sticky="nsew")
    return frame


def main() -> None:
    root = tk.Tk()
    root.title("Visor BBDD relacional")
    root.geometry("1280x820")
    env_var = tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
    frame = DatabaseRelationViewerFrame(root, env_var)
    frame.pack(fill=tk.BOTH, expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
