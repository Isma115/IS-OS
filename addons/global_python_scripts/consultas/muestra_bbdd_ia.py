#!/usr/bin/env python3
"""Exporta una muestra estructural y de datos de una conexion MySQL para una IA."""

from __future__ import annotations

import argparse
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
import math
import os
from pathlib import Path
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Mapping, Sequence, TextIO

import pymysql

try:
    from addons.global_python_scripts.config_store import get_view_config, set_view_config
except ImportError:  # pragma: no cover - permite ejecutar el fichero desde otra carpeta
    APP_ROOT = Path(__file__).resolve().parents[3]
    if str(APP_ROOT) not in sys.path:
        sys.path.insert(0, str(APP_ROOT))
    from addons.global_python_scripts.config_store import get_view_config, set_view_config


CONFIG_KEY = "muestra_bbdd_ia"
OUTPUT_FILE_NAME = "muestras_bbdd.txt"
MAX_SAMPLE_ROWS = 20
MAX_CELL_CHARACTERS = 1200
CHECKED = "☑"
PARTIAL = "◩"
UNCHECKED = "☐"
DEFAULT_AI_MESSAGE = (
    "Analiza la muestra de base de datos adjunta. Describe su estructura y relaciones, "
    "señala posibles problemas y responde a continuación a lo que te solicite."
)
NUMERIC_TYPES = {
    "tinyint",
    "smallint",
    "mediumint",
    "int",
    "integer",
    "bigint",
    "decimal",
    "numeric",
    "float",
    "double",
    "real",
    "bit",
}
INTEGRAL_TYPES = {"tinyint", "smallint", "mediumint", "int", "integer", "bigint", "bit"}
COLORS = {
    "bg": "#08111d",
    "panel": "#0f1b2d",
    "panel_alt": "#142338",
    "input": "#07101b",
    "border": "#293c56",
    "text": "#f3f7fb",
    "muted": "#a7b5c7",
    "accent": "#36c893",
    "accent_hover": "#47dca7",
    "danger": "#c65a50",
}


@dataclass(frozen=True)
class ConnectionSettings:
    host: str
    port: int
    user: str
    password: str
    use_ssl: bool = True
    pem_path: str = ""


@dataclass(frozen=True)
class TableInfo:
    schema: str
    name: str
    table_type: str = "BASE TABLE"
    estimated_rows: int | None = None


@dataclass(frozen=True)
class SampleResult:
    rows: tuple[dict[str, Any], ...]
    strategy: str


@dataclass(frozen=True)
class ExportResult:
    path: Path
    database_count: int
    table_count: int
    sampled_row_count: int
    warnings: tuple[str, ...]


class ExportCancelled(RuntimeError):
    """Raised when the user requests cancellation between database queries."""


def default_documents_directory(home: Path | None = None) -> Path:
    """Return the conventional Documents folder without requiring it to exist yet."""
    return (home or Path.home()).expanduser() / "Documents"


def validate_connection_settings(settings: ConnectionSettings) -> ConnectionSettings:
    host = settings.host.strip()
    user = settings.user.strip()
    password = settings.password
    pem_path = settings.pem_path.strip()
    if not host:
        raise ValueError("Debes indicar el servidor o host de MySQL.")
    if not user:
        raise ValueError("Debes indicar el usuario de MySQL.")
    if password == "":
        raise ValueError("Debes indicar la contraseña de MySQL.")
    try:
        port = int(settings.port)
    except (TypeError, ValueError) as exc:
        raise ValueError("El puerto debe ser un número válido.") from exc
    if not 1 <= port <= 65535:
        raise ValueError("El puerto debe estar entre 1 y 65535.")
    if settings.use_ssl and pem_path:
        pem = Path(pem_path).expanduser()
        if not pem.is_file():
            raise FileNotFoundError(f"No existe el certificado PEM: {pem}")
        pem_path = str(pem.resolve())
    return ConnectionSettings(
        host=host,
        port=port,
        user=user,
        password=password,
        use_ssl=bool(settings.use_ssl),
        pem_path=pem_path,
    )


def build_connection_kwargs(settings: ConnectionSettings) -> dict[str, Any]:
    settings = validate_connection_settings(settings)
    kwargs: dict[str, Any] = {
        "host": settings.host,
        "port": settings.port,
        "user": settings.user,
        "password": settings.password,
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": 12,
        "read_timeout": 120,
        "write_timeout": 120,
    }
    if settings.use_ssl:
        if settings.pem_path:
            kwargs["ssl"] = {"ca": settings.pem_path, "check_hostname": True}
        else:
            # A non-empty mapping asks PyMySQL to negotiate TLS without a custom CA.
            kwargs["ssl"] = {"check_hostname": False}
    return kwargs


def connect_mysql(settings: ConnectionSettings) -> pymysql.connections.Connection:
    return pymysql.connect(**build_connection_kwargs(settings))


def connection_description(settings: ConnectionSettings) -> str:
    """Return a report-safe description that never contains the password."""
    ssl_text = "SSL con CA verificada" if settings.use_ssl and settings.pem_path else "SSL requerido"
    if not settings.use_ssl:
        ssl_text = "SSL desactivado"
    return f"{settings.user}@{settings.host}:{settings.port} ({ssl_text})"


def quote_identifier(identifier: str) -> str:
    """Quote a server-provided MySQL identifier, including unusual valid names."""
    if identifier == "":
        raise ValueError("El identificador SQL no puede estar vacío.")
    return "`" + identifier.replace("`", "``") + "`"


def quote_table(schema: str, table: str) -> str:
    return f"{quote_identifier(schema)}.{quote_identifier(table)}"


def load_catalog(settings: ConnectionSettings) -> dict[str, tuple[TableInfo, ...]]:
    """Load every database and table visible to the supplied MySQL account."""
    connection: pymysql.connections.Connection | None = None
    try:
        connection = connect_mysql(settings)
        with connection.cursor() as cursor:
            cursor.execute("SHOW DATABASES")
            database_rows = cursor.fetchall()
            databases = sorted(
                {
                    str(next(iter(row.values())))
                    for row in database_rows
                    if row and next(iter(row.values()), None) is not None
                },
                key=str.casefold,
            )
            catalog: dict[str, list[TableInfo]] = {database: [] for database in databases}
            for start in range(0, len(databases), 200):
                chunk = databases[start : start + 200]
                if not chunk:
                    continue
                placeholders = ", ".join(["%s"] * len(chunk))
                cursor.execute(
                    "SELECT TABLE_SCHEMA, TABLE_NAME, TABLE_TYPE, TABLE_ROWS "
                    "FROM information_schema.TABLES "
                    f"WHERE TABLE_SCHEMA IN ({placeholders}) "
                    "ORDER BY TABLE_SCHEMA, TABLE_NAME",
                    tuple(chunk),
                )
                for row in cursor.fetchall():
                    schema = str(row.get("TABLE_SCHEMA") or "")
                    name = str(row.get("TABLE_NAME") or "")
                    if not schema or not name or schema not in catalog:
                        continue
                    raw_estimate = row.get("TABLE_ROWS")
                    try:
                        estimate = int(raw_estimate) if raw_estimate is not None else None
                    except (TypeError, ValueError):
                        estimate = None
                    catalog[schema].append(
                        TableInfo(
                            schema=schema,
                            name=name,
                            table_type=str(row.get("TABLE_TYPE") or "BASE TABLE"),
                            estimated_rows=estimate,
                        )
                    )
        return {schema: tuple(tables) for schema, tables in catalog.items()}
    finally:
        if connection is not None:
            connection.close()


class SelectionModel:
    """Checkbox state for database and table nodes, independent of Tk."""

    def __init__(self) -> None:
        self.catalog: dict[str, tuple[TableInfo, ...]] = {}
        self.selected_databases: set[str] = set()
        self.selected_tables: set[tuple[str, str]] = set()

    def set_catalog(self, catalog: Mapping[str, Sequence[TableInfo]], *, select_all: bool = True) -> None:
        self.catalog = {schema: tuple(tables) for schema, tables in catalog.items()}
        self.selected_databases.clear()
        self.selected_tables.clear()
        if select_all:
            self.select_all()

    def select_all(self) -> None:
        self.selected_databases = set(self.catalog)
        self.selected_tables = {
            (schema, table.name)
            for schema, tables in self.catalog.items()
            for table in tables
        }

    def clear(self) -> None:
        self.selected_databases.clear()
        self.selected_tables.clear()

    def database_state(self, schema: str) -> str:
        if schema not in self.selected_databases:
            return "none"
        tables = self.catalog.get(schema, ())
        if not tables:
            return "all"
        selected_count = sum((schema, table.name) in self.selected_tables for table in tables)
        if selected_count == len(tables):
            return "all"
        if selected_count:
            return "partial"
        return "none"

    def table_selected(self, schema: str, table: str) -> bool:
        return (schema, table) in self.selected_tables

    def toggle_database(self, schema: str) -> None:
        if schema not in self.catalog:
            return
        tables = self.catalog[schema]
        if self.database_state(schema) == "all":
            self.selected_databases.discard(schema)
            for table in tables:
                self.selected_tables.discard((schema, table.name))
            return
        self.selected_databases.add(schema)
        for table in tables:
            self.selected_tables.add((schema, table.name))

    def toggle_table(self, schema: str, table: str) -> None:
        key = (schema, table)
        valid_names = {item.name for item in self.catalog.get(schema, ())}
        if table not in valid_names:
            return
        if key in self.selected_tables:
            self.selected_tables.remove(key)
            if not any(item_schema == schema for item_schema, _name in self.selected_tables):
                self.selected_databases.discard(schema)
        else:
            self.selected_tables.add(key)
            self.selected_databases.add(schema)

    def selected_catalog(self) -> dict[str, tuple[TableInfo, ...]]:
        selected: dict[str, tuple[TableInfo, ...]] = {}
        for schema, tables in self.catalog.items():
            if schema not in self.selected_databases:
                continue
            selected[schema] = tuple(
                table for table in tables if (schema, table.name) in self.selected_tables
            )
        return selected

    def counts(self) -> tuple[int, int, int, int]:
        total_tables = sum(len(tables) for tables in self.catalog.values())
        return (
            len(self.selected_databases),
            len(self.catalog),
            len(self.selected_tables),
            total_tables,
        )


def evenly_spaced_numeric_values(
    minimum: Any,
    maximum: Any,
    count: int,
    *,
    integral: bool = False,
) -> list[int | Decimal]:
    """Build deterministic points covering the full numeric primary-key range."""
    if count <= 0 or minimum is None or maximum is None:
        return []
    try:
        lower = Decimal(str(minimum))
        upper = Decimal(str(maximum))
    except (InvalidOperation, ValueError) as exc:
        raise ValueError("Los límites no son numéricos.") from exc
    if upper < lower:
        lower, upper = upper, lower
    if count == 1 or upper == lower:
        return [int(lower) if integral else lower]
    step = (upper - lower) / Decimal(count - 1)
    values: list[int | Decimal] = []
    for index in range(count):
        value = upper if index == count - 1 else lower + step * index
        normalized: int | Decimal = int(value) if integral else value
        if not values or values[-1] != normalized:
            values.append(normalized)
    return values


def spread_sample_offsets(estimated_rows: int, window_count: int = 5, window_size: int = 4) -> list[int]:
    """Choose offsets spread across a table without a full random sort."""
    if estimated_rows <= 0 or window_count <= 0 or window_size <= 0:
        return [0]
    max_start = max(0, estimated_rows - window_size)
    if max_start == 0 or window_count == 1:
        return [0]
    offsets = [round(max_start * index / (window_count - 1)) for index in range(window_count)]
    return list(dict.fromkeys(int(offset) for offset in offsets))


def format_cell(value: Any, max_characters: int = MAX_CELL_CHARACTERS) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bytes):
        visible = value[:256].hex()
        suffix = "…" if len(value) > 256 else ""
        text = f"0x{visible}{suffix} [{len(value)} bytes]"
    elif isinstance(value, (datetime, date, time)):
        text = value.isoformat()
    elif isinstance(value, Decimal):
        text = format(value, "f")
    else:
        text = str(value)
    text = text.replace("\\", "\\\\").replace("\t", "\\t").replace("\r", "\\r").replace("\n", "\\n")
    if len(text) > max_characters:
        return text[: max_characters - 1] + "…"
    return text


def _row_signature(row: Mapping[str, Any]) -> tuple[tuple[str, str, str], ...]:
    return tuple((str(key), type(value).__name__, repr(value)) for key, value in row.items())


def deduplicate_rows(rows: Sequence[Mapping[str, Any]], limit: int = MAX_SAMPLE_ROWS) -> tuple[dict[str, Any], ...]:
    result: list[dict[str, Any]] = []
    seen: set[tuple[tuple[str, str, str], ...]] = set()
    for row in rows:
        signature = _row_signature(row)
        if signature in seen:
            continue
        seen.add(signature)
        result.append(dict(row))
        if len(result) >= limit:
            break
    return tuple(result)


def compact_error(error: BaseException) -> str:
    return " ".join(str(error).split()) or error.__class__.__name__


class MySqlSampleExporter:
    def __init__(
        self,
        settings: ConnectionSettings,
        *,
        cancel_event: threading.Event | None = None,
        progress: Callable[[int, int, str], None] | None = None,
    ) -> None:
        self.settings = validate_connection_settings(settings)
        self.cancel_event = cancel_event or threading.Event()
        self.progress = progress or (lambda _current, _total, _text: None)
        self.warnings: list[str] = []
        self.sampled_row_count = 0

    def export(
        self,
        selected_catalog: Mapping[str, Sequence[TableInfo]],
        output_directory: Path,
    ) -> ExportResult:
        if not selected_catalog:
            raise ValueError("Selecciona al menos una base de datos o una tabla.")
        output_directory = output_directory.expanduser().resolve()
        output_directory.mkdir(parents=True, exist_ok=True)
        output_path = output_directory / OUTPUT_FILE_NAME
        temporary_path = output_directory / f".{OUTPUT_FILE_NAME}.{os.getpid()}.{threading.get_ident()}.tmp"
        total_tables = sum(len(tables) for tables in selected_catalog.values())
        connection: pymysql.connections.Connection | None = None
        completed_tables = 0
        try:
            self._check_cancelled()
            connection = connect_mysql(self.settings)
            with temporary_path.open("w", encoding="utf-8", newline="\n") as report:
                self._write_header(report, selected_catalog, total_tables)
                with connection.cursor() as cursor:
                    for schema, tables in selected_catalog.items():
                        self._check_cancelled()
                        self.progress(completed_tables, total_tables, f"Leyendo base de datos {schema}…")
                        self._write_database(report, cursor, schema, tuple(tables), completed_tables, total_tables)
                        completed_tables += len(tables)
                self._write_warnings(report)
            try:
                temporary_path.chmod(0o600)
            except OSError:
                pass
            temporary_path.replace(output_path)
            try:
                output_path.chmod(0o600)
            except OSError:
                pass
            self.progress(total_tables, total_tables, f"Muestra creada en {output_path}")
            return ExportResult(
                path=output_path,
                database_count=len(selected_catalog),
                table_count=total_tables,
                sampled_row_count=self.sampled_row_count,
                warnings=tuple(self.warnings),
            )
        except Exception:
            try:
                temporary_path.unlink(missing_ok=True)
            except OSError:
                pass
            raise
        finally:
            if connection is not None:
                connection.close()

    def _check_cancelled(self) -> None:
        if self.cancel_event.is_set():
            raise ExportCancelled("La exportación fue cancelada por el usuario.")

    def _guard(self, label: str, default: Any, callback: Callable[[], Any]) -> Any:
        self._check_cancelled()
        try:
            return callback()
        except ExportCancelled:
            raise
        except Exception as exc:
            self.warnings.append(f"{label}: {compact_error(exc)}")
            return default

    def _write_header(
        self,
        report: TextIO,
        selected_catalog: Mapping[str, Sequence[TableInfo]],
        total_tables: int,
    ) -> None:
        self._section(report, "MUESTRA DE BASES DE DATOS PARA IA", "=")
        report.write(f"Generado: {datetime.now().astimezone().isoformat(timespec='seconds')}\n")
        report.write(f"Conexión: {connection_description(self.settings)}\n")
        report.write(f"Bases de datos seleccionadas: {len(selected_catalog)}\n")
        report.write(f"Tablas o vistas seleccionadas: {total_tables}\n")
        report.write(f"Filas por tabla: máximo {MAX_SAMPLE_ROWS}, buscando variedad sin ordenar toda la tabla al azar.\n")
        report.write("La contraseña y la ruta del certificado PEM no se incluyen en este fichero.\n\n")

    def _write_database(
        self,
        report: TextIO,
        cursor: pymysql.cursors.DictCursor,
        schema: str,
        tables: tuple[TableInfo, ...],
        completed_before: int,
        total_tables: int,
    ) -> None:
        self._section(report, f"BASE DE DATOS: {schema}", "=")
        schema_info = self._guard(
            f"{schema}: metadatos de la base de datos",
            None,
            lambda: self._fetch_schema_info(cursor, schema),
        )
        if schema_info:
            report.write(f"Juego de caracteres: {schema_info.get('DEFAULT_CHARACTER_SET_NAME') or '<desconocido>'}\n")
            report.write(f"Intercalación: {schema_info.get('DEFAULT_COLLATION_NAME') or '<desconocida>'}\n")
        report.write(f"Tablas o vistas seleccionadas en esta base: {len(tables)}\n\n")

        for index, table in enumerate(tables, start=1):
            self._check_cancelled()
            current = completed_before + index
            self.progress(current - 1, total_tables, f"{schema}.{table.name} ({current}/{total_tables})")
            self._write_table(report, cursor, table)

        self._write_routines(report, cursor, schema)
        report.write("\n")

    @staticmethod
    def _fetch_schema_info(cursor: pymysql.cursors.DictCursor, schema: str) -> dict[str, Any] | None:
        cursor.execute(
            "SELECT DEFAULT_CHARACTER_SET_NAME, DEFAULT_COLLATION_NAME "
            "FROM information_schema.SCHEMATA WHERE SCHEMA_NAME = %s",
            (schema,),
        )
        return cursor.fetchone()

    def _write_table(self, report: TextIO, cursor: pymysql.cursors.DictCursor, table: TableInfo) -> None:
        estimate = "desconocidas" if table.estimated_rows is None else f"~{table.estimated_rows}"
        self._section(report, f"TABLA: {table.schema}.{table.name}", "-")
        report.write(f"Tipo: {table.table_type}\n")
        report.write(f"Filas estimadas por MySQL: {estimate}\n\n")

        create_sql = self._guard(
            f"{table.schema}.{table.name}: estructura SQL",
            "",
            lambda: self._fetch_create_table(cursor, table),
        )
        report.write("ESTRUCTURA SQL (SHOW CREATE):\n")
        self._write_block(report, create_sql or "<No disponible con los permisos actuales>")

        columns = self._guard(
            f"{table.schema}.{table.name}: columnas",
            [],
            lambda: self._fetch_columns(cursor, table),
        )
        report.write(f"\nCOLUMNAS ({len(columns)}):\n")
        if columns:
            for column in columns:
                details = [
                    str(column.get("COLUMN_TYPE") or column.get("DATA_TYPE") or "<tipo desconocido>"),
                    "NULL" if str(column.get("IS_NULLABLE") or "").upper() == "YES" else "NOT NULL",
                ]
                if column.get("COLUMN_DEFAULT") is not None:
                    details.append(f"DEFAULT {format_cell(column.get('COLUMN_DEFAULT'), 300)}")
                if column.get("EXTRA"):
                    details.append(str(column["EXTRA"]))
                if column.get("CHARACTER_SET_NAME"):
                    details.append(f"CHARSET {column['CHARACTER_SET_NAME']}")
                if column.get("COLLATION_NAME"):
                    details.append(f"COLLATE {column['COLLATION_NAME']}")
                if column.get("COLUMN_COMMENT"):
                    details.append(f"COMENTARIO {format_cell(column['COLUMN_COMMENT'], 300)}")
                report.write(
                    f"- {column.get('ORDINAL_POSITION')}. {quote_identifier(str(column.get('COLUMN_NAME') or ''))}: "
                    + " | ".join(details)
                    + "\n"
                )
        else:
            report.write("- <No se pudieron leer columnas o la tabla no expone ninguna>\n")

        primary_key = self._guard(
            f"{table.schema}.{table.name}: primary key",
            [],
            lambda: self._fetch_primary_key(cursor, table),
        )
        report.write("\nPRIMARY KEY:\n")
        if primary_key:
            ordered_columns = ", ".join(quote_identifier(str(row["COLUMN_NAME"])) for row in primary_key)
            report.write(f"- PRIMARY ({ordered_columns})\n")
        else:
            report.write("- <Sin primary key declarada>\n")

        foreign_keys = self._guard(
            f"{table.schema}.{table.name}: foreign keys",
            [],
            lambda: self._fetch_foreign_keys(cursor, table),
        )
        report.write("\nFOREIGN KEYS:\n")
        if foreign_keys:
            grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
            for row in foreign_keys:
                grouped[str(row.get("CONSTRAINT_NAME") or "<sin nombre>")].append(row)
            for constraint, rows in grouped.items():
                rows.sort(key=lambda item: int(item.get("ORDINAL_POSITION") or 0))
                local = ", ".join(quote_identifier(str(row["COLUMN_NAME"])) for row in rows)
                referenced = ", ".join(quote_identifier(str(row["REFERENCED_COLUMN_NAME"])) for row in rows)
                first = rows[0]
                report.write(
                    f"- {quote_identifier(constraint)}: ({local}) -> "
                    f"{quote_table(str(first['REFERENCED_TABLE_SCHEMA']), str(first['REFERENCED_TABLE_NAME']))} "
                    f"({referenced}); ON UPDATE {first.get('UPDATE_RULE') or '?'}; "
                    f"ON DELETE {first.get('DELETE_RULE') or '?'}\n"
                )
        else:
            report.write("- <Sin foreign keys declaradas>\n")

        triggers = self._guard(
            f"{table.schema}.{table.name}: triggers",
            [],
            lambda: self._fetch_triggers(cursor, table),
        )
        report.write("\nTRIGGERS:\n")
        if triggers:
            for trigger in triggers:
                trigger_name = str(trigger.get("TRIGGER_NAME") or "")
                report.write(
                    f"- {quote_identifier(trigger_name)}: {trigger.get('ACTION_TIMING') or '?'} "
                    f"{trigger.get('EVENT_MANIPULATION') or '?'}; DEFINER={trigger.get('DEFINER') or '?'}\n"
                )
                create_trigger = self._guard(
                    f"{table.schema}.{table.name}: código del trigger {trigger_name}",
                    "",
                    lambda trigger_name=trigger_name: self._fetch_create_trigger(cursor, table.schema, trigger_name),
                )
                self._write_block(report, create_trigger or str(trigger.get("ACTION_STATEMENT") or "<Código no disponible>"), 4)
        else:
            report.write("- <Sin triggers declarados>\n")

        sample = self._guard(
            f"{table.schema}.{table.name}: muestra de filas",
            SampleResult((), "No disponible"),
            lambda: self._sample_rows(cursor, table, columns, primary_key),
        )
        self.sampled_row_count += len(sample.rows)
        report.write(f"\nMUESTRA DE DATOS ({len(sample.rows)} filas; {sample.strategy}):\n")
        if sample.rows:
            column_names = [str(column.get("COLUMN_NAME")) for column in columns if column.get("COLUMN_NAME")]
            if not column_names:
                column_names = list(sample.rows[0].keys())
            report.write("\t".join(format_cell(name) for name in column_names) + "\n")
            for row in sample.rows:
                report.write("\t".join(format_cell(row.get(name)) for name in column_names) + "\n")
        else:
            report.write("<Sin filas visibles o muestra no disponible>\n")
        report.write("\n")

    @staticmethod
    def _fetch_create_table(cursor: pymysql.cursors.DictCursor, table: TableInfo) -> str:
        cursor.execute(f"SHOW CREATE TABLE {quote_table(table.schema, table.name)}")
        row = cursor.fetchone() or {}
        for key in ("Create Table", "Create View"):
            if row.get(key):
                return str(row[key])
        return next((str(value) for value in row.values() if isinstance(value, str) and "CREATE" in value.upper()), "")

    @staticmethod
    def _fetch_columns(cursor: pymysql.cursors.DictCursor, table: TableInfo) -> list[dict[str, Any]]:
        cursor.execute(
            "SELECT ORDINAL_POSITION, COLUMN_NAME, DATA_TYPE, COLUMN_TYPE, IS_NULLABLE, "
            "COLUMN_DEFAULT, COLUMN_KEY, EXTRA, CHARACTER_SET_NAME, COLLATION_NAME, COLUMN_COMMENT "
            "FROM information_schema.COLUMNS "
            "WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s ORDER BY ORDINAL_POSITION",
            (table.schema, table.name),
        )
        return list(cursor.fetchall())

    @staticmethod
    def _fetch_primary_key(cursor: pymysql.cursors.DictCursor, table: TableInfo) -> list[dict[str, Any]]:
        cursor.execute(
            "SELECT COLUMN_NAME, ORDINAL_POSITION "
            "FROM information_schema.KEY_COLUMN_USAGE "
            "WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND CONSTRAINT_NAME = 'PRIMARY' "
            "ORDER BY ORDINAL_POSITION",
            (table.schema, table.name),
        )
        return list(cursor.fetchall())

    @staticmethod
    def _fetch_foreign_keys(cursor: pymysql.cursors.DictCursor, table: TableInfo) -> list[dict[str, Any]]:
        cursor.execute(
            "SELECT kcu.CONSTRAINT_NAME, kcu.COLUMN_NAME, kcu.ORDINAL_POSITION, "
            "kcu.REFERENCED_TABLE_SCHEMA, kcu.REFERENCED_TABLE_NAME, kcu.REFERENCED_COLUMN_NAME, "
            "rc.UPDATE_RULE, rc.DELETE_RULE "
            "FROM information_schema.KEY_COLUMN_USAGE AS kcu "
            "LEFT JOIN information_schema.REFERENTIAL_CONSTRAINTS AS rc "
            "ON rc.CONSTRAINT_SCHEMA = kcu.CONSTRAINT_SCHEMA "
            "AND rc.CONSTRAINT_NAME = kcu.CONSTRAINT_NAME "
            "AND rc.TABLE_NAME = kcu.TABLE_NAME "
            "WHERE kcu.TABLE_SCHEMA = %s AND kcu.TABLE_NAME = %s "
            "AND kcu.REFERENCED_TABLE_NAME IS NOT NULL "
            "ORDER BY kcu.CONSTRAINT_NAME, kcu.ORDINAL_POSITION",
            (table.schema, table.name),
        )
        return list(cursor.fetchall())

    @staticmethod
    def _fetch_triggers(cursor: pymysql.cursors.DictCursor, table: TableInfo) -> list[dict[str, Any]]:
        cursor.execute(
            "SELECT TRIGGER_NAME, EVENT_MANIPULATION, ACTION_TIMING, ACTION_STATEMENT, "
            "ACTION_ORIENTATION, SQL_MODE, DEFINER, CREATED "
            "FROM information_schema.TRIGGERS "
            "WHERE EVENT_OBJECT_SCHEMA = %s AND EVENT_OBJECT_TABLE = %s "
            "ORDER BY ACTION_TIMING, EVENT_MANIPULATION, TRIGGER_NAME",
            (table.schema, table.name),
        )
        return list(cursor.fetchall())

    @staticmethod
    def _fetch_create_trigger(cursor: pymysql.cursors.DictCursor, schema: str, trigger: str) -> str:
        cursor.execute(f"SHOW CREATE TRIGGER {quote_identifier(schema)}.{quote_identifier(trigger)}")
        row = cursor.fetchone() or {}
        return str(row.get("SQL Original Statement") or row.get("Create Trigger") or "")

    def _sample_rows(
        self,
        cursor: pymysql.cursors.DictCursor,
        table: TableInfo,
        columns: Sequence[Mapping[str, Any]],
        primary_key: Sequence[Mapping[str, Any]],
    ) -> SampleResult:
        qualified = quote_table(table.schema, table.name)
        primary_names = [str(row.get("COLUMN_NAME")) for row in primary_key if row.get("COLUMN_NAME")]
        data_types = {
            str(column.get("COLUMN_NAME")): str(column.get("DATA_TYPE") or "").casefold()
            for column in columns
            if column.get("COLUMN_NAME")
        }
        gathered: list[Mapping[str, Any]] = []

        if len(primary_names) == 1 and data_types.get(primary_names[0]) in NUMERIC_TYPES:
            primary_name = primary_names[0]
            quoted_primary = quote_identifier(primary_name)
            cursor.execute(
                f"SELECT MIN({quoted_primary}) AS sample_min, MAX({quoted_primary}) AS sample_max FROM {qualified}"
            )
            bounds = cursor.fetchone() or {}
            points = evenly_spaced_numeric_values(
                bounds.get("sample_min"),
                bounds.get("sample_max"),
                MAX_SAMPLE_ROWS,
                integral=data_types.get(primary_name) in INTEGRAL_TYPES,
            )
            for point in points:
                self._check_cancelled()
                cursor.execute(
                    f"SELECT * FROM {qualified} WHERE {quoted_primary} >= %s "
                    f"ORDER BY {quoted_primary} ASC LIMIT 1",
                    (point,),
                )
                row = cursor.fetchone()
                if row:
                    gathered.append(row)
            if len(deduplicate_rows(gathered)) < MAX_SAMPLE_ROWS:
                cursor.execute(
                    f"SELECT * FROM {qualified} ORDER BY {quoted_primary} DESC LIMIT %s",
                    (MAX_SAMPLE_ROWS,),
                )
                gathered.extend(cursor.fetchall())
            return SampleResult(
                deduplicate_rows(gathered),
                f"puntos repartidos por la primary key numérica {primary_name}",
            )

        if primary_names:
            ordering = ", ".join(quote_identifier(name) for name in primary_names)
            first_half = math.ceil(MAX_SAMPLE_ROWS / 2)
            second_half = MAX_SAMPLE_ROWS - first_half
            cursor.execute(f"SELECT * FROM {qualified} ORDER BY {ordering} ASC LIMIT %s", (first_half,))
            gathered.extend(cursor.fetchall())
            if second_half:
                cursor.execute(f"SELECT * FROM {qualified} ORDER BY {ordering} DESC LIMIT %s", (second_half,))
                gathered.extend(cursor.fetchall())
            return SampleResult(
                deduplicate_rows(gathered),
                "extremos ascendente y descendente de la primary key",
            )

        if table.estimated_rows and table.estimated_rows > MAX_SAMPLE_ROWS and "VIEW" not in table.table_type.upper():
            window_size = max(1, MAX_SAMPLE_ROWS // 5)
            for offset in spread_sample_offsets(table.estimated_rows, 5, window_size):
                self._check_cancelled()
                cursor.execute(f"SELECT * FROM {qualified} LIMIT %s OFFSET %s", (window_size, offset))
                gathered.extend(cursor.fetchall())
            if len(deduplicate_rows(gathered)) < MAX_SAMPLE_ROWS:
                cursor.execute(f"SELECT * FROM {qualified} LIMIT %s", (MAX_SAMPLE_ROWS,))
                gathered.extend(cursor.fetchall())
            return SampleResult(
                deduplicate_rows(gathered),
                "ventanas repartidas según el número estimado de filas (tabla sin primary key)",
            )

        cursor.execute(f"SELECT * FROM {qualified} LIMIT %s", (MAX_SAMPLE_ROWS,))
        return SampleResult(
            deduplicate_rows(cursor.fetchall()),
            "primeras filas disponibles (sin primary key o estimación fiable)",
        )

    def _write_routines(self, report: TextIO, cursor: pymysql.cursors.DictCursor, schema: str) -> None:
        self._section(report, f"PROCEDIMIENTOS Y FUNCIONES DE {schema}", "-")
        routines = self._guard(
            f"{schema}: procedimientos y funciones",
            [],
            lambda: self._fetch_routines(cursor, schema),
        )
        if not routines:
            report.write("<Sin procedimientos o funciones visibles>\n")
            return
        for routine in routines:
            name = str(routine.get("ROUTINE_NAME") or "")
            routine_type = str(routine.get("ROUTINE_TYPE") or "PROCEDURE").upper()
            report.write(
                f"\n- {routine_type} {quote_identifier(name)}; "
                f"SQL_DATA_ACCESS={routine.get('SQL_DATA_ACCESS') or '?'}; "
                f"DETERMINISTIC={routine.get('IS_DETERMINISTIC') or '?'}; "
                f"SECURITY={routine.get('SECURITY_TYPE') or '?'}; "
                f"DEFINER={routine.get('DEFINER') or '?'}\n"
            )
            create_sql = self._guard(
                f"{schema}: código de {routine_type.lower()} {name}",
                "",
                lambda name=name, routine_type=routine_type: self._fetch_create_routine(
                    cursor, schema, name, routine_type
                ),
            )
            fallback = str(routine.get("ROUTINE_DEFINITION") or "<Código no disponible>")
            self._write_block(report, create_sql or fallback, 4)

    @staticmethod
    def _fetch_routines(cursor: pymysql.cursors.DictCursor, schema: str) -> list[dict[str, Any]]:
        cursor.execute(
            "SELECT ROUTINE_NAME, ROUTINE_TYPE, DATA_TYPE, DTD_IDENTIFIER, ROUTINE_DEFINITION, "
            "SQL_DATA_ACCESS, IS_DETERMINISTIC, SECURITY_TYPE, DEFINER, CREATED, LAST_ALTERED, ROUTINE_COMMENT "
            "FROM information_schema.ROUTINES WHERE ROUTINE_SCHEMA = %s "
            "ORDER BY ROUTINE_TYPE, ROUTINE_NAME",
            (schema,),
        )
        return list(cursor.fetchall())

    @staticmethod
    def _fetch_create_routine(
        cursor: pymysql.cursors.DictCursor,
        schema: str,
        name: str,
        routine_type: str,
    ) -> str:
        kind = routine_type.upper()
        if kind not in {"PROCEDURE", "FUNCTION"}:
            raise ValueError(f"Tipo de rutina no permitido: {routine_type}")
        cursor.execute(f"SHOW CREATE {kind} {quote_identifier(schema)}.{quote_identifier(name)}")
        row = cursor.fetchone() or {}
        expected_key = "Create Procedure" if kind == "PROCEDURE" else "Create Function"
        return str(row.get(expected_key) or "")

    def _write_warnings(self, report: TextIO) -> None:
        self._section(report, "ADVERTENCIAS E INCIDENCIAS", "=")
        if not self.warnings:
            report.write("Ninguna. Se pudo consultar toda la información solicitada.\n")
            return
        for warning in self.warnings:
            report.write(f"- {warning}\n")

    @staticmethod
    def _section(report: TextIO, title: str, character: str) -> None:
        line = character * 100
        report.write(f"{line}\n{title}\n{line}\n")

    @staticmethod
    def _write_block(report: TextIO, text: str, spaces: int = 2) -> None:
        prefix = " " * spaces
        for line in str(text).splitlines() or [""]:
            report.write(prefix + line + "\n")


class DatabaseSampleWindow:
    def __init__(self, root: tk.Tk, output_directory: str = "") -> None:
        self.root = root
        self.config = get_view_config(CONFIG_KEY)
        self.selection = SelectionModel()
        self.worker_messages: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.cancel_event = threading.Event()
        self.busy_kind = ""
        self.closed = False
        self.connected_settings: ConnectionSettings | None = None
        self.tree_targets: dict[str, tuple[str, str, str]] = {}

        self.host_var = tk.StringVar(value=str(self.config.get("host") or ""))
        self.port_var = tk.StringVar(value=str(self.config.get("port") or "3306"))
        self.user_var = tk.StringVar(value=str(self.config.get("user") or ""))
        self.password_var = tk.StringVar(value=str(self.config.get("password") or ""))
        self.use_ssl_var = tk.BooleanVar(value=bool(self.config.get("use_ssl", True)))
        self.pem_path_var = tk.StringVar(value=str(self.config.get("pem_path") or ""))
        saved_output = output_directory or str(self.config.get("output_directory") or default_documents_directory())
        self.output_directory_var = tk.StringVar(value=saved_output)
        self.show_password_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="Introduce las credenciales y pulsa Conectar.")
        self.selection_summary_var = tk.StringVar(value="Sin conexión")

        self._configure_root()
        self._build_styles()
        self._build_ui()
        self._set_busy("")
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.root.after(100, self._poll_worker_messages)
        self.root.after(80, self._bring_to_front)

    def _configure_root(self) -> None:
        self.root.title("Muestra de base de datos para IA")
        self.root.geometry("1380x860")
        self.root.minsize(1040, 680)
        self.root.configure(bg=COLORS["bg"])
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(2, weight=1)

    def _build_styles(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure(
            "Sample.Treeview",
            background=COLORS["input"],
            fieldbackground=COLORS["input"],
            foreground=COLORS["text"],
            rowheight=27,
            bordercolor=COLORS["border"],
            font=("Arial", 10),
        )
        style.map(
            "Sample.Treeview",
            background=[("selected", COLORS["panel_alt"])],
            foreground=[("selected", COLORS["text"])],
        )
        style.configure(
            "Primary.TButton",
            background=COLORS["accent"],
            foreground="#061a12",
            padding=(14, 9),
            font=("Arial", 11, "bold"),
            borderwidth=0,
        )
        style.map("Primary.TButton", background=[("active", COLORS["accent_hover"]), ("disabled", COLORS["border"])])
        style.configure(
            "Secondary.TButton",
            background=COLORS["panel_alt"],
            foreground=COLORS["text"],
            padding=(11, 8),
            font=("Arial", 10, "bold"),
            borderwidth=0,
        )
        style.map("Secondary.TButton", background=[("active", COLORS["border"])])
        style.configure(
            "Danger.TButton",
            background=COLORS["danger"],
            foreground=COLORS["text"],
            padding=(11, 8),
            font=("Arial", 10, "bold"),
            borderwidth=0,
        )
        style.configure(
            "Sample.Horizontal.TProgressbar",
            background=COLORS["accent"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border"],
        )
        style.configure(
            "Sample.TNotebook",
            background=COLORS["bg"],
            borderwidth=0,
        )
        style.configure(
            "Sample.TNotebook.Tab",
            background=COLORS["panel_alt"],
            foreground=COLORS["muted"],
            padding=(18, 9),
            font=("Arial", 10, "bold"),
            borderwidth=0,
        )
        style.map(
            "Sample.TNotebook.Tab",
            background=[("selected", COLORS["panel"]), ("active", COLORS["border"])],
            foreground=[("selected", COLORS["text"]), ("active", COLORS["text"])],
        )

    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg=COLORS["bg"], padx=20)
        header.grid(row=0, column=0, sticky="ew", pady=(16, 10))
        tk.Label(
            header,
            text="Muestra de base de datos para IA",
            bg=COLORS["bg"],
            fg=COLORS["text"],
            font=("Arial", 21, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Conecta en modo de lectura, selecciona bases y tablas y genera "
                f"{OUTPUT_FILE_NAME} con estructura y hasta {MAX_SAMPLE_ROWS} filas por tabla."
            ),
            bg=COLORS["bg"],
            fg=COLORS["muted"],
            font=("Arial", 11),
            anchor="w",
        ).pack(fill=tk.X, pady=(4, 0))

        self.views = ttk.Notebook(self.root, style="Sample.TNotebook")
        self.views.grid(row=2, column=0, sticky="nsew", padx=20)

        self.connection_view = tk.Frame(self.views, bg=COLORS["bg"])
        self.connection_view.grid_columnconfigure(0, weight=1)
        self.views.add(self.connection_view, text="1. Datos de conexión")

        self.functionality_view = tk.Frame(self.views, bg=COLORS["bg"])
        self.functionality_view.grid_columnconfigure(0, weight=1)
        self.functionality_view.grid_rowconfigure(0, weight=1)
        self.views.add(self.functionality_view, text="2. Selección y generación")

        connection = self._panel(self.connection_view, padx=14, pady=12)
        connection.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        for column in (1, 3, 5):
            connection.grid_columnconfigure(column, weight=1)
        self._label(connection, "Host").grid(row=0, column=0, sticky="w")
        self._entry(connection, self.host_var).grid(row=0, column=1, sticky="ew", padx=(8, 16), ipady=6)
        self._label(connection, "Puerto").grid(row=0, column=2, sticky="w")
        self._entry(connection, self.port_var, width=8).grid(row=0, column=3, sticky="ew", padx=(8, 16), ipady=6)
        self._label(connection, "Usuario").grid(row=0, column=4, sticky="w")
        self._entry(connection, self.user_var).grid(row=0, column=5, sticky="ew", padx=(8, 0), ipady=6)

        self._label(connection, "Contraseña").grid(row=1, column=0, sticky="w", pady=(10, 0))
        password_box = tk.Frame(connection, bg=COLORS["panel"])
        password_box.grid(row=1, column=1, sticky="ew", padx=(8, 16), pady=(10, 0))
        password_box.grid_columnconfigure(0, weight=1)
        self.password_entry = self._entry(password_box, self.password_var, show="•")
        self.password_entry.grid(row=0, column=0, sticky="ew", ipady=6)
        ttk.Checkbutton(
            password_box,
            text="Ver",
            variable=self.show_password_var,
            command=self._toggle_password,
        ).grid(row=0, column=1, padx=(6, 0))

        ssl_box = tk.Frame(connection, bg=COLORS["panel"])
        ssl_box.grid(row=1, column=2, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Checkbutton(ssl_box, text="Usar SSL/TLS", variable=self.use_ssl_var).pack(side=tk.LEFT)
        tk.Label(
            ssl_box,
            text="(el PEM es opcional)",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9),
        ).pack(side=tk.LEFT, padx=(5, 0))

        self._label(connection, "CA / certificado PEM").grid(row=1, column=4, sticky="w", pady=(10, 0))
        pem_box = tk.Frame(connection, bg=COLORS["panel"])
        pem_box.grid(row=1, column=5, sticky="ew", padx=(8, 0), pady=(10, 0))
        pem_box.grid_columnconfigure(0, weight=1)
        self._entry(pem_box, self.pem_path_var).grid(row=0, column=0, sticky="ew", ipady=6)
        ttk.Button(pem_box, text="PEM…", command=self._browse_pem, style="Secondary.TButton").grid(row=0, column=1, padx=(7, 0))

        tk.Label(
            connection,
            text=(
                "Los ajustes, incluida la contraseña, se guardan solo en el fichero local privado "
                "data/python_scripts.json para restaurarlos en la siguiente ejecución."
            ),
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9),
            anchor="w",
        ).grid(row=2, column=0, columnspan=5, sticky="ew", pady=(12, 0))
        self.connect_button = ttk.Button(connection, text="Conectar", command=self.connect, style="Primary.TButton")
        self.connect_button.grid(row=2, column=5, sticky="e", pady=(10, 0))

        body = tk.PanedWindow(
            self.functionality_view,
            orient=tk.HORIZONTAL,
            bg=COLORS["bg"],
            bd=0,
            sashwidth=7,
            showhandle=False,
        )
        body.grid(row=0, column=0, sticky="nsew", pady=(0, 12))

        left = self._panel(body, padx=13, pady=13)
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(3, weight=1)
        tk.Label(
            left,
            text="Bases de datos y tablas",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Arial", 14, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew")
        tk.Label(
            left,
            textvariable=self.selection_summary_var,
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 10),
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", pady=(3, 8))
        selection_buttons = tk.Frame(left, bg=COLORS["panel"])
        selection_buttons.grid(row=2, column=0, sticky="ew", pady=(0, 9))
        selection_buttons.grid_columnconfigure(0, weight=1)
        selection_buttons.grid_columnconfigure(1, weight=1)
        self.select_all_button = ttk.Button(
            selection_buttons,
            text="Seleccionar todo",
            command=self.select_all,
            style="Secondary.TButton",
        )
        self.select_all_button.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.clear_button = ttk.Button(
            selection_buttons,
            text="Deseleccionar todo",
            command=self.clear_selection,
            style="Secondary.TButton",
        )
        self.clear_button.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        tree_box = tk.Frame(left, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border"])
        tree_box.grid(row=3, column=0, sticky="nsew")
        tree_box.grid_columnconfigure(0, weight=1)
        tree_box.grid_rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(tree_box, show="tree", style="Sample.Treeview", selectmode="browse")
        tree_scroll = ttk.Scrollbar(tree_box, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        self.tree.bind("<space>", self._on_tree_space)
        body.add(left, minsize=330, width=420)

        right = self._panel(body, padx=15, pady=15)
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(3, weight=1)
        self._label(right, "Carpeta de salida").grid(row=0, column=0, sticky="w")
        output_box = tk.Frame(right, bg=COLORS["panel"])
        output_box.grid(row=1, column=0, sticky="ew", pady=(6, 7))
        output_box.grid_columnconfigure(0, weight=1)
        self._entry(output_box, self.output_directory_var).grid(row=0, column=0, sticky="ew", ipady=7)
        ttk.Button(output_box, text="Elegir…", command=self._browse_output_directory, style="Secondary.TButton").grid(
            row=0, column=1, padx=(8, 0)
        )
        tk.Label(
            right,
            text=f"Se escribirá siempre el fichero {OUTPUT_FILE_NAME} dentro de esa carpeta.",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9),
            anchor="w",
        ).grid(row=2, column=0, sticky="ew", pady=(0, 12))

        message_panel = tk.Frame(right, bg=COLORS["panel"])
        message_panel.grid(row=3, column=0, sticky="nsew")
        message_panel.grid_columnconfigure(0, weight=1)
        message_panel.grid_rowconfigure(1, weight=1)
        tk.Label(
            message_panel,
            text="Mensaje para la IA",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Arial", 14, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 7))
        text_box = tk.Frame(message_panel, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border"])
        text_box.grid(row=1, column=0, sticky="nsew")
        text_box.grid_columnconfigure(0, weight=1)
        text_box.grid_rowconfigure(0, weight=1)
        self.ai_message = tk.Text(
            text_box,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            bd=0,
            wrap=tk.WORD,
            undo=True,
            padx=10,
            pady=10,
            font=("Arial", 12),
        )
        message_scroll = ttk.Scrollbar(text_box, orient=tk.VERTICAL, command=self.ai_message.yview)
        self.ai_message.configure(yscrollcommand=message_scroll.set)
        self.ai_message.grid(row=0, column=0, sticky="nsew")
        message_scroll.grid(row=0, column=1, sticky="ns")
        self.ai_message.insert("1.0", str(self.config.get("ai_message") or DEFAULT_AI_MESSAGE))
        tk.Label(
            message_panel,
            text="Al pulsar Imprimir Muestra, este mensaje se copiará exactamente al portapapeles.",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9),
            anchor="w",
        ).grid(row=2, column=0, sticky="ew", pady=(7, 0))

        actions = tk.Frame(right, bg=COLORS["panel"])
        actions.grid(row=4, column=0, sticky="ew", pady=(14, 0))
        actions.grid_columnconfigure(0, weight=1)
        self.progress_bar = ttk.Progressbar(actions, mode="indeterminate", style="Sample.Horizontal.TProgressbar")
        self.progress_bar.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.cancel_button = ttk.Button(actions, text="Cancelar", command=self.cancel_export, style="Danger.TButton")
        self.cancel_button.grid(row=0, column=1, padx=(0, 8))
        self.export_button = ttk.Button(
            actions,
            text="Imprimir Muestra",
            command=self.print_sample,
            style="Primary.TButton",
        )
        self.export_button.grid(row=0, column=2)
        body.add(right, minsize=590)

        status = tk.Label(
            self.root,
            textvariable=self.status_var,
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            anchor="w",
            padx=14,
            pady=9,
            highlightthickness=1,
            highlightbackground=COLORS["border"],
            font=("Arial", 10),
        )
        status.grid(row=3, column=0, sticky="ew", padx=20, pady=(12, 16))

    @staticmethod
    def _panel(parent: tk.Widget, *, padx: int, pady: int) -> tk.Frame:
        return tk.Frame(
            parent,
            bg=COLORS["panel"],
            padx=padx,
            pady=pady,
            highlightthickness=1,
            highlightbackground=COLORS["border"],
        )

    @staticmethod
    def _label(parent: tk.Widget, text: str) -> tk.Label:
        return tk.Label(parent, text=text, bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 10, "bold"))

    @staticmethod
    def _entry(
        parent: tk.Widget,
        variable: tk.StringVar,
        *,
        width: int = 20,
        show: str = "",
    ) -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=variable,
            width=width,
            show=show,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=COLORS["border"],
            highlightcolor=COLORS["accent"],
            font=("Arial", 11),
        )

    def _toggle_password(self) -> None:
        self.password_entry.configure(show="" if self.show_password_var.get() else "•")

    def _browse_pem(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root,
            title="Seleccionar certificado CA / PEM",
            filetypes=(("Certificados PEM", "*.pem *.crt *.cer"), ("Todos los archivos", "*.*")),
        )
        if path:
            self.pem_path_var.set(path)

    def _browse_output_directory(self) -> None:
        initial = Path(self.output_directory_var.get()).expanduser()
        path = filedialog.askdirectory(
            parent=self.root,
            title="Seleccionar carpeta para muestras_bbdd.txt",
            initialdir=str(initial if initial.is_dir() else default_documents_directory()),
        )
        if path:
            self.output_directory_var.set(path)
            self._save_config(silent=True)

    def _current_settings(self) -> ConnectionSettings:
        try:
            port = int(self.port_var.get().strip())
        except ValueError:
            port = 0
        return validate_connection_settings(
            ConnectionSettings(
                host=self.host_var.get(),
                port=port,
                user=self.user_var.get(),
                password=self.password_var.get(),
                use_ssl=self.use_ssl_var.get(),
                pem_path=self.pem_path_var.get(),
            )
        )

    def _config_payload(self) -> dict[str, Any]:
        try:
            message = self.ai_message.get("1.0", "end-1c")
        except tk.TclError:
            message = str(self.config.get("ai_message") or DEFAULT_AI_MESSAGE)
        return {
            "host": self.host_var.get().strip(),
            "port": self.port_var.get().strip() or "3306",
            "user": self.user_var.get().strip(),
            "password": self.password_var.get(),
            "use_ssl": self.use_ssl_var.get(),
            "pem_path": self.pem_path_var.get().strip(),
            "output_directory": self.output_directory_var.get().strip(),
            "ai_message": message,
        }

    def _save_config(self, *, silent: bool = False) -> bool:
        try:
            self.config = self._config_payload()
            set_view_config(CONFIG_KEY, self.config)
            return True
        except Exception as exc:
            if not silent:
                messagebox.showwarning(
                    "No se pudieron guardar los ajustes",
                    f"La herramienta puede continuar, pero no se restaurarán los datos la próxima vez.\n\n{exc}",
                    parent=self.root,
                )
            return False

    def connect(self) -> None:
        if self.busy_kind:
            return
        try:
            settings = self._current_settings()
        except Exception as exc:
            messagebox.showerror("Datos de conexión incompletos", str(exc), parent=self.root)
            return
        self._save_config()
        self.connected_settings = None
        self.selection.set_catalog({}, select_all=False)
        self._populate_tree()
        self.status_var.set(f"Conectando con {settings.host}:{settings.port}…")
        self._start_worker(
            "connect",
            lambda: load_catalog(settings),
            lambda catalog: self._catalog_loaded(settings, catalog),
        )

    def _catalog_loaded(
        self,
        settings: ConnectionSettings,
        catalog: dict[str, tuple[TableInfo, ...]],
    ) -> None:
        self.connected_settings = settings
        self.selection.set_catalog(catalog, select_all=True)
        self._populate_tree()
        database_count = len(catalog)
        table_count = sum(len(tables) for tables in catalog.values())
        self.status_var.set(
            f"Conexión correcta: {database_count} bases y {table_count} tablas/vistas visibles; todas seleccionadas."
        )
        self.views.select(self.functionality_view)

    def _populate_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.tree_targets.clear()
        for database_index, (schema, tables) in enumerate(self.selection.catalog.items()):
            database_iid = f"db:{database_index}"
            self.tree.insert("", tk.END, iid=database_iid, text="", open=True)
            self.tree_targets[database_iid] = ("database", schema, "")
            for table_index, table in enumerate(tables):
                table_iid = f"table:{database_index}:{table_index}"
                self.tree.insert(database_iid, tk.END, iid=table_iid, text="")
                self.tree_targets[table_iid] = ("table", schema, table.name)
        self._refresh_tree_labels()

    def _refresh_tree_labels(self) -> None:
        for iid, (kind, schema, table_name) in self.tree_targets.items():
            if kind == "database":
                state = self.selection.database_state(schema)
                checkbox = CHECKED if state == "all" else PARTIAL if state == "partial" else UNCHECKED
                count = len(self.selection.catalog.get(schema, ()))
                self.tree.item(iid, text=f"{checkbox} {schema} ({count})")
            else:
                selected = self.selection.table_selected(schema, table_name)
                table_info = next(
                    (item for item in self.selection.catalog.get(schema, ()) if item.name == table_name),
                    None,
                )
                suffix = " [VISTA]" if table_info and "VIEW" in table_info.table_type.upper() else ""
                self.tree.item(iid, text=f"{CHECKED if selected else UNCHECKED} {table_name}{suffix}")
        self._update_selection_summary()
        self._set_busy(self.busy_kind)

    def _update_selection_summary(self) -> None:
        selected_databases, total_databases, selected_tables, total_tables = self.selection.counts()
        self.selection_summary_var.set(
            f"{selected_databases}/{total_databases} bases · {selected_tables}/{total_tables} tablas o vistas"
        )

    def _on_tree_click(self, event: tk.Event) -> str | None:
        iid = self.tree.identify_row(event.y)
        element = self.tree.identify("element", event.x, event.y)
        if not iid or "indicator" in element:
            return None
        self.tree.selection_set(iid)
        self._toggle_tree_item(iid)
        return "break"

    def _on_tree_space(self, _event: tk.Event) -> str:
        selected = self.tree.selection()
        if selected:
            self._toggle_tree_item(selected[0])
        return "break"

    def _toggle_tree_item(self, iid: str) -> None:
        target = self.tree_targets.get(iid)
        if not target or self.busy_kind:
            return
        kind, schema, table_name = target
        if kind == "database":
            self.selection.toggle_database(schema)
        else:
            self.selection.toggle_table(schema, table_name)
        self._refresh_tree_labels()

    def select_all(self) -> None:
        if self.busy_kind:
            return
        self.selection.select_all()
        self._refresh_tree_labels()

    def clear_selection(self) -> None:
        if self.busy_kind:
            return
        self.selection.clear()
        self._refresh_tree_labels()

    def print_sample(self) -> None:
        if self.busy_kind:
            return
        selected_catalog = self.selection.selected_catalog()
        if not selected_catalog:
            messagebox.showwarning(
                "No hay bases seleccionadas",
                "Selecciona al menos una base de datos o una tabla antes de imprimir la muestra.",
                parent=self.root,
            )
            return
        try:
            settings = self._current_settings()
            if self.connected_settings is None or settings != self.connected_settings:
                raise ValueError(
                    "Los datos de conexión han cambiado desde la última carga. Pulsa Conectar de nuevo "
                    "antes de imprimir la muestra."
                )
            output_directory_text = self.output_directory_var.get().strip()
            if not output_directory_text:
                raise ValueError("Debes indicar una carpeta de salida.")
            output_directory = Path(output_directory_text).expanduser()
        except Exception as exc:
            messagebox.showerror("No se puede imprimir la muestra", str(exc), parent=self.root)
            return

        message = self.ai_message.get("1.0", "end-1c")
        self.root.clipboard_clear()
        self.root.clipboard_append(message)
        self.root.update_idletasks()
        self._save_config()
        self.cancel_event = threading.Event()

        def work() -> ExportResult:
            exporter = MySqlSampleExporter(
                settings,
                cancel_event=self.cancel_event,
                progress=lambda current, total, text: self.worker_messages.put(
                    ("progress", (current, total, text))
                ),
            )
            return exporter.export(selected_catalog, output_directory)

        self.status_var.set("Mensaje copiado al portapapeles. Preparando la muestra…")
        self._start_worker("export", work, self._export_finished)

    def _export_finished(self, result: ExportResult) -> None:
        warning_text = f" · {len(result.warnings)} incidencias anotadas" if result.warnings else ""
        self.status_var.set(
            f"Muestra creada: {result.path} · {result.table_count} tablas · "
            f"{result.sampled_row_count} filas{warning_text}. Mensaje copiado."
        )
        messagebox.showinfo(
            "Muestra creada",
            f"Se ha creado:\n{result.path}\n\n"
            f"Bases: {result.database_count}\n"
            f"Tablas o vistas: {result.table_count}\n"
            f"Filas incluidas: {result.sampled_row_count}\n"
            f"Incidencias anotadas: {len(result.warnings)}\n\n"
            "El mensaje para la IA está en el portapapeles.",
            parent=self.root,
        )

    def cancel_export(self) -> None:
        if self.busy_kind != "export":
            return
        self.cancel_event.set()
        self.status_var.set("Cancelación solicitada; se detendrá después de la consulta actual…")
        self.cancel_button.configure(state=tk.DISABLED)

    def _start_worker(self, kind: str, work: Callable[[], Any], done: Callable[[Any], None]) -> None:
        self._set_busy(kind)

        def target() -> None:
            try:
                result = work()
            except ExportCancelled as exc:
                self.worker_messages.put(("cancelled", (kind, exc)))
            except Exception as exc:
                self.worker_messages.put(("error", (kind, exc)))
            else:
                self.worker_messages.put(("done", (kind, done, result)))

        threading.Thread(target=target, daemon=True, name=f"muestra-bbdd-{kind}").start()

    def _poll_worker_messages(self) -> None:
        if self.closed:
            return
        try:
            while True:
                event, payload = self.worker_messages.get_nowait()
                if event == "progress":
                    _current, _total, text = payload
                    self.status_var.set(text)
                    continue
                if event == "done":
                    _kind, done, result = payload
                    self._set_busy("")
                    done(result)
                    continue
                if event == "cancelled":
                    self._set_busy("")
                    self.status_var.set("Exportación cancelada. El fichero anterior, si existía, no se ha modificado.")
                    continue
                if event == "error":
                    kind, error = payload
                    self._set_busy("")
                    action = "conectar" if kind == "connect" else "crear la muestra"
                    self.status_var.set(f"Error al {action}: {compact_error(error)}")
                    messagebox.showerror(
                        "Error de base de datos" if kind == "connect" else "Error al imprimir la muestra",
                        str(error),
                        parent=self.root,
                    )
        except queue.Empty:
            pass
        if not self.closed:
            self.root.after(100, self._poll_worker_messages)

    def _set_busy(self, kind: str) -> None:
        self.busy_kind = kind
        busy = bool(kind)
        has_catalog = bool(self.selection.catalog)
        has_selection = bool(self.selection.selected_catalog())
        self.connect_button.configure(state=tk.DISABLED if busy else tk.NORMAL)
        self.select_all_button.configure(state=tk.DISABLED if busy or not has_catalog else tk.NORMAL)
        self.clear_button.configure(state=tk.DISABLED if busy or not has_catalog else tk.NORMAL)
        self.export_button.configure(state=tk.DISABLED if busy or not has_selection else tk.NORMAL)
        self.cancel_button.configure(state=tk.NORMAL if kind == "export" else tk.DISABLED)
        if busy:
            self.progress_bar.start(12)
        else:
            self.progress_bar.stop()

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        if self.closed:
            return
        self.closed = True
        self.cancel_event.set()
        self._save_config(silent=True)
        self.root.destroy()


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Abre el generador gráfico de muestras de bases de datos MySQL para IA."
    )
    parser.add_argument(
        "--output-dir",
        default="",
        help=f"Carpeta inicial para {OUTPUT_FILE_NAME}; por defecto se restaura la anterior o ~/Documents.",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> None:
    args = parse_args(argv)
    root = tk.Tk()
    DatabaseSampleWindow(root, output_directory=args.output_dir)
    root.mainloop()


if __name__ == "__main__":
    main()
