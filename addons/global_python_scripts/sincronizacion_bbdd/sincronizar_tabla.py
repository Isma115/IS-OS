#!/usr/bin/env python3
"""App Tkinter para generar SQL de sincronizacion entre dos tablas MySQL."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import tempfile
import threading
import time
import traceback
from decimal import Decimal
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Any

import pymysql
from pymysql.constants import CLIENT
from dotenv import dotenv_values


IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
REQUIRED_ENV = ("AZURE_MYSQL_HOST",)
TRUTHY = {"1", "true", "yes", "on"}
GEOMETRY_WKT_COLUMNS = {"geometrygood"}
SPATIAL_DATA_TYPES = {
    "geometry",
    "point",
    "linestring",
    "polygon",
    "multipoint",
    "multilinestring",
    "multipolygon",
    "geometrycollection",
}
FULL_CHECK_SECTIONS = (
    ("data", "Datos"),
    ("tables", "Tablas"),
    ("columns", "Columnas"),
    ("triggers", "Triggers"),
    ("procedures", "Procedimientos"),
    ("functions", "Funciones"),
    ("views", "Vistas"),
    ("events", "Eventos"),
)
SIDE_BY_SIDE_COMPARISON_SECTIONS = {"triggers", "procedures", "functions", "views", "events"}


def validate_identifier(value: str, label: str) -> str:
    text = (value or "").strip()
    if not text or not IDENT_RE.fullmatch(text):
        raise ValueError(f"{label} invalido: {value!r}")
    return text


def split_schema_table(full_name: str, default_schema: str, label: str) -> tuple[str, str]:
    text = (full_name or "").strip()
    if not text:
        raise ValueError(f"{label}: debes indicar una tabla.")
    parts = text.split(".")
    if len(parts) == 1:
        schema = validate_identifier(default_schema, f"{label} schema")
        table = validate_identifier(parts[0], f"{label} tabla")
    elif len(parts) == 2:
        schema = validate_identifier(parts[0], f"{label} schema")
        table = validate_identifier(parts[1], f"{label} tabla")
    else:
        raise ValueError(f"{label}: formato invalido {full_name!r}. Usa tabla o schema.tabla.")
    return schema, table


def q_ident(identifier: str) -> str:
    checked = validate_identifier(identifier, "Identificador SQL")
    return f"`{checked}`"


def q_table(schema: str, table: str) -> str:
    return f"{q_ident(schema)}.{q_ident(table)}"


def q_metadata_name(identifier: str) -> str:
    return f"`{str(identifier).replace('`', '``')}`"


def q_metadata_object(schema: str, name: str) -> str:
    return f"{q_metadata_name(schema)}.{q_metadata_name(name)}"


def is_geometry_wkt_column(column: str, geometry_columns: set[str] | None = None) -> bool:
    normalized = column.strip().lower()
    if normalized in GEOMETRY_WKT_COLUMNS:
        return True
    return bool(geometry_columns and normalized in geometry_columns)


def normalize_geometry_wkt(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None

    if text.upper().startswith("SRID=") and ";" in text:
        text = text.split(";", 1)[1].strip()
    upper = text.upper()

    if upper == "POLYGON EMPTY":
        return "MULTIPOLYGON EMPTY"
    if upper.startswith("POLYGON"):
        coords = text[len("POLYGON") :].strip()
        if coords:
            return f"MULTIPOLYGON {coords}"
    if upper.startswith("MULTIPOLYGON"):
        return text
    return text


def geometry_wkt_and_srid(value: Any, default_srid: int = 4326) -> tuple[str | None, int]:
    if value is None:
        return None, default_srid

    text = str(value).strip()
    srid = default_srid
    if text.upper().startswith("SRID=") and ";" in text:
        srid_text, text = text.split(";", 1)
        text = text.strip()
        try:
            srid = int(srid_text.split("=", 1)[1])
        except (IndexError, TypeError, ValueError):
            srid = default_srid

    return normalize_geometry_wkt(text), srid


def value_for_compare(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, dt.datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, bytes):
        return value.hex()
    return value


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float, Decimal)):
        return str(value)
    if isinstance(value, dt.datetime):
        text = value.isoformat(sep=" ")
    elif isinstance(value, (dt.date, dt.time)):
        text = value.isoformat()
    elif isinstance(value, bytes):
        return "X'" + value.hex() + "'"
    else:
        text = str(value)
    escaped = text.replace("\\", "\\\\").replace("'", "''")
    return f"'{escaped}'"


def sql_value_for_column(column: str, value: Any, geometry_columns: set[str] | None = None) -> str:
    if is_geometry_wkt_column(column, geometry_columns):
        wkt, srid = geometry_wkt_and_srid(value)
        if not wkt:
            return "NULL"
        return f"ST_GeomFromText({sql_literal(wkt)}, {srid})"
    return sql_literal(value)


def values_equal_for_column(
    column: str,
    src_value: Any,
    tgt_value: Any,
    geometry_columns: set[str] | None = None,
) -> bool:
    if is_geometry_wkt_column(column, geometry_columns):
        return geometry_wkt_and_srid(src_value) == geometry_wkt_and_srid(tgt_value)
    return value_for_compare(src_value) == value_for_compare(tgt_value)


def sql_predicate_eq(column: str, value: Any) -> str:
    col = q_ident(column)
    if value is None:
        return f"{col} IS NULL"
    return f"{col} = {sql_literal(value)}"


def sql_key_predicate(row: dict[str, Any], key_columns: list[str]) -> str:
    return " AND ".join(sql_predicate_eq(col, row.get(col)) for col in key_columns)


def sql_parenthesized_or(predicates: list[str]) -> str:
    return " OR ".join(f"({predicate})" for predicate in predicates)


def strip_full_line_sql_comments(sql_text: str) -> str:
    return "\n".join(line for line in sql_text.splitlines() if not line.lstrip().startswith("--"))


def split_sql_script(sql_text: str) -> list[str]:
    text = strip_full_line_sql_comments(sql_text)
    statements: list[str] = []
    current: list[str] = []
    quote: str | None = None
    escaped = False
    index = 0

    while index < len(text):
        char = text[index]
        next_char = text[index + 1] if index + 1 < len(text) else ""

        if quote:
            current.append(char)
            if quote in ("'", '"') and char == "\\" and not escaped:
                escaped = True
                index += 1
                continue
            if char == quote and not escaped:
                quote = None
            else:
                escaped = False
            index += 1
            continue

        if char in ("'", '"', "`"):
            quote = char
            current.append(char)
            index += 1
            continue

        if char == "/" and next_char == "*":
            end = text.find("*/", index + 2)
            if end == -1:
                break
            index = end + 2
            continue

        if char == "#":
            end = text.find("\n", index + 1)
            if end == -1:
                break
            index = end + 1
            continue

        if char == "-" and next_char == "-":
            after = text[index + 2] if index + 2 < len(text) else ""
            if not after or after.isspace():
                end = text.find("\n", index + 2)
                if end == -1:
                    break
                index = end + 1
                continue

        if char == ";":
            statement = "".join(current).strip()
            if statement:
                statements.append(statement)
            current = []
            index += 1
            continue

        current.append(char)
        index += 1

    tail = "".join(current).strip()
    if tail:
        statements.append(tail)
    return statements


def split_top_level_commas(text: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    quote: str | None = None
    escaped = False
    depth = 0

    for char in text:
        if quote:
            current.append(char)
            if quote in ("'", '"') and char == "\\" and not escaped:
                escaped = True
                continue
            if char == quote and not escaped:
                quote = None
            else:
                escaped = False
            continue

        if char in ("'", '"', "`"):
            quote = char
            current.append(char)
            continue

        if char == "(":
            depth += 1
        elif char == ")" and depth > 0:
            depth -= 1

        if char == "," and depth == 0:
            part = "".join(current).strip()
            if part:
                parts.append(part)
            current = []
            continue

        current.append(char)

    part = "".join(current).strip()
    if part:
        parts.append(part)
    return parts


def split_top_level_or(text: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    quote: str | None = None
    escaped = False
    depth = 0
    index = 0

    while index < len(text):
        char = text[index]

        if quote:
            current.append(char)
            if quote in ("'", '"') and char == "\\" and not escaped:
                escaped = True
                index += 1
                continue
            if char == quote and not escaped:
                quote = None
            else:
                escaped = False
            index += 1
            continue

        if char in ("'", '"', "`"):
            quote = char
            current.append(char)
            index += 1
            continue

        if char == "(":
            depth += 1
        elif char == ")" and depth > 0:
            depth -= 1

        if (
            depth == 0
            and text[index : index + 2].upper() == "OR"
            and (index == 0 or not (text[index - 1].isalnum() or text[index - 1] == "_"))
            and (index + 2 == len(text) or not (text[index + 2].isalnum() or text[index + 2] == "_"))
        ):
            part = "".join(current).strip()
            if part:
                parts.append(part)
            current = []
            index += 2
            continue

        current.append(char)
        index += 1

    part = "".join(current).strip()
    if part:
        parts.append(part)
    return parts


def chunked(values: list[str], size: int) -> list[list[str]]:
    chunk_size = max(1, size)
    return [values[index : index + chunk_size] for index in range(0, len(values), chunk_size)]


def env_int(env: dict[str, Any], name: str, default: int) -> int:
    try:
        value = int(str(env.get(name, "") or "").strip())
    except ValueError:
        return default
    return value if value > 0 else default


def find_top_level_keyword(text: str, keyword: str) -> int:
    quote: str | None = None
    escaped = False
    depth = 0
    upper_keyword = keyword.upper()
    keyword_len = len(upper_keyword)
    index = 0

    while index < len(text):
        char = text[index]

        if quote:
            if quote in ("'", '"') and char == "\\" and not escaped:
                escaped = True
                index += 1
                continue
            if char == quote and not escaped:
                quote = None
            else:
                escaped = False
            index += 1
            continue

        if char in ("'", '"', "`"):
            quote = char
            index += 1
            continue

        if char == "(":
            depth += 1
            index += 1
            continue
        if char == ")" and depth > 0:
            depth -= 1
            index += 1
            continue

        if (
            depth == 0
            and text[index : index + keyword_len].upper() == upper_keyword
            and (index == 0 or not (text[index - 1].isalnum() or text[index - 1] == "_"))
            and (
                index + keyword_len == len(text)
                or not (text[index + keyword_len].isalnum() or text[index + keyword_len] == "_")
            )
        ):
            return index

        index += 1

    return -1


def is_transaction_control_statement(statement: str) -> bool:
    normalized = statement.strip().rstrip(";").strip().upper()
    return normalized in {"START TRANSACTION", "BEGIN", "COMMIT", "ROLLBACK"}


def split_statement_for_execution(statement: str, chunk_size: int) -> list[str]:
    text = statement.strip().rstrip(";").strip()
    if not text:
        return []

    size = max(1, chunk_size)
    upper = text.upper()

    if upper.startswith("DELETE FROM ") and " LIMIT " not in upper:
        where_index = find_top_level_keyword(text, "WHERE")
        if where_index != -1:
            prefix = text[: where_index + len("WHERE")].rstrip() + " "
            where_body = text[where_index + len("WHERE") :].strip()
            predicates = split_top_level_or(where_body)
            if len(predicates) > size:
                return [prefix + " OR ".join(group) for group in chunked(predicates, size)]

    if upper.startswith("INSERT INTO "):
        values_index = find_top_level_keyword(text, "VALUES")
        if values_index != -1:
            prefix = text[: values_index + len("VALUES")].rstrip()
            values_body = text[values_index + len("VALUES") :].strip()
            values_rows = split_top_level_commas(values_body)
            if len(values_rows) > size:
                return [prefix + "\n" + ",\n".join(group) for group in chunked(values_rows, size)]

    if upper.startswith("UPDATE ") and " LIMIT " not in upper:
        where_index = find_top_level_keyword(text, "WHERE")
        if where_index != -1:
            prefix = text[: where_index + len("WHERE")].rstrip() + " "
            where_body = text[where_index + len("WHERE") :].strip()
            predicates = split_top_level_or(where_body)
            if len(predicates) > size:
                return [prefix + " OR ".join(group) for group in chunked(predicates, size)]

    return [text]


def resolve_database(env: dict[str, Any], override: str) -> str:
    if override.strip():
        return validate_identifier(override.strip(), "Base de datos")
    db_name = str(env.get("AZURE_MYSQL_DATABASE_HS_IS") or env.get("AZURE_MYSQL_DATABASE") or "").strip()
    if not db_name:
        raise ValueError(
            "No hay base de datos en el .env. Usa AZURE_MYSQL_DATABASE_HS_IS/AZURE_MYSQL_DATABASE o rellena el campo BBDD."
        )
    return validate_identifier(db_name, "Base de datos")


def resolve_databases(env: dict[str, Any], override: str) -> list[str]:
    parts = [part.strip() for part in override.split(",") if part.strip()]
    if parts:
        return [validate_identifier(part, "Base de datos") for part in parts]
    return [resolve_database(env, "")]


def load_connection_env(env_file: str) -> dict[str, Any]:
    if not env_file:
        raise ValueError("Debes seleccionar un archivo .env.")
    path = Path(env_file).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"No existe el .env: {path}")

    env = dict(dotenv_values(path))
    missing = [name for name in REQUIRED_ENV if not str(env.get(name, "")).strip()]
    if missing:
        raise ValueError(f"Faltan variables en {path.name}: {', '.join(missing)}")

    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not user or not password:
        raise ValueError(
            f"Faltan credenciales en {path.name}. Requiere AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )

    env["_ENV_PATH"] = str(path)
    env["_MYSQL_HOST"] = str(env["AZURE_MYSQL_HOST"]).strip()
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


def connect_mysql(
    env: dict[str, Any],
    database: str | None,
    multi_statements: bool = False,
) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": env_int(env, "MYSQL_CONNECT_TIMEOUT", 10),
        "read_timeout": env_int(env, "MYSQL_READ_TIMEOUT", 600),
        "write_timeout": env_int(env, "MYSQL_WRITE_TIMEOUT", 600),
    }
    if database:
        kwargs["database"] = database
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    if multi_statements:
        kwargs["client_flag"] = CLIENT.MULTI_STATEMENTS
    conn = pymysql.connect(**kwargs)
    return conn, temp_pem


def fetch_databases(conn: pymysql.connections.Connection) -> list[str]:
    with conn.cursor() as cursor:
        cursor.execute("SHOW DATABASES")
        rows = cursor.fetchall()
    values: list[str] = []
    for row in rows:
        if not isinstance(row, dict) or not row:
            continue
        db_name = str(next(iter(row.values())))
        if IDENT_RE.fullmatch(db_name):
            values.append(db_name)
    return values


def fetch_tables(conn: pymysql.connections.Connection, schema: str) -> list[str]:
    sql = """
        SELECT TABLE_NAME
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s
          AND TABLE_TYPE = 'BASE TABLE'
        ORDER BY TABLE_NAME
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema,))
        rows = cursor.fetchall()
    return [str(row["TABLE_NAME"]) for row in rows]


def fetch_columns(conn: pymysql.connections.Connection, schema: str, table: str) -> list[str]:
    sql = """
        SELECT COLUMN_NAME
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
        ORDER BY ORDINAL_POSITION
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        rows = cursor.fetchall()
    return [str(row["COLUMN_NAME"]) for row in rows]


def normalize_metadata_sql(value: str) -> str:
    lines = [line.rstrip() for line in str(value or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    return "\n".join(lines).strip().rstrip(";")


def metadata_row_value(row: Any, *keys: str) -> str:
    if isinstance(row, dict):
        for key in keys:
            if key in row:
                return str(row.get(key) or "")
        values = list(row.values())
        return str(values[-1] if values else "")
    if isinstance(row, (list, tuple)):
        return str(row[-1] if row else "")
    return str(row or "")


def fetch_table_types(conn: pymysql.connections.Connection, schema: str) -> dict[str, str]:
    sql = """
        SELECT TABLE_NAME, TABLE_TYPE
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema,))
        rows = cursor.fetchall()
    return {str(row["TABLE_NAME"]): str(row["TABLE_TYPE"]) for row in rows}


def fetch_column_metadata_map(conn: pymysql.connections.Connection, schema: str, table: str) -> dict[str, str]:
    rows = fetch_column_definitions(conn, schema, table)
    metadata: dict[str, str] = {}
    for row in rows:
        name = str(row.get("COLUMN_NAME", ""))
        metadata[name] = json.dumps(row, sort_keys=True, default=str, ensure_ascii=False)
    return metadata


def fetch_trigger_metadata(conn: pymysql.connections.Connection, schemas: list[str], selected_tables: set[str]) -> dict[str, str]:
    if not schemas:
        return {}
    placeholders = ", ".join(["%s"] * len(schemas))
    sql = f"""
        SELECT TRIGGER_SCHEMA, TRIGGER_NAME, EVENT_OBJECT_SCHEMA, EVENT_OBJECT_TABLE
        FROM information_schema.TRIGGERS
        WHERE TRIGGER_SCHEMA IN ({placeholders})
        ORDER BY TRIGGER_SCHEMA, TRIGGER_NAME
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, tuple(schemas))
        rows = cursor.fetchall()

    objects: dict[str, str] = {}
    with conn.cursor() as cursor:
        for row in rows:
            event_table_key = f"{row['EVENT_OBJECT_SCHEMA']}.{row['EVENT_OBJECT_TABLE']}"
            if selected_tables and event_table_key not in selected_tables:
                continue
            schema = str(row["TRIGGER_SCHEMA"])
            name = str(row["TRIGGER_NAME"])
            cursor.execute(f"SHOW CREATE TRIGGER {q_metadata_object(schema, name)}")
            create_row = cursor.fetchone()
            objects[f"{schema}.{name}"] = normalize_metadata_sql(metadata_row_value(create_row, "SQL Original Statement"))
    return objects


def fetch_routine_metadata(
    conn: pymysql.connections.Connection,
    schemas: list[str],
    routine_type: str,
) -> dict[str, str]:
    if not schemas:
        return {}
    placeholders = ", ".join(["%s"] * len(schemas))
    sql = f"""
        SELECT ROUTINE_SCHEMA, ROUTINE_NAME
        FROM information_schema.ROUTINES
        WHERE ROUTINE_SCHEMA IN ({placeholders})
          AND ROUTINE_TYPE = %s
        ORDER BY ROUTINE_SCHEMA, ROUTINE_NAME
    """
    params = tuple(schemas) + (routine_type.upper(),)
    with conn.cursor() as cursor:
        cursor.execute(sql, params)
        rows = cursor.fetchall()

    objects: dict[str, str] = {}
    show_keyword = "PROCEDURE" if routine_type.upper() == "PROCEDURE" else "FUNCTION"
    create_key = "Create Procedure" if show_keyword == "PROCEDURE" else "Create Function"
    with conn.cursor() as cursor:
        for row in rows:
            schema = str(row["ROUTINE_SCHEMA"])
            name = str(row["ROUTINE_NAME"])
            cursor.execute(f"SHOW CREATE {show_keyword} {q_metadata_object(schema, name)}")
            create_row = cursor.fetchone()
            objects[f"{schema}.{name}"] = normalize_metadata_sql(metadata_row_value(create_row, create_key))
    return objects


def fetch_view_metadata(conn: pymysql.connections.Connection, schemas: list[str]) -> dict[str, str]:
    if not schemas:
        return {}
    placeholders = ", ".join(["%s"] * len(schemas))
    sql = f"""
        SELECT TABLE_SCHEMA, TABLE_NAME
        FROM information_schema.VIEWS
        WHERE TABLE_SCHEMA IN ({placeholders})
        ORDER BY TABLE_SCHEMA, TABLE_NAME
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, tuple(schemas))
        rows = cursor.fetchall()

    objects: dict[str, str] = {}
    with conn.cursor() as cursor:
        for row in rows:
            schema = str(row["TABLE_SCHEMA"])
            name = str(row["TABLE_NAME"])
            cursor.execute(f"SHOW CREATE VIEW {q_metadata_object(schema, name)}")
            create_row = cursor.fetchone()
            objects[f"{schema}.{name}"] = normalize_metadata_sql(metadata_row_value(create_row, "Create View"))
    return objects


def fetch_event_metadata(conn: pymysql.connections.Connection, schemas: list[str]) -> dict[str, str]:
    if not schemas:
        return {}
    placeholders = ", ".join(["%s"] * len(schemas))
    sql = f"""
        SELECT EVENT_SCHEMA, EVENT_NAME
        FROM information_schema.EVENTS
        WHERE EVENT_SCHEMA IN ({placeholders})
        ORDER BY EVENT_SCHEMA, EVENT_NAME
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, tuple(schemas))
        rows = cursor.fetchall()

    objects: dict[str, str] = {}
    with conn.cursor() as cursor:
        for row in rows:
            schema = str(row["EVENT_SCHEMA"])
            name = str(row["EVENT_NAME"])
            cursor.execute(f"SHOW CREATE EVENT {q_metadata_object(schema, name)}")
            create_row = cursor.fetchone()
            objects[f"{schema}.{name}"] = normalize_metadata_sql(metadata_row_value(create_row, "Create Event"))
    return objects


def diff_metadata_maps(title: str, source: dict[str, str], target: dict[str, str]) -> tuple[str, int]:
    lines = [title, "=" * len(title), ""]
    diff_count = 0

    source_keys = set(source)
    target_keys = set(target)
    only_source = sorted(source_keys - target_keys)
    only_target = sorted(target_keys - source_keys)
    changed = sorted(key for key in source_keys & target_keys if source[key] != target[key])

    if not only_source and not only_target and not changed:
        lines.append("Sin diferencias.")
        return "\n".join(lines) + "\n", 0

    if only_source:
        diff_count += len(only_source)
        lines.append("Solo en ORIGEN:")
        lines.extend(f"- {key}" for key in only_source)
        lines.append("")

    if only_target:
        diff_count += len(only_target)
        lines.append("Solo en DESTINO:")
        lines.extend(f"- {key}" for key in only_target)
        lines.append("")

    if changed:
        diff_count += len(changed)
        lines.append("Diferentes:")
        for key in changed:
            lines.append(f"- {key}")
            lines.append("  ORIGEN:")
            lines.extend(f"    {line}" for line in source[key].splitlines())
            lines.append("  DESTINO:")
            lines.extend(f"    {line}" for line in target[key].splitlines())
            lines.append("")

    lines.append("Resumen simplificado:")
    summary_parts = [
        f"{len(only_source)} solo en origen",
        f"{len(only_target)} solo en destino",
        f"{len(changed)} con definicion distinta",
    ]
    lines.append("- " + "; ".join(summary_parts) + ".")
    if only_source:
        lines.append(f"- Solo en origen: {', '.join(only_source)}.")
    if only_target:
        lines.append(f"- Solo en destino: {', '.join(only_target)}.")
    if changed:
        lines.append(f"- Con definicion distinta: {', '.join(changed)}.")

    return "\n".join(lines).rstrip() + "\n", diff_count


def table_exists(conn: pymysql.connections.Connection, schema: str, table: str) -> bool:
    sql = """
        SELECT COUNT(*) AS cnt
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND TABLE_TYPE = 'BASE TABLE'
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        row = cursor.fetchone()
    return bool(row and row.get("cnt", 0) > 0)


def fetch_create_table(conn: pymysql.connections.Connection, schema: str, table: str) -> str:
    sql = f"SHOW CREATE TABLE {q_ident(schema)}.{q_ident(table)}"
    with conn.cursor() as cursor:
        cursor.execute(sql)
        row = cursor.fetchone()
    if not row:
        raise ValueError(f"No se pudo obtener CREATE TABLE para {schema}.{table}")
    if isinstance(row, dict):
        return str(row.get("Create Table", ""))
    return str(row[1] if len(row) > 1 else row[0])


def qualify_create_table_sql(create_table_sql: str, schema: str, table: str) -> str:
    target = f"CREATE TABLE {q_table(schema, table)}"
    return re.sub(
        r"^CREATE\s+TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?(?:`[^`]+`\.)?`?[^`\s(]+`?",
        target,
        create_table_sql.strip(),
        count=1,
        flags=re.IGNORECASE,
    )


def fetch_column_definitions(conn: pymysql.connections.Connection, schema: str, table: str) -> list[dict[str, Any]]:
    sql = """
        SELECT
            COLUMN_NAME,
            ORDINAL_POSITION,
            COLUMN_DEFAULT,
            IS_NULLABLE,
            DATA_TYPE,
            CHARACTER_MAXIMUM_LENGTH,
            NUMERIC_PRECISION,
            NUMERIC_SCALE,
            CHARACTER_SET_NAME,
            COLLATION_NAME,
            COLUMN_TYPE,
            COLUMN_KEY,
            EXTRA,
            COLUMN_COMMENT
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
        ORDER BY ORDINAL_POSITION
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        rows = cursor.fetchall()
    return [dict(row) for row in rows]


def extract_geometry_columns(column_definitions: list[dict[str, Any]]) -> set[str]:
    geometry_columns: set[str] = set()
    for col_def in column_definitions:
        col_name = str(col_def.get("COLUMN_NAME", "")).strip()
        data_type = str(col_def.get("DATA_TYPE", "")).strip().lower()
        if col_name and (data_type in SPATIAL_DATA_TYPES or is_geometry_wkt_column(col_name)):
            geometry_columns.add(col_name.lower())
    return geometry_columns


def build_alter_table_add_columns(
    schema: str,
    table: str,
    missing_columns: list[dict[str, Any]],
    existing_columns: list[str],
) -> list[str]:
    statements: list[str] = []
    table_name = q_table(schema, table)

    for col_def in missing_columns:
        col_name = col_def["COLUMN_NAME"]
        col_type = col_def["COLUMN_TYPE"]
        is_nullable = col_def["IS_NULLABLE"] == "YES"
        default_value = col_def["COLUMN_DEFAULT"]
        extra = col_def.get("EXTRA", "") or ""
        comment = col_def.get("COLUMN_COMMENT", "") or ""
        charset = col_def.get("CHARACTER_SET_NAME")
        collation = col_def.get("COLLATION_NAME")

        parts: list[str] = [f"ADD COLUMN {q_ident(col_name)} {col_type}"]

        if charset and collation:
            parts.append(f"CHARACTER SET {charset} COLLATE {collation}")

        if not is_nullable:
            parts.append("NOT NULL")
        else:
            parts.append("NULL")

        if "DEFAULT_GENERATED" in extra.upper() or "VIRTUAL" in extra.upper() or "STORED" in extra.upper():
            pass
        elif default_value is not None:
            parts.append(f"DEFAULT {sql_literal(default_value)}")
        elif "auto_increment" in extra.lower():
            parts.append("AUTO_INCREMENT")

        if comment:
            escaped_comment = comment.replace("\\", "\\\\").replace("'", "''")
            parts.append(f"COMMENT '{escaped_comment}'")

        if existing_columns:
            last_col = existing_columns[-1]
            parts.append(f"AFTER {q_ident(last_col)}")
        else:
            parts.append("FIRST")

        statements.append(f"ALTER TABLE {table_name} {' '.join(parts)};")
        existing_columns.append(col_name)

    return statements


def fetch_primary_key_columns(conn: pymysql.connections.Connection, schema: str, table: str) -> list[str]:
    sql = """
        SELECT COLUMN_NAME
        FROM information_schema.KEY_COLUMN_USAGE
        WHERE TABLE_SCHEMA = %s
          AND TABLE_NAME = %s
          AND CONSTRAINT_NAME = 'PRIMARY'
        ORDER BY ORDINAL_POSITION
    """
    with conn.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        rows = cursor.fetchall()
    return [str(row["COLUMN_NAME"]) for row in rows]


def fetch_rows(
    conn: pymysql.connections.Connection,
    schema: str,
    table: str,
    columns: list[str],
    geometry_columns: set[str] | None = None,
    order_columns: list[str] | None = None,
    row_offset: int | None = None,
    row_limit: int | None = None,
) -> list[dict[str, Any]]:
    select_parts: list[str] = []
    for col in columns:
        quoted = q_ident(col)
        if is_geometry_wkt_column(col, geometry_columns):
            select_parts.append(
                f"CASE WHEN {quoted} IS NULL THEN NULL "
                f"ELSE CONCAT('SRID=', ST_SRID({quoted}), ';', ST_AsText({quoted})) END AS {quoted}"
            )
        else:
            select_parts.append(quoted)
    select_cols = ", ".join(select_parts)
    sql = f"SELECT {select_cols} FROM {q_table(schema, table)}"
    params: list[int] = []
    if order_columns:
        sql += " ORDER BY " + ", ".join(q_ident(col) for col in order_columns)
    if row_limit is not None:
        sql += " LIMIT %s"
        params.append(row_limit)
        if row_offset:
            sql += " OFFSET %s"
            params.append(row_offset)
    with conn.cursor() as cursor:
        if params:
            cursor.execute(sql, tuple(params))
        else:
            cursor.execute(sql)
        return list(cursor.fetchall())


def fetch_row_count(conn: pymysql.connections.Connection, schema: str, table: str) -> int:
    sql = f"SELECT COUNT(*) AS cnt FROM {q_table(schema, table)}"
    with conn.cursor() as cursor:
        cursor.execute(sql)
        row = cursor.fetchone()
    return int(row.get("cnt", 0)) if row else 0


def parse_key_columns(manual_keys: str, table_columns: list[str]) -> list[str]:
    if not manual_keys.strip():
        return []
    parsed = [col.strip() for col in manual_keys.split(",") if col.strip()]
    if not parsed:
        raise ValueError("Columnas clave vacias.")
    normalized = []
    existing = set(table_columns)
    for col in parsed:
        checked = validate_identifier(col, "Columna clave")
        if checked not in existing:
            raise ValueError(f"La columna clave {checked!r} no existe en la tabla.")
        normalized.append(checked)
    return normalized


def row_key(row: dict[str, Any], key_columns: list[str]) -> tuple[Any, ...]:
    return tuple(value_for_compare(row.get(col)) for col in key_columns)


def split_row_differences_by_key(
    source_rows: list[dict[str, Any]],
    target_rows: list[dict[str, Any]],
    key_columns: list[str],
) -> tuple[
    dict[tuple[Any, ...], dict[str, Any]],
    dict[tuple[Any, ...], dict[str, Any]],
    list[tuple[Any, ...]],
    list[tuple[Any, ...]],
    list[tuple[Any, ...]],
]:
    source_by_key = {row_key(row, key_columns): row for row in source_rows}
    target_by_key = {row_key(row, key_columns): row for row in target_rows}

    source_keys = set(source_by_key)
    target_keys = set(target_by_key)
    only_source = sorted(source_keys - target_keys)
    only_target = sorted(target_keys - source_keys)
    both = sorted(source_keys & target_keys)

    return source_by_key, target_by_key, only_source, only_target, both


def changed_columns_for_row(
    src_row: dict[str, Any],
    tgt_row: dict[str, Any],
    compare_columns: list[str],
    force_update_columns: set[str] | None = None,
    geometry_columns: set[str] | None = None,
) -> list[str]:
    forced = force_update_columns or set()
    return [
        col
        for col in compare_columns
        if col in forced or not values_equal_for_column(col, src_row.get(col), tgt_row.get(col), geometry_columns)
    ]


def build_sql_diff(
    source_rows: list[dict[str, Any]],
    target_rows: list[dict[str, Any]],
    schema_target: str,
    table_target: str,
    all_columns: list[str],
    key_columns: list[str],
    force_update_columns: set[str] | None = None,
    geometry_columns: set[str] | None = None,
    limit_records: int | None = None,
    delete_one_by_one: bool = False,
    insert_one_by_one: bool = False,
    update_one_by_one: bool = False,
) -> tuple[list[str], dict[str, int]]:
    source_by_key, target_by_key, only_source, only_target, both = split_row_differences_by_key(
        source_rows=source_rows,
        target_rows=target_rows,
        key_columns=key_columns,
    )

    non_key_columns = [col for col in all_columns if col not in key_columns]
    changed_rows: list[tuple[dict[str, Any], dict[str, Any], list[str]]] = []
    for key in both:
        src_row = source_by_key[key]
        tgt_row = target_by_key[key]
        changed_cols = changed_columns_for_row(
            src_row,
            tgt_row,
            non_key_columns,
            force_update_columns=force_update_columns,
            geometry_columns=geometry_columns,
        )
        if not changed_cols:
            continue
        changed_rows.append((src_row, tgt_row, changed_cols))

    total_deletes = len(only_target)
    total_inserts = len(only_source)
    total_updates = len(changed_rows)

    if limit_records is not None:
        remaining = max(limit_records, 0)
        limited_only_target = only_target[:remaining]
        remaining -= len(limited_only_target)
        limited_only_source = only_source[:remaining]
        remaining -= len(limited_only_source)
        limited_changed_rows = changed_rows[:remaining]
    else:
        limited_only_target = only_target
        limited_only_source = only_source
        limited_changed_rows = changed_rows

    statements: list[str] = []

    if limited_only_target:
        if delete_one_by_one:
            for key in limited_only_target:
                predicate = sql_key_predicate(target_by_key[key], key_columns)
                statements.append(f"DELETE FROM {q_table(schema_target, table_target)} WHERE {predicate} LIMIT 1;")
        else:
            delete_predicates = [sql_key_predicate(target_by_key[key], key_columns) for key in limited_only_target]
            statements.append(
                f"DELETE FROM {q_table(schema_target, table_target)} "
                f"WHERE {sql_parenthesized_or(delete_predicates)};"
            )

    insert_columns_sql = ", ".join(q_ident(col) for col in all_columns)
    if limited_only_source:
        if insert_one_by_one:
            for key in limited_only_source:
                row = source_by_key[key]
                values_sql = ", ".join(sql_value_for_column(col, row.get(col), geometry_columns) for col in all_columns)
                statements.append(
                    f"INSERT INTO {q_table(schema_target, table_target)} ({insert_columns_sql}) "
                    f"VALUES ({values_sql});"
                )
        else:
            values_rows = []
            for key in limited_only_source:
                row = source_by_key[key]
                values_sql = ", ".join(sql_value_for_column(col, row.get(col), geometry_columns) for col in all_columns)
                values_rows.append(f"  ({values_sql})")
            statements.append(
                f"INSERT INTO {q_table(schema_target, table_target)} ({insert_columns_sql}) VALUES\n"
                + ",\n".join(values_rows)
                + ";"
            )

    if limited_changed_rows:
        if update_one_by_one:
            for src_row, tgt_row, changed_cols in limited_changed_rows:
                predicate = sql_key_predicate(tgt_row, key_columns)
                set_sql = ", ".join(
                    f"{q_ident(col)} = {sql_value_for_column(col, src_row.get(col), geometry_columns)}"
                    for col in changed_cols
                )
                statements.append(f"UPDATE {q_table(schema_target, table_target)} SET {set_sql} WHERE {predicate} LIMIT 1;")
        else:
            changed_columns: list[str] = []
            for col in non_key_columns:
                if any(col in changed_cols for _src_row, _tgt_row, changed_cols in limited_changed_rows):
                    changed_columns.append(col)

            assignments: list[str] = []
            for col in changed_columns:
                case_lines = [f"{q_ident(col)} = CASE"]
                for src_row, tgt_row, changed_cols in limited_changed_rows:
                    if col not in changed_cols:
                        continue
                    predicate = sql_key_predicate(tgt_row, key_columns)
                    value_sql = sql_value_for_column(col, src_row.get(col), geometry_columns)
                    case_lines.append(f"  WHEN {predicate} THEN {value_sql}")
                case_lines.append(f"  ELSE {q_ident(col)}")
                case_lines.append("END")
                assignments.append("\n".join(case_lines))

            update_predicates = [sql_key_predicate(tgt_row, key_columns) for _src_row, tgt_row, _cols in limited_changed_rows]
            statements.append(
                f"UPDATE {q_table(schema_target, table_target)}\n"
                f"SET " + ",\n    ".join(assignments) + "\n"
                f"WHERE {sql_parenthesized_or(update_predicates)};"
            )

    stats = {
        "source_rows": len(source_rows),
        "target_rows": len(target_rows),
        "deletes": len(limited_only_target),
        "inserts": len(limited_only_source),
        "updates": len(limited_changed_rows),
        "total_deletes": total_deletes,
        "total_inserts": total_inserts,
        "total_updates": total_updates,
    }
    return statements, stats


class SyncTablaApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Sincronizar Tabla MySQL")
        self.geometry("1200x760")
        self.minsize(980, 620)
        self._config_path = Path(__file__).resolve().parents[3] / "Sincronizar Tabla" / "config.json"
        self._save_config_job: str | None = None
        self._loading_config = False
        self._env_src_full_path: str | None = None
        self._env_tgt_full_path: str | None = None
        self._build_ui()
        self._register_config_traces()
        self._load_config()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        top = ttk.Frame(self, padding=12)
        top.grid(row=0, column=0, sticky="ew")
        for idx in range(4):
            top.columnconfigure(idx, weight=1 if idx in (1, 3) else 0)

        self.env_src_var = tk.StringVar()
        self.env_tgt_var = tk.StringVar()
        self.db_var = tk.StringVar()
        self.table_src_var = tk.StringVar()
        self.table_tgt_var = tk.StringVar()
        self.keys_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecciona .env origen y destino.")
        self.diff_count_var = tk.StringVar(value="Registros distintos en destino: 0")
        self.pending_report_var = tk.BooleanVar(value=True)
        self.first_records_var = tk.BooleanVar(value=False)
        self.first_records_limit_var = tk.StringVar(value="100")
        self.range_records_var = tk.BooleanVar(value=False)
        self.range_start_var = tk.StringVar(value="1")
        self.range_end_var = tk.StringVar(value="100")
        self.delete_one_by_one_var = tk.BooleanVar(value=False)
        self.insert_one_by_one_var = tk.BooleanVar(value=False)
        self.update_one_by_one_var = tk.BooleanVar(value=False)
        self.check_all_var = tk.BooleanVar(value=False)
        self.execute_chunk_size_var = tk.StringVar(value="100")
        self.execute_pause_seconds_var = tk.StringVar(value="0.05")
        self._pending_tables: list[str] = []

        row = 0
        ttk.Label(top, text="Env origen").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(top, textvariable=self.env_src_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(top, text="Buscar...", command=lambda: self._pick_env(self.env_src_var)).grid(
            row=row, column=2, sticky="w", padx=(8, 0), pady=4
        )

        row += 1
        ttk.Label(top, text="Env destino").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(top, textvariable=self.env_tgt_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(top, text="Buscar...", command=lambda: self._pick_env(self.env_tgt_var)).grid(
            row=row, column=2, sticky="w", padx=(8, 0), pady=4
        )

        row += 1
        ttk.Label(top, text="BBDD").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        self.db_combo = ttk.Combobox(top, textvariable=self.db_var)
        self.db_combo.grid(row=row, column=1, columnspan=3, sticky="ew", pady=4)

        row += 1
        ttk.Label(top, text="Tablas a comparar").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.tables_text = ScrolledText(top, wrap="none", height=6, font=("Menlo", 11))
        self.tables_text.grid(row=row, column=1, columnspan=3, sticky="ew", pady=4)
        self.tables_text.bind("<<Modified>>", self._on_tables_text_modified)

        row += 1
        toolbar = ttk.Frame(top)
        toolbar.grid(row=row, column=0, columnspan=4, pady=(2, 4))
        self.btn_load_options = ttk.Button(toolbar, text="Cargar BBDD", command=self._run_load_options)
        self.btn_load_options.pack(side="left")
        self.btn_all_tables = ttk.Button(toolbar, text="Todas", command=self._run_load_all_tables)
        self.btn_all_tables.pack(side="left", padx=(10, 0))
        self.btn_settings = ttk.Button(toolbar, text="Configuracion...", command=self._open_settings_window)
        self.btn_settings.pack(side="left", padx=(10, 0))
        ttk.Label(toolbar, textvariable=self.diff_count_var).pack(side="left", padx=(18, 0))

        row += 1
        actions = ttk.Frame(top)
        actions.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        actions.columnconfigure(0, weight=0)
        actions.columnconfigure(1, weight=0)
        actions.columnconfigure(2, weight=0)
        actions.columnconfigure(3, weight=0)
        actions.columnconfigure(4, weight=0)
        actions.columnconfigure(5, weight=0)
        actions.columnconfigure(6, weight=1)
        self.btn_generate = ttk.Button(actions, text="Generar SQL", command=self._run_generate)
        self.btn_generate.grid(row=0, column=0, sticky="w")
        self.btn_diff = ttk.Button(actions, text="Ver diferencias", command=self._run_show_differences)
        self.btn_diff.grid(row=0, column=1, sticky="w", padx=6)
        ttk.Button(actions, text="Limpiar", command=self._clear_output).grid(row=0, column=2, sticky="w", padx=6)
        ttk.Button(actions, text="Copiar SQL", command=self._copy_output).grid(row=0, column=3, sticky="w", padx=6)
        self.btn_execute_sql = ttk.Button(actions, text="Ejecutar SQL", command=self._run_execute_sql)
        self.btn_execute_sql.grid(row=0, column=4, sticky="w", padx=6)
        ttk.Checkbutton(actions, text="Comprobar todo", variable=self.check_all_var).grid(
            row=0, column=5, sticky="w", padx=(12, 6)
        )
        ttk.Label(actions, textvariable=self.status_var).grid(row=0, column=6, sticky="e")

        self.content = ttk.Frame(self)
        self.content.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.content.columnconfigure(0, weight=1)
        self.content.rowconfigure(0, weight=1)

        self.sql_view = ttk.Frame(self.content)
        self.sql_view.grid(row=0, column=0, sticky="nsew")
        self.sql_view.columnconfigure(0, weight=1)
        self.sql_view.rowconfigure(0, weight=1)
        self.output = ScrolledText(self.sql_view, wrap="none", font=("Menlo", 11))
        self.output.grid(row=0, column=0, sticky="nsew")
        self.output.tag_configure("ok", foreground="#9be28f")
        self.output.tag_configure("pending_sql", foreground="#ffd966")

        self.full_check_view = ttk.Frame(self.content)
        self.full_check_view.columnconfigure(0, weight=1)
        self.full_check_view.rowconfigure(0, weight=1)
        self.full_check_notebook = ttk.Notebook(self.full_check_view)
        self.full_check_notebook.grid(row=0, column=0, sticky="nsew")
        self.full_check_outputs: dict[str, ScrolledText] = {}
        self.full_check_compare_buttons: dict[str, ttk.Button] = {}
        self.full_check_comparison_maps: dict[str, tuple[dict[str, str], dict[str, str]]] = {}
        for section_key, section_title in FULL_CHECK_SECTIONS:
            tab = ttk.Frame(self.full_check_notebook)
            tab.columnconfigure(0, weight=1)
            tab.rowconfigure(1, weight=1)
            if section_key in SIDE_BY_SIDE_COMPARISON_SECTIONS:
                button_bar = ttk.Frame(tab)
                button_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
                compare_button = ttk.Button(
                    button_bar,
                    text="Ver Comparación",
                    command=lambda key=section_key: self._open_full_check_comparison(key),
                )
                compare_button.pack(side="left")
                compare_button.state(["disabled"])
                self.full_check_compare_buttons[section_key] = compare_button
            text = ScrolledText(tab, wrap="none", font=("Menlo", 11))
            text.grid(row=1, column=0, sticky="nsew")
            self.full_check_notebook.add(tab, text=section_title)
            self.full_check_outputs[section_key] = text

        self.diff_view = ttk.Frame(self.content)
        self.diff_view.columnconfigure(0, weight=1)
        self.diff_view.columnconfigure(1, weight=1)
        self.diff_view.rowconfigure(0, weight=1)

        left_frame = ttk.LabelFrame(self.diff_view, text="Filas solo en ORIGEN (faltan en destino)")
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        right_frame = ttk.LabelFrame(self.diff_view, text="Filas solo en DESTINO (sobran en destino)")
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        self.diff_src_tree = self._build_diff_tree(left_frame)
        self.diff_tgt_tree = self._build_diff_tree(right_frame)
        self._show_sql_view()

    def _default_env_dir(self) -> Path:
        env_dir = Path(__file__).resolve().parents[3] / "Sincronizar Tabla"
        return env_dir if env_dir.is_dir() else Path.cwd()

    def _resolve_stored_env_path(self, value: str | None) -> Path | None:
        text = (value or "").strip()
        if not text:
            return None

        entered = Path(text).expanduser()
        candidates = [entered]
        if not entered.is_absolute():
            project_root = Path(__file__).resolve().parents[3]
            candidates.extend(
                (
                    project_root / entered,
                    project_root.parent / entered,
                    self._default_env_dir() / entered.name,
                )
            )

        for candidate in candidates:
            if candidate.is_file():
                return candidate.resolve()
        return None

    def _env_candidates_in_dir(self, directory: Path) -> list[Path]:
        try:
            return sorted(
                (path for path in directory.iterdir() if path.is_file() and path.name.startswith(".env")),
                key=lambda path: path.name.lower(),
            )
        except OSError:
            return []

    def _pick_env_with_custom_dialog(self, initial_dir: str) -> str:
        start_dir = Path(initial_dir).expanduser()
        if start_dir.is_file():
            start_dir = start_dir.parent
        if not start_dir.is_dir():
            start_dir = self._default_env_dir()

        selected_path = ""
        window = tk.Toplevel(self)
        window.title("Selecciona archivo .env")
        window.transient(self)
        window.grab_set()
        window.geometry("760x420")
        window.columnconfigure(0, weight=1)
        window.rowconfigure(2, weight=1)

        dir_var = tk.StringVar(value=str(start_dir))
        manual_var = tk.StringVar()
        status_var = tk.StringVar()
        candidates: list[Path] = []

        header = ttk.Frame(window, padding=(12, 12, 12, 6))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(1, weight=1)
        ttk.Label(header, text="Carpeta").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(header, textvariable=dir_var, state="readonly").grid(row=0, column=1, sticky="ew")

        body = ttk.Frame(window, padding=(12, 0, 12, 6))
        body.grid(row=1, column=0, rowspan=2, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        ttk.Label(body, text="Archivos .env disponibles").grid(row=0, column=0, sticky="w")
        listbox = tk.Listbox(body, height=10)
        listbox.grid(row=1, column=0, sticky="nsew", pady=(4, 8))
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=listbox.yview)
        scrollbar.grid(row=1, column=1, sticky="ns", pady=(4, 8))
        listbox.configure(yscrollcommand=scrollbar.set)
        ttk.Label(body, text="Ruta manual").grid(row=2, column=0, sticky="w")
        ttk.Entry(body, textvariable=manual_var).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(4, 0))
        ttk.Label(body, textvariable=status_var).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))

        def refresh() -> None:
            nonlocal candidates
            directory = Path(dir_var.get()).expanduser()
            candidates = self._env_candidates_in_dir(directory)
            listbox.delete(0, tk.END)
            for path in candidates:
                listbox.insert(tk.END, path.name)
            if candidates:
                listbox.selection_set(0)
                manual_var.set(str(candidates[0]))
                status_var.set("")
            else:
                manual_var.set("")
                status_var.set("No hay archivos que empiecen por .env en esta carpeta.")

        def choose_folder() -> None:
            directory = filedialog.askdirectory(
                parent=window,
                title="Seleccionar carpeta donde esta el .env",
                initialdir=dir_var.get(),
            )
            if directory:
                dir_var.set(directory)
                refresh()

        def update_manual_from_list(_event: tk.Event | None = None) -> None:
            selection = listbox.curselection()
            if selection:
                manual_var.set(str(candidates[selection[0]]))

        def accept() -> None:
            nonlocal selected_path
            value = manual_var.get().strip()
            if not value:
                messagebox.showwarning("Archivo no seleccionado", "Selecciona un .env o escribe su ruta.", parent=window)
                return
            path = Path(value).expanduser()
            if not path.is_absolute():
                path = Path(dir_var.get()).expanduser() / path
            if not path.is_file():
                messagebox.showwarning("Archivo no encontrado", f"No existe el archivo:\n{path}", parent=window)
                return
            if not path.name.startswith(".env"):
                messagebox.showwarning(
                    "Archivo no esperado",
                    "El archivo seleccionado no empieza por '.env'.\nSelecciona un .env o .env*.",
                    parent=window,
                )
                return
            selected_path = str(path.resolve())
            window.destroy()

        def cancel() -> None:
            window.destroy()

        listbox.bind("<<ListboxSelect>>", update_manual_from_list)
        listbox.bind("<Double-Button-1>", lambda _event: accept())

        buttons = ttk.Frame(window, padding=(12, 0, 12, 12))
        buttons.grid(row=3, column=0, sticky="ew")
        ttk.Button(buttons, text="Cambiar carpeta...", command=choose_folder).pack(side="left")
        ttk.Button(buttons, text="Cancelar", command=cancel).pack(side="right")
        ttk.Button(buttons, text="Seleccionar", command=accept).pack(side="right", padx=(0, 8))

        refresh()
        window.wait_window()
        return selected_path

    def _pick_env(self, variable: tk.StringVar) -> None:
        current_value = variable.get().strip()
        initial_dir = ""
        if variable is self.env_src_var and self._env_src_full_path:
            current_path = Path(self._env_src_full_path).expanduser()
            initial_dir = str(current_path.parent if current_path.parent.exists() else current_path)
        elif variable is self.env_tgt_var and self._env_tgt_full_path:
            current_path = Path(self._env_tgt_full_path).expanduser()
            initial_dir = str(current_path.parent if current_path.parent.exists() else current_path)
        elif current_value:
            current_path = Path(current_value).expanduser()
            initial_dir = str(current_path.parent if current_path.parent.exists() else current_path)
        elif self.env_src_var.get().strip():
            if self._env_src_full_path:
                initial_dir = str(Path(self._env_src_full_path).expanduser().parent)
            else:
                initial_dir = str(self._default_env_dir())
        else:
            initial_dir = str(self._default_env_dir())

        path = self._pick_env_with_custom_dialog(initial_dir)
        if path:
            selected = Path(path)
            if not selected.name.startswith(".env"):
                messagebox.showwarning(
                    "Archivo no esperado",
                    "El archivo seleccionado no empieza por '.env'.\nSelecciona un .env o .env*.",
                )
                return
            selected_resolved = str(selected.resolve())
            if variable is self.env_src_var:
                self._env_src_full_path = selected_resolved
            elif variable is self.env_tgt_var:
                self._env_tgt_full_path = selected_resolved
            variable.set(self._short_path_display(selected_resolved))
        else:
            self._set_status("Seleccion de .env cancelada.")

    def _short_path_display(self, path_value: str) -> str:
        path = Path(path_value).expanduser()
        parts = [part for part in path.parts if part != os.sep]
        if len(parts) >= 3:
            return "/".join(parts[-3:])
        if len(parts) == 2:
            return "/".join(parts)
        return parts[0] if parts else str(path)

    def _resolve_env_path_from_input(self, display_value: str, full_value: str | None) -> str:
        text = (display_value or "").strip()
        if not text:
            raise ValueError("Debes seleccionar un archivo .env.")

        if full_value:
            full_path = self._resolve_stored_env_path(full_value)
            if full_path is not None:
                return str(full_path)

        stored_path = self._resolve_stored_env_path(text)
        if stored_path is not None:
            return str(stored_path)

        entered = Path(text).expanduser()
        if not entered.is_absolute():
            for base in (Path.cwd(), Path(__file__).resolve().parent, Path(__file__).resolve().parent.parent):
                candidate = (base / entered).expanduser()
                if candidate.is_file():
                    return str(candidate.resolve())

        raise FileNotFoundError(f"No existe el .env: {text}")

    def _on_env_src_changed(self, *_args: Any) -> None:
        if self._loading_config:
            return
        text = self.env_src_var.get().strip()
        full_path = self._resolve_stored_env_path(self._env_src_full_path)
        expected = {str(full_path), self._short_path_display(str(full_path))} if full_path is not None else set()
        if self._env_src_full_path and text not in expected:
            self._env_src_full_path = None

    def _on_env_tgt_changed(self, *_args: Any) -> None:
        if self._loading_config:
            return
        text = self.env_tgt_var.get().strip()
        full_path = self._resolve_stored_env_path(self._env_tgt_full_path)
        expected = {str(full_path), self._short_path_display(str(full_path))} if full_path is not None else set()
        if self._env_tgt_full_path and text not in expected:
            self._env_tgt_full_path = None

    def _set_combo_values(self, combo: ttk.Combobox, values: list[str]) -> None:
        combo.configure(values=values)

    def _parse_table_values(self, value: str) -> list[str]:
        normalized = value.replace(",", "\n")
        return [part.strip() for part in normalized.splitlines() if part.strip()]

    def _tables_text_value(self) -> str:
        if not hasattr(self, "tables_text"):
            return ""
        return self.tables_text.get("1.0", tk.END)

    def _set_tables_text(self, tables: list[str]) -> None:
        self.tables_text.delete("1.0", tk.END)
        self.tables_text.insert("1.0", "\n".join(tables))
        self.tables_text.edit_modified(False)

    def _on_tables_text_modified(self, _event: tk.Event | None = None) -> None:
        if not self.tables_text.edit_modified():
            return
        self.tables_text.edit_modified(False)
        self._schedule_save_config()

    def _selected_source_tables(self) -> list[str]:
        return self._parse_table_values(self._tables_text_value())

    def _selected_target_tables(self) -> list[str]:
        return self._selected_source_tables()

    def _sync_target_selection_if_needed(self) -> None:
        return

    def _selected_tables_need_default_schema(self) -> bool:
        tables = self._selected_source_tables()
        if not tables:
            return True
        return any("." not in table for table in tables)

    def _resolve_databases_for_selected_tables(self, env: dict[str, Any]) -> list[str]:
        override = self.db_var.get()
        if override.strip() or self._selected_tables_need_default_schema():
            return resolve_databases(env, override)
        return []

    def _fetch_databases_for_env(self, env: dict[str, Any]) -> list[str]:
        conn: pymysql.connections.Connection | None = None
        temp_pem: str | None = None
        try:
            conn, temp_pem = connect_mysql(env, None)
            return fetch_databases(conn)
        finally:
            if conn is not None:
                conn.close()
            if temp_pem:
                try:
                    os.unlink(temp_pem)
                except OSError:
                    pass

    def _fetch_tables_for_env(self, env: dict[str, Any], schema: str) -> list[str]:
        conn: pymysql.connections.Connection | None = None
        temp_pem: str | None = None
        try:
            conn, temp_pem = connect_mysql(env, schema)
            return fetch_tables(conn, schema)
        finally:
            if conn is not None:
                conn.close()
            if temp_pem:
                try:
                    os.unlink(temp_pem)
                except OSError:
                    pass

    def _run_load_options(self) -> None:
        self._sync_target_selection_if_needed()
        self._save_config()
        self._set_busy(True)
        self._set_status("Cargando listas de BBDD...")
        threading.Thread(target=self._load_options_worker, daemon=True).start()

    def _run_load_all_tables(self) -> None:
        self._save_config()
        self._set_busy(True)
        self._set_status("Cargando todas las tablas...")
        threading.Thread(target=self._load_all_tables_worker, daemon=True).start()

    def _load_options_worker(self) -> None:
        try:
            env_src_path = self._resolve_env_path_from_input(self.env_src_var.get(), self._env_src_full_path)
            env_tgt_path = self._resolve_env_path_from_input(self.env_tgt_var.get(), self._env_tgt_full_path)
            self._env_src_full_path = env_src_path
            self._env_tgt_full_path = env_tgt_path

            env_src = load_connection_env(env_src_path)
            env_tgt = load_connection_env(env_tgt_path)
            src_databases = self._fetch_databases_for_env(env_src)
            tgt_databases = self._fetch_databases_for_env(env_tgt)
            common_databases = [db for db in src_databases if db in set(tgt_databases)]
            if not common_databases:
                raise ValueError("No hay bases de datos con el mismo nombre en origen y destino.")

            selected_parts = [part.strip() for part in self.db_var.get().split(",") if part.strip()]
            selected_databases = [db for db in selected_parts if db in set(common_databases)]
            if not selected_databases:
                selected_databases = [common_databases[0]]
            db_selected = ", ".join(selected_databases)

            def apply_ui() -> None:
                self._set_combo_values(self.db_combo, common_databases)
                self.db_var.set(db_selected)
                self._set_status("BBDD cargadas.")

            self.after(0, apply_ui)
        except Exception as exc:
            exc_text = str(exc)
            self.after(0, lambda: self._set_status("Error al cargar listas."))
            self.after(0, lambda: messagebox.showerror("Sincronizar Tabla", exc_text))
        finally:
            self.after(0, lambda: self._set_busy(False))

    def _load_all_tables_worker(self) -> None:
        try:
            env_src_path = self._resolve_env_path_from_input(self.env_src_var.get(), self._env_src_full_path)
            env_tgt_path = self._resolve_env_path_from_input(self.env_tgt_var.get(), self._env_tgt_full_path)
            self._env_src_full_path = env_src_path
            self._env_tgt_full_path = env_tgt_path

            env_src = load_connection_env(env_src_path)
            env_tgt = load_connection_env(env_tgt_path)
            db_names = resolve_databases(env_src, self.db_var.get())
            src_databases = set(self._fetch_databases_for_env(env_src))
            tgt_databases = set(self._fetch_databases_for_env(env_tgt))
            missing_dbs = [db for db in db_names if db not in src_databases or db not in tgt_databases]
            if missing_dbs:
                raise ValueError(f"BBDD no encontradas en ambos servidores: {', '.join(missing_dbs)}")

            table_lines: list[str] = []
            for db_name in db_names:
                src_tables = self._fetch_tables_for_env(env_src, db_name)
                tgt_tables = self._fetch_tables_for_env(env_tgt, db_name)
                common_tables = [table for table in src_tables if table in set(tgt_tables)]
                if len(db_names) == 1:
                    table_lines.extend(common_tables)
                else:
                    table_lines.extend(f"{db_name}.{table}" for table in common_tables)
            if not table_lines:
                raise ValueError(f"No hay tablas comunes en las BBDD seleccionadas.")

            def apply_ui() -> None:
                self._set_tables_text(table_lines)
                self._save_config()
                self._set_status(f"Tablas cargadas: {len(table_lines)}.")

            self.after(0, apply_ui)
        except Exception as exc:
            exc_text = str(exc)
            self.after(0, lambda: self._set_status("Error al cargar tablas."))
            self.after(0, lambda: messagebox.showerror("Sincronizar Tabla", exc_text))
        finally:
            self.after(0, lambda: self._set_busy(False))

    def _build_diff_tree(self, parent: ttk.LabelFrame) -> ttk.Treeview:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        tree = ttk.Treeview(parent, show="headings")
        tree.grid(row=0, column=0, sticky="nsew")

        yscroll = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        xscroll.grid(row=1, column=0, sticky="ew")
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        return tree

    def _show_sql_view(self) -> None:
        self.diff_view.grid_remove()
        self.full_check_view.grid_remove()
        self.sql_view.grid(row=0, column=0, sticky="nsew")

    def _show_diff_view(self) -> None:
        self.sql_view.grid_remove()
        self.full_check_view.grid_remove()
        self.diff_view.grid(row=0, column=0, sticky="nsew")

    def _show_full_check_view(self) -> None:
        self.sql_view.grid_remove()
        self.diff_view.grid_remove()
        self.full_check_view.grid(row=0, column=0, sticky="nsew")

    def _to_cell_text(self, value: Any) -> str:
        if value is None:
            return "NULL"
        if isinstance(value, bytes):
            return value.hex()
        if isinstance(value, dt.datetime):
            return value.isoformat(sep=" ")
        if isinstance(value, (dt.date, dt.time)):
            return value.isoformat()
        return str(value)

    def _render_diff_rows(self, tree: ttk.Treeview, columns: list[str], rows: list[dict[str, Any]]) -> None:
        tree.delete(*tree.get_children())
        tree["columns"] = columns
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=160, minwidth=80, stretch=True, anchor="w")
        for row in rows:
            values = [self._to_cell_text(row.get(col)) for col in columns]
            tree.insert("", tk.END, values=values)

    def _open_settings_window(self) -> None:
        existing = getattr(self, "_settings_window", None)
        if existing is not None and existing.winfo_exists():
            existing.lift()
            existing.focus_force()
            return

        window = tk.Toplevel(self)
        self._settings_window = window
        window.title("Configuracion")
        window.transient(self)
        window.resizable(False, False)
        window.columnconfigure(0, weight=1)

        container = ttk.Frame(window, padding=12)
        container.grid(row=0, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)

        compare_frame = ttk.LabelFrame(container, text="Comparacion", padding=10)
        compare_frame.grid(row=0, column=0, sticky="ew")
        compare_frame.columnconfigure(1, weight=1)
        ttk.Label(compare_frame, text="Columnas clave").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(compare_frame, textvariable=self.keys_var, width=46).grid(row=0, column=1, columnspan=4, sticky="ew", pady=4)
        ttk.Checkbutton(
            compare_frame,
            text="Rango registros",
            variable=self.range_records_var,
            command=self._sync_range_records_entry_state,
        ).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Label(compare_frame, text="Desde").grid(row=1, column=1, sticky="e", padx=(8, 4), pady=4)
        self.range_start_entry = ttk.Entry(compare_frame, textvariable=self.range_start_var, width=8)
        self.range_start_entry.grid(row=1, column=2, sticky="w", pady=4)
        ttk.Label(compare_frame, text="Hasta").grid(row=1, column=3, sticky="e", padx=(12, 4), pady=4)
        self.range_end_entry = ttk.Entry(compare_frame, textvariable=self.range_end_var, width=8)
        self.range_end_entry.grid(row=1, column=4, sticky="w", pady=4)

        sql_frame = ttk.LabelFrame(container, text="Generacion SQL", padding=10)
        sql_frame.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        sql_frame.columnconfigure(1, weight=1)
        ttk.Checkbutton(
            sql_frame,
            text="Primeros",
            variable=self.first_records_var,
            command=self._sync_first_records_entry_state,
        ).grid(row=0, column=0, sticky="w", pady=4)
        self.first_records_entry = ttk.Entry(sql_frame, textvariable=self.first_records_limit_var, width=8)
        self.first_records_entry.grid(row=0, column=1, sticky="w", pady=4)
        ttk.Label(sql_frame, text="registros").grid(row=0, column=2, sticky="w", padx=(4, 0), pady=4)
        ttk.Checkbutton(sql_frame, text="DELETE una a una", variable=self.delete_one_by_one_var).grid(
            row=1, column=0, sticky="w", pady=4
        )
        ttk.Checkbutton(sql_frame, text="INSERT una a una", variable=self.insert_one_by_one_var).grid(
            row=1, column=1, sticky="w", pady=4
        )
        ttk.Checkbutton(sql_frame, text="UPDATE una a una", variable=self.update_one_by_one_var).grid(
            row=1, column=2, sticky="w", pady=4
        )

        execute_frame = ttk.LabelFrame(container, text="Ejecucion automatica", padding=10)
        execute_frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(execute_frame, text="Tamano lote").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(execute_frame, textvariable=self.execute_chunk_size_var, width=8).grid(
            row=0, column=1, sticky="w", pady=4
        )
        ttk.Label(execute_frame, text="Pausa seg.").grid(row=0, column=2, sticky="w", padx=(16, 8), pady=4)
        ttk.Entry(execute_frame, textvariable=self.execute_pause_seconds_var, width=8).grid(
            row=0, column=3, sticky="w", pady=4
        )

        report_frame = ttk.LabelFrame(container, text="Informes", padding=10)
        report_frame.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        ttk.Checkbutton(report_frame, text="Generar TXT pendientes", variable=self.pending_report_var).grid(
            row=0, column=0, sticky="w"
        )

        buttons = ttk.Frame(container)
        buttons.grid(row=4, column=0, sticky="e", pady=(12, 0))
        ttk.Button(buttons, text="Cerrar", command=window.destroy).pack(side="right")

        self._sync_first_records_entry_state()
        self._sync_range_records_entry_state()

    def _register_config_traces(self) -> None:
        watched_vars = (
            self.env_src_var,
            self.env_tgt_var,
            self.db_var,
            self.keys_var,
            self.pending_report_var,
            self.first_records_var,
            self.first_records_limit_var,
            self.range_records_var,
            self.range_start_var,
            self.range_end_var,
            self.delete_one_by_one_var,
            self.insert_one_by_one_var,
            self.update_one_by_one_var,
            self.check_all_var,
            self.execute_chunk_size_var,
            self.execute_pause_seconds_var,
        )
        for var in watched_vars:
            var.trace_add("write", self._schedule_save_config)
        self.first_records_var.trace_add("write", self._sync_first_records_entry_state)
        self.range_records_var.trace_add("write", self._sync_range_records_entry_state)
        self.env_src_var.trace_add("write", self._on_env_src_changed)
        self.env_tgt_var.trace_add("write", self._on_env_tgt_changed)

    def _current_config_data(self) -> dict[str, Any]:
        tables = self._selected_source_tables()
        return {
            "env_src": self.env_src_var.get().strip(),
            "env_tgt": self.env_tgt_var.get().strip(),
            "env_src_full": self._env_src_full_path or self.env_src_var.get().strip(),
            "env_tgt_full": self._env_tgt_full_path or self.env_tgt_var.get().strip(),
            "db": self.db_var.get().strip(),
            "db_src": self.db_var.get().strip(),
            "db_tgt": self.db_var.get().strip(),
            "tables": tables,
            "table_src": tables[0] if tables else "",
            "table_tgt": tables[0] if tables else "",
            "selected_tables_src": tables,
            "selected_tables_tgt": tables,
            "different_structure": False,
            "generate_pending_txt": bool(self.pending_report_var.get()),
            "limit_first_records": bool(self.first_records_var.get()),
            "first_records_limit": self.first_records_limit_var.get().strip(),
            "use_record_range": bool(self.range_records_var.get()),
            "record_range_start": self.range_start_var.get().strip(),
            "record_range_end": self.range_end_var.get().strip(),
            "delete_one_by_one": bool(self.delete_one_by_one_var.get()),
            "insert_one_by_one": bool(self.insert_one_by_one_var.get()),
            "update_one_by_one": bool(self.update_one_by_one_var.get()),
            "check_all": bool(self.check_all_var.get()),
            "execute_chunk_size": self.execute_chunk_size_var.get().strip(),
            "execute_pause_seconds": self.execute_pause_seconds_var.get().strip(),
            "key_columns": self.keys_var.get().strip(),
            "window_geometry": self.geometry(),
        }

    def _schedule_save_config(self, *_args: Any) -> None:
        if self._loading_config:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
        self._save_config_job = self.after(350, self._save_config)

    def _save_config(self) -> None:
        self._save_config_job = None
        data = self._current_config_data()
        temp_path = self._config_path.with_suffix(".json.tmp")
        try:
            temp_path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
            temp_path.replace(self._config_path)
        except Exception:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass

    def _load_config(self) -> None:
        if not self._config_path.is_file():
            return
        try:
            raw = json.loads(self._config_path.read_text(encoding="utf-8"))
            if not isinstance(raw, dict):
                return
        except Exception:
            self._set_status(f"No se pudo leer {self._config_path.name}.")
            return

        self._loading_config = True
        try:
            raw_src_full = str(raw.get("env_src_full", "") or raw.get("env_src", "") or "")
            raw_tgt_full = str(raw.get("env_tgt_full", "") or raw.get("env_tgt", "") or "")
            src_full_path = self._resolve_stored_env_path(raw_src_full)
            tgt_full_path = self._resolve_stored_env_path(raw_tgt_full)
            self._env_src_full_path = str(src_full_path) if src_full_path is not None else (raw_src_full or None)
            self._env_tgt_full_path = str(tgt_full_path) if tgt_full_path is not None else (raw_tgt_full or None)

            self.env_src_var.set(self._short_path_display(str(src_full_path)) if src_full_path is not None else raw_src_full)
            self.env_tgt_var.set(self._short_path_display(str(tgt_full_path)) if tgt_full_path is not None else raw_tgt_full)
            self.db_var.set(str(raw.get("db", "") or raw.get("db_src", "") or raw.get("db_tgt", "") or ""))
            raw_tables = raw.get("tables", [])
            raw_selected_src = raw.get("selected_tables_src", [])
            if not isinstance(raw_tables, list):
                raw_tables = []
            if not isinstance(raw_selected_src, list):
                raw_selected_src = []
            self._pending_tables = [str(value) for value in raw_tables if str(value).strip()]
            if not self._pending_tables:
                self._pending_tables = [str(value) for value in raw_selected_src if str(value).strip()]
            if not self._pending_tables:
                table_src = str(raw.get("table_src", "") or "").strip()
                if table_src:
                    self._pending_tables = self._parse_table_values(table_src)
            self._set_tables_text(self._pending_tables)
            self.pending_report_var.set(bool(raw.get("generate_pending_txt", True)))
            self.first_records_var.set(bool(raw.get("limit_first_records", False)))
            self.first_records_limit_var.set(str(raw.get("first_records_limit", "") or "100"))
            self._sync_first_records_entry_state()
            self.range_records_var.set(bool(raw.get("use_record_range", False)))
            self.range_start_var.set(str(raw.get("record_range_start", "") or "1"))
            self.range_end_var.set(str(raw.get("record_range_end", "") or "100"))
            self._sync_range_records_entry_state()
            self.delete_one_by_one_var.set(bool(raw.get("delete_one_by_one", False)))
            self.insert_one_by_one_var.set(bool(raw.get("insert_one_by_one", False)))
            self.update_one_by_one_var.set(bool(raw.get("update_one_by_one", False)))
            self.check_all_var.set(bool(raw.get("check_all", False)))
            self.execute_chunk_size_var.set(str(raw.get("execute_chunk_size", "") or "100"))
            self.execute_pause_seconds_var.set(str(raw.get("execute_pause_seconds", "") or "0.05"))
            self.keys_var.set(str(raw.get("key_columns", "") or ""))
            geometry = str(raw.get("window_geometry", "") or "").strip()
            if geometry:
                self.geometry(geometry)
        finally:
            self._loading_config = False

    def _on_close(self) -> None:
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
            self._save_config_job = None
        self._save_config()
        self.destroy()

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)

    def _set_diff_count(self, count: int) -> None:
        self.diff_count_var.set(f"Registros distintos en destino: {count}")

    def _total_different_records(self, stats: dict[str, int]) -> int:
        return int(stats.get("deletes", 0)) + int(stats.get("inserts", 0)) + int(stats.get("updates", 0))

    def _total_pending_records(self, stats: dict[str, int]) -> int:
        return (
            int(stats.get("total_deletes", stats.get("deletes", 0)))
            + int(stats.get("total_inserts", stats.get("inserts", 0)))
            + int(stats.get("total_updates", stats.get("updates", 0)))
        )

    def _sync_first_records_entry_state(self, *_args: Any) -> None:
        entry = getattr(self, "first_records_entry", None)
        try:
            exists = bool(entry is not None and entry.winfo_exists())
        except tk.TclError:
            exists = False
        if not exists:
            return
        if self.first_records_var.get():
            entry.state(["!disabled"])
        else:
            entry.state(["disabled"])

    def _sync_range_records_entry_state(self, *_args: Any) -> None:
        start_entry = getattr(self, "range_start_entry", None)
        end_entry = getattr(self, "range_end_entry", None)
        try:
            entries_exist = bool(
                start_entry is not None
                and end_entry is not None
                and start_entry.winfo_exists()
                and end_entry.winfo_exists()
            )
        except tk.TclError:
            entries_exist = False
        if not entries_exist:
            return
        state = ["!disabled"] if self.range_records_var.get() else ["disabled"]
        start_entry.state(state)
        end_entry.state(state)

    def _first_records_limit(self) -> int | None:
        if not self.first_records_var.get():
            return None
        text = self.first_records_limit_var.get().strip()
        if not text:
            raise ValueError("Indica cuantos primeros registros quieres generar.")
        try:
            limit = int(text)
        except ValueError as exc:
            raise ValueError("El limite de primeros registros debe ser un numero entero.") from exc
        if limit <= 0:
            raise ValueError("El limite de primeros registros debe ser mayor que 0.")
        return limit

    def _execute_chunk_size(self) -> int:
        text = self.execute_chunk_size_var.get().strip()
        if not text:
            return 100
        try:
            chunk_size = int(text)
        except ValueError as exc:
            raise ValueError("El tamano de lote debe ser un numero entero.") from exc
        if chunk_size <= 0:
            raise ValueError("El tamano de lote debe ser mayor que 0.")
        return chunk_size

    def _execute_pause_seconds(self) -> float:
        text = self.execute_pause_seconds_var.get().strip()
        if not text:
            return 0.0
        normalized = text.replace(",", ".")
        try:
            pause_seconds = float(normalized)
        except ValueError as exc:
            raise ValueError("La pausa de ejecucion debe ser un numero.") from exc
        if pause_seconds < 0:
            raise ValueError("La pausa de ejecucion no puede ser negativa.")
        return pause_seconds

    def _record_range(self) -> tuple[int, int] | None:
        if not self.range_records_var.get():
            return None
        start_text = self.range_start_var.get().strip()
        end_text = self.range_end_var.get().strip()
        if not start_text or not end_text:
            raise ValueError("Indica desde y hasta que registros quieres comparar.")
        try:
            start = int(start_text)
            end = int(end_text)
        except ValueError as exc:
            raise ValueError("El rango de registros debe usar numeros enteros.") from exc
        if start <= 0 or end <= 0:
            raise ValueError("El rango de registros debe empezar en 1 o superior.")
        if end < start:
            raise ValueError("El registro final del rango no puede ser menor que el inicial.")
        offset = start - 1
        limit = end - start + 1
        return offset, limit

    def _set_output(self, text: str) -> None:
        self.output.delete("1.0", tk.END)
        self.output.insert("1.0", text)
        self._apply_output_tags()
        self.output.see("1.0")

    def _apply_output_tags(self) -> None:
        self.output.tag_remove("ok", "1.0", tk.END)
        self.output.tag_remove("pending_sql", "1.0", tk.END)

        actionable_prefixes = (
            "CREATE TABLE",
            "ALTER TABLE",
            "DELETE FROM",
            "INSERT INTO",
            "UPDATE ",
            "SET FOREIGN_KEY_CHECKS",
        )
        action_ranges: list[tuple[int, int]] = []
        ok_lines: list[int] = []
        in_action_statement = False
        action_start_line = 0

        lines = self.output.get("1.0", tk.END).splitlines()
        for line_number, line in enumerate(lines, start=1):
            stripped = line.lstrip()
            upper = stripped.upper()

            if "NO HAY DIFERENCIAS" in upper:
                ok_lines.append(line_number)

            if in_action_statement:
                if stripped.endswith(";"):
                    action_ranges.append((action_start_line, line_number))
                    in_action_statement = False
                continue

            if upper.startswith(actionable_prefixes):
                if stripped.endswith(";"):
                    action_ranges.append((line_number, line_number))
                else:
                    in_action_statement = True
                    action_start_line = line_number

        if in_action_statement:
            action_ranges.append((action_start_line, len(lines)))

        if not action_ranges and ok_lines:
            self.output.tag_add("ok", "1.0", tk.END)
            return

        for line_number in ok_lines:
            self.output.tag_add("ok", f"{line_number}.0", f"{line_number}.end")
        for start_line, end_line in action_ranges:
            self.output.tag_add("pending_sql", f"{start_line}.0", f"{end_line}.end")

    def _append_output(self, text: str) -> None:
        self.output.insert(tk.END, text)
        self._apply_output_tags()
        self.output.see(tk.END)

    def _set_full_check_output(self, section_texts: dict[str, str]) -> None:
        for section_key, text_widget in self.full_check_outputs.items():
            text_widget.delete("1.0", tk.END)
            text_widget.insert("1.0", section_texts.get(section_key, ""))
            text_widget.see("1.0")

    def _set_full_check_comparison_maps(
        self,
        comparison_maps: dict[str, tuple[dict[str, str], dict[str, str]]],
    ) -> None:
        self.full_check_comparison_maps = comparison_maps
        for section_key, button in self.full_check_compare_buttons.items():
            source_map, target_map = comparison_maps.get(section_key, ({}, {}))
            if set(source_map) or set(target_map):
                button.state(["!disabled"])
            else:
                button.state(["disabled"])

    def _clear_full_check_output(self) -> None:
        self._set_full_check_output({key: "" for key, _title in FULL_CHECK_SECTIONS})
        self._set_full_check_comparison_maps({})

    def _open_full_check_comparison(self, section_key: str) -> None:
        source_map, target_map = self.full_check_comparison_maps.get(section_key, ({}, {}))
        object_names = sorted(set(source_map) | set(target_map))
        if not object_names:
            self._set_status("No hay objetos cargados para comparar.")
            return

        section_title = dict(FULL_CHECK_SECTIONS).get(section_key, section_key)
        window = tk.Toplevel(self)
        window.title(f"Comparación {section_title}")
        window.transient(self)
        window.grab_set()
        window.geometry("1200x720")
        window.columnconfigure(1, weight=1)
        window.rowconfigure(1, weight=1)

        ttk.Label(window, text=f"{section_title}: comparación uno a uno").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=12, pady=(12, 6)
        )

        list_frame = ttk.LabelFrame(window, text="Objetos")
        list_frame.grid(row=1, column=0, sticky="ns", padx=(12, 6), pady=(0, 12))
        list_frame.rowconfigure(0, weight=1)
        object_list = tk.Listbox(list_frame, width=38, exportselection=False)
        object_list.grid(row=0, column=0, sticky="ns")
        list_scroll = ttk.Scrollbar(list_frame, orient="vertical", command=object_list.yview)
        list_scroll.grid(row=0, column=1, sticky="ns")
        object_list.configure(yscrollcommand=list_scroll.set)

        compare_frame = ttk.Frame(window)
        compare_frame.grid(row=1, column=1, sticky="nsew", padx=(6, 12), pady=(0, 12))
        compare_frame.columnconfigure(0, weight=1)
        compare_frame.columnconfigure(1, weight=1)
        compare_frame.rowconfigure(0, weight=1)

        src_frame = ttk.LabelFrame(compare_frame, text="ORIGEN")
        src_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        src_frame.columnconfigure(0, weight=1)
        src_frame.rowconfigure(0, weight=1)
        src_text = ScrolledText(src_frame, wrap="none", font=("Menlo", 11))
        src_text.grid(row=0, column=0, sticky="nsew")

        tgt_frame = ttk.LabelFrame(compare_frame, text="DESTINO")
        tgt_frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        tgt_frame.columnconfigure(0, weight=1)
        tgt_frame.rowconfigure(0, weight=1)
        tgt_text = ScrolledText(tgt_frame, wrap="none", font=("Menlo", 11))
        tgt_text.grid(row=0, column=0, sticky="nsew")

        for name in object_names:
            marker = ""
            if name not in source_map:
                marker = " [solo destino]"
            elif name not in target_map:
                marker = " [solo origen]"
            elif source_map[name] != target_map[name]:
                marker = " [distinto]"
            object_list.insert(tk.END, f"{name}{marker}")

        def set_text(widget: ScrolledText, value: str) -> None:
            widget.configure(state="normal")
            widget.delete("1.0", tk.END)
            widget.insert("1.0", value or "(No existe)")
            widget.configure(state="disabled")
            widget.see("1.0")

        def show_selected(_event: tk.Event | None = None) -> None:
            selection = object_list.curselection()
            if not selection:
                return
            name = object_names[selection[0]]
            set_text(src_text, source_map.get(name, ""))
            set_text(tgt_text, target_map.get(name, ""))

        object_list.bind("<<ListboxSelect>>", show_selected)
        object_list.selection_set(0)
        show_selected()

    def _clear_output(self) -> None:
        self._set_output("")
        self._clear_full_check_output()

    def _copy_output(self) -> None:
        text = self.output.get("1.0", tk.END).strip()
        if not text:
            self._set_status("No hay SQL para copiar.")
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self._set_status("SQL copiado al portapapeles.")

    def _has_executable_sql(self, sql_text: str) -> bool:
        prefixes = (
            "CREATE TABLE",
            "ALTER TABLE",
            "DELETE FROM",
            "INSERT INTO",
            "UPDATE ",
            "SET FOREIGN_KEY_CHECKS",
            "START TRANSACTION",
            "COMMIT",
        )
        return any(line.lstrip().upper().startswith(prefixes) for line in sql_text.splitlines())

    def _run_execute_sql(self) -> None:
        sql_text = self.output.get("1.0", tk.END).strip()
        if not sql_text:
            self._set_status("No hay SQL para ejecutar.")
            return
        if not self._has_executable_sql(sql_text):
            self._set_status("El area de texto no contiene sentencias ejecutables.")
            return
        if not messagebox.askyesno(
            "Ejecutar SQL",
            "Se ejecutaran las sentencias actuales en el servidor DESTINO.\n\n"
            "Esta accion modificara la base de datos. ¿Continuar?",
        ):
            self._set_status("Ejecucion cancelada.")
            return
        self._save_config()
        self._set_busy(True)
        self._set_status("Ejecutando SQL en destino...")
        threading.Thread(target=self._execute_sql_worker, args=(sql_text,), daemon=True).start()

    def _execute_sql_worker(self, sql_text: str) -> None:
        conn: pymysql.connections.Connection | None = None
        temp_pem: str | None = None
        foreign_key_checks_disabled = False
        try:
            chunk_size = self._execute_chunk_size()
            pause_seconds = self._execute_pause_seconds()
            env_tgt_path = self._resolve_env_path_from_input(self.env_tgt_var.get(), self._env_tgt_full_path)
            self._env_tgt_full_path = env_tgt_path
            env_tgt = load_connection_env(env_tgt_path)
            conn, temp_pem = connect_mysql(env_tgt, None)

            raw_statements = [
                statement
                for statement in split_sql_script(sql_text)
                if statement.strip() and not is_transaction_control_statement(statement)
            ]
            statements: list[str] = []
            for statement in raw_statements:
                statements.extend(split_statement_for_execution(statement, chunk_size))

            if not statements:
                raise ValueError("No hay sentencias ejecutables despues de preparar el SQL.")

            executed = 0
            with conn.cursor() as cursor:
                for statement in statements:
                    upper_statement = statement.lstrip().upper()
                    cursor.execute(statement)
                    executed += 1
                    if upper_statement.startswith("SET FOREIGN_KEY_CHECKS=0"):
                        foreign_key_checks_disabled = True
                    elif upper_statement.startswith("SET FOREIGN_KEY_CHECKS=1"):
                        foreign_key_checks_disabled = False
                    self.after(
                        0,
                        lambda done=executed, total=len(statements): self._set_status(
                            f"Ejecutando SQL en destino... {done}/{total} lote(s)."
                        ),
                    )
                    if pause_seconds:
                        time.sleep(pause_seconds)

            self.after(
                0,
                lambda: self._set_status(
                    f"SQL ejecutado correctamente por lotes. Sentencias procesadas: {executed}."
                ),
            )
            self.after(0, lambda: messagebox.showinfo("Sincronizar Tabla", "SQL ejecutado correctamente en destino."))
        except Exception as exc:
            exc_text = str(exc)
            error_msg = f"{exc}\n\n{traceback.format_exc()}"
            self.after(0, self._show_sql_view)
            self.after(0, lambda: self._set_output(error_msg))
            self.after(0, lambda: self._set_status("Error al ejecutar SQL."))
            self.after(0, lambda: messagebox.showerror("Sincronizar Tabla", exc_text))
        finally:
            if conn is not None and foreign_key_checks_disabled:
                try:
                    with conn.cursor() as cursor:
                        cursor.execute("SET FOREIGN_KEY_CHECKS=1")
                except Exception:
                    pass
            if conn is not None:
                conn.close()
            if temp_pem:
                try:
                    os.unlink(temp_pem)
                except OSError:
                    pass
            self.after(0, lambda: self._set_busy(False))

    def _set_busy(self, busy: bool) -> None:
        if busy:
            self.btn_generate.state(["disabled"])
            self.btn_diff.state(["disabled"])
            self.btn_load_options.state(["disabled"])
            self.btn_all_tables.state(["disabled"])
            self.btn_settings.state(["disabled"])
            self.btn_execute_sql.state(["disabled"])
        else:
            self.btn_generate.state(["!disabled"])
            self.btn_diff.state(["!disabled"])
            self.btn_load_options.state(["!disabled"])
            self.btn_all_tables.state(["!disabled"])
            self.btn_settings.state(["!disabled"])
            self.btn_execute_sql.state(["!disabled"])

    def _selected_table_pairs(self, db_names: list[str]) -> list[tuple[str, str, str]]:
        src_tables = self._selected_source_tables()
        if not src_tables:
            raise ValueError("Debes escribir al menos una tabla, una por linea.")
        pairs: list[tuple[str, str, str]] = []
        for table in src_tables:
            if "." in table:
                schema, table_name = split_schema_table(table, db_names[0] if db_names else "", "Tabla")
                pairs.append((schema, table_name, table_name))
            else:
                if not db_names:
                    raise ValueError("Indica una BBDD o escribe las tablas con formato base.tabla.")
                for db_name in db_names:
                    pairs.append((db_name, table, table))
        return pairs

    def _collect_table_comparison_data(
        self,
        src_conn: pymysql.connections.Connection,
        tgt_conn: pymysql.connections.Connection,
        env_src: dict[str, Any],
        env_tgt: dict[str, Any],
        db_src: str,
        db_tgt: str,
        src_table_input: str,
        tgt_table_input: str,
    ) -> dict[str, Any]:
        src_schema, src_table = split_schema_table(src_table_input, db_src, "Tabla origen")
        tgt_schema, tgt_table = split_schema_table(tgt_table_input, db_tgt, "Tabla destino")

        src_table_exists = table_exists(src_conn, src_schema, src_table)
        tgt_table_exists = table_exists(tgt_conn, tgt_schema, tgt_table)

        if not src_table_exists and not tgt_table_exists:
            raise ValueError(
                f"La tabla no existe en ninguno de los servidores.\n"
                f"Origen: {src_schema}.{src_table}\n"
                f"Destino: {tgt_schema}.{tgt_table}"
            )

        result: dict[str, Any] = {
            "env_src": env_src,
            "env_tgt": env_tgt,
            "src_schema": src_schema,
            "src_table": src_table,
            "tgt_schema": tgt_schema,
            "tgt_table": tgt_table,
            "src_table_exists": src_table_exists,
            "tgt_table_exists": tgt_table_exists,
        }

        if src_table_exists and not tgt_table_exists:
            create_table_sql = fetch_create_table(src_conn, src_schema, src_table)
            result["mode"] = "create_table"
            result["create_table_sql"] = create_table_sql
            result["src_columns"] = fetch_columns(src_conn, src_schema, src_table)
            result["source_row_count"] = fetch_row_count(src_conn, src_schema, src_table)
            return result

        if not src_table_exists and tgt_table_exists:
            result["mode"] = "table_only_in_target"
            result["tgt_columns"] = fetch_columns(tgt_conn, tgt_schema, tgt_table)
            return result

        src_col_defs = fetch_column_definitions(src_conn, src_schema, src_table)
        tgt_col_defs = fetch_column_definitions(tgt_conn, tgt_schema, tgt_table)
        src_columns = [str(col["COLUMN_NAME"]) for col in src_col_defs]
        tgt_columns = [str(col["COLUMN_NAME"]) for col in tgt_col_defs]
        if not src_columns:
            raise ValueError(f"La tabla origen {src_schema}.{src_table} no tiene columnas.")
        if not tgt_columns:
            raise ValueError(f"La tabla destino {tgt_schema}.{tgt_table} no tiene columnas.")

        src_set = set(src_columns)
        tgt_set = set(tgt_columns)
        missing_in_target = [col for col in src_columns if col not in tgt_set]
        extra_in_target = [col for col in tgt_columns if col not in src_set]
        common_columns = [col for col in src_columns if col in tgt_set]
        sync_columns = list(src_columns)
        geometry_columns = extract_geometry_columns(src_col_defs) | extract_geometry_columns(tgt_col_defs)

        result["mode"] = "sync_rows"
        result["src_columns"] = src_columns
        result["tgt_columns"] = tgt_columns
        result["common_columns"] = common_columns
        result["sync_columns"] = sync_columns
        result["geometry_columns"] = geometry_columns
        result["missing_in_target"] = missing_in_target
        result["extra_in_target"] = extra_in_target

        if missing_in_target:
            missing_col_defs = [col for col in src_col_defs if col["COLUMN_NAME"] in set(missing_in_target)]
            result["missing_column_definitions"] = missing_col_defs
            result["tgt_columns_for_alter"] = list(tgt_columns)

        if not common_columns:
            result["source_rows"] = []
            result["target_rows"] = []
            result["key_columns"] = []
            return result

        key_columns = parse_key_columns(self.keys_var.get(), src_columns)
        if not key_columns:
            key_columns = fetch_primary_key_columns(src_conn, src_schema, src_table)
        if not key_columns:
            raise ValueError(
                f"No hay PRIMARY KEY detectada en {src_schema}.{src_table}. "
                "Indica columnas clave manuales (separadas por comas)."
            )

        missing_key_in_target = [col for col in key_columns if col not in tgt_set]
        if missing_key_in_target:
            raise ValueError(
                "No se puede sincronizar ignorando claves.\n"
                f"Tabla: {src_schema}.{src_table} -> {tgt_schema}.{tgt_table}\n"
                f"Columnas clave no encontradas en destino: {', '.join(missing_key_in_target)}"
            )

        record_range = self._record_range()
        row_offset: int | None = None
        row_limit: int | None = None
        if record_range is not None:
            row_offset, row_limit = record_range
            result["record_range_start"] = row_offset + 1
            result["record_range_end"] = row_offset + row_limit

        source_rows = fetch_rows(
            src_conn,
            src_schema,
            src_table,
            sync_columns,
            geometry_columns,
            order_columns=key_columns if record_range is not None else None,
            row_offset=row_offset,
            row_limit=row_limit,
        )
        target_rows = fetch_rows(
            tgt_conn,
            tgt_schema,
            tgt_table,
            common_columns,
            geometry_columns,
            order_columns=key_columns if record_range is not None else None,
            row_offset=row_offset,
            row_limit=row_limit,
        )

        result["key_columns"] = key_columns
        result["source_rows"] = source_rows
        result["target_rows"] = target_rows

        return result

    def _collect_all_comparison_data(self) -> list[dict[str, Any]]:
        src_conn: pymysql.connections.Connection | None = None
        tgt_conn: pymysql.connections.Connection | None = None
        src_temp_pem: str | None = None
        tgt_temp_pem: str | None = None
        try:
            self._sync_target_selection_if_needed()
            env_src_path = self._resolve_env_path_from_input(self.env_src_var.get(), self._env_src_full_path)
            env_tgt_path = self._resolve_env_path_from_input(self.env_tgt_var.get(), self._env_tgt_full_path)
            self._env_src_full_path = env_src_path
            self._env_tgt_full_path = env_tgt_path

            env_src = load_connection_env(env_src_path)
            env_tgt = load_connection_env(env_tgt_path)

            db_names = self._resolve_databases_for_selected_tables(env_src)
            table_pairs = self._selected_table_pairs(db_names)
            referenced_databases = sorted({db_name for db_name, _src_table, _tgt_table in table_pairs})
            src_databases = set(self._fetch_databases_for_env(env_src))
            tgt_databases = set(self._fetch_databases_for_env(env_tgt))
            missing_dbs = [db for db in referenced_databases if db not in src_databases or db not in tgt_databases]
            if missing_dbs:
                raise ValueError(f"BBDD no encontradas en ambos servidores: {', '.join(missing_dbs)}")

            src_conn, src_temp_pem = connect_mysql(env_src, None)
            tgt_conn, tgt_temp_pem = connect_mysql(env_tgt, None)

            return [
                self._collect_table_comparison_data(
                    src_conn=src_conn,
                    tgt_conn=tgt_conn,
                    env_src=env_src,
                    env_tgt=env_tgt,
                    db_src=db_name,
                    db_tgt=db_name,
                    src_table_input=src_table_input,
                    tgt_table_input=tgt_table_input,
                )
                for db_name, src_table_input, tgt_table_input in table_pairs
            ]
        finally:
            if src_conn is not None:
                src_conn.close()
            if tgt_conn is not None:
                tgt_conn.close()
            if src_temp_pem:
                try:
                    os.unlink(src_temp_pem)
                except OSError:
                    pass
            if tgt_temp_pem:
                try:
                    os.unlink(tgt_temp_pem)
                except OSError:
                    pass

    def _collect_comparison_data(self) -> dict[str, Any]:
        compare_data = self._collect_all_comparison_data()
        if len(compare_data) != 1:
            raise ValueError("Selecciona una sola tabla para esta vista.")
        return compare_data[0]

    def _collect_full_check_data(
        self,
    ) -> tuple[dict[str, str], int, dict[str, tuple[dict[str, str], dict[str, str]]]]:
        src_conn: pymysql.connections.Connection | None = None
        tgt_conn: pymysql.connections.Connection | None = None
        src_temp_pem: str | None = None
        tgt_temp_pem: str | None = None
        try:
            env_src_path = self._resolve_env_path_from_input(self.env_src_var.get(), self._env_src_full_path)
            env_tgt_path = self._resolve_env_path_from_input(self.env_tgt_var.get(), self._env_tgt_full_path)
            self._env_src_full_path = env_src_path
            self._env_tgt_full_path = env_tgt_path

            env_src = load_connection_env(env_src_path)
            env_tgt = load_connection_env(env_tgt_path)
            db_names = self._resolve_databases_for_selected_tables(env_src)
            table_pairs = self._selected_table_pairs(db_names)
            schemas = sorted({db_name for db_name, _src_table, _tgt_table in table_pairs})
            selected_tables = {f"{schema}.{src_table}" for schema, src_table, _tgt_table in table_pairs}

            src_databases = set(self._fetch_databases_for_env(env_src))
            tgt_databases = set(self._fetch_databases_for_env(env_tgt))
            missing_dbs = [db for db in schemas if db not in src_databases or db not in tgt_databases]
            if missing_dbs:
                raise ValueError(f"BBDD no encontradas en ambos servidores: {', '.join(missing_dbs)}")

            src_conn, src_temp_pem = connect_mysql(env_src, None)
            tgt_conn, tgt_temp_pem = connect_mysql(env_tgt, None)

            table_src: dict[str, str] = {}
            table_tgt: dict[str, str] = {}
            column_src: dict[str, str] = {}
            column_tgt: dict[str, str] = {}
            for schema, src_table, tgt_table in table_pairs:
                src_key = f"{schema}.{src_table}"
                tgt_key = f"{schema}.{tgt_table}"
                if table_exists(src_conn, schema, src_table):
                    table_src[src_key] = normalize_metadata_sql(fetch_create_table(src_conn, schema, src_table))
                    for col_name, col_metadata in fetch_column_metadata_map(src_conn, schema, src_table).items():
                        column_src[f"{src_key}.{col_name}"] = col_metadata
                if table_exists(tgt_conn, schema, tgt_table):
                    table_tgt[tgt_key] = normalize_metadata_sql(fetch_create_table(tgt_conn, schema, tgt_table))
                    for col_name, col_metadata in fetch_column_metadata_map(tgt_conn, schema, tgt_table).items():
                        column_tgt[f"{tgt_key}.{col_name}"] = col_metadata

            section_maps = {
                "tables": (table_src, table_tgt),
                "columns": (column_src, column_tgt),
                "triggers": (
                    fetch_trigger_metadata(src_conn, schemas, selected_tables),
                    fetch_trigger_metadata(tgt_conn, schemas, selected_tables),
                ),
                "procedures": (
                    fetch_routine_metadata(src_conn, schemas, "PROCEDURE"),
                    fetch_routine_metadata(tgt_conn, schemas, "PROCEDURE"),
                ),
                "functions": (
                    fetch_routine_metadata(src_conn, schemas, "FUNCTION"),
                    fetch_routine_metadata(tgt_conn, schemas, "FUNCTION"),
                ),
                "views": (
                    fetch_view_metadata(src_conn, schemas),
                    fetch_view_metadata(tgt_conn, schemas),
                ),
                "events": (
                    fetch_event_metadata(src_conn, schemas),
                    fetch_event_metadata(tgt_conn, schemas),
                ),
            }

            section_texts: dict[str, str] = {}
            total_differences = 0
            comparison_maps: dict[str, tuple[dict[str, str], dict[str, str]]] = {}
            for section_key, section_title in FULL_CHECK_SECTIONS:
                if section_key == "data":
                    continue
                source_map, target_map = section_maps[section_key]
                section_text, diff_count = diff_metadata_maps(section_title, source_map, target_map)
                section_texts[section_key] = section_text
                total_differences += diff_count
                if section_key in SIDE_BY_SIDE_COMPARISON_SECTIONS:
                    comparison_maps[section_key] = (source_map, target_map)
            return section_texts, total_differences, comparison_maps
        finally:
            if src_conn is not None:
                src_conn.close()
            if tgt_conn is not None:
                tgt_conn.close()
            if src_temp_pem:
                try:
                    os.unlink(src_temp_pem)
                except OSError:
                    pass
            if tgt_temp_pem:
                try:
                    os.unlink(tgt_temp_pem)
                except OSError:
                    pass

    def _run_generate(self) -> None:
        self._save_config()
        self._set_busy(True)
        self._set_status("Generando SQL...")
        threading.Thread(target=self._generate_worker, daemon=True).start()

    def _run_show_differences(self) -> None:
        self._save_config()
        self._set_busy(True)
        self._set_status("Calculando diferencias...")
        threading.Thread(target=self._show_differences_worker, daemon=True).start()

    def _build_sql_section(
        self,
        compare_data: dict[str, Any],
        limit_records: int | None = None,
    ) -> tuple[list[str], dict[str, int]]:
        mode = compare_data.get("mode", "sync_rows")
        src_schema = compare_data["src_schema"]
        src_table = compare_data["src_table"]
        tgt_schema = compare_data["tgt_schema"]
        tgt_table = compare_data["tgt_table"]

        lines = [
            "-- ============================================",
            f"-- TABLA: {src_schema}.{src_table} -> {tgt_schema}.{tgt_table}",
            "-- ============================================",
        ]

        if mode == "create_table":
            create_table_sql = qualify_create_table_sql(compare_data["create_table_sql"], tgt_schema, tgt_table)
            src_columns = compare_data.get("src_columns", [])
            source_rows = int(compare_data.get("source_row_count", 0))
            lines.extend([
                "-- MODO: Crear tabla en destino (no existe en destino)",
                f"-- Columnas ({len(src_columns)}): {', '.join(src_columns)}",
                f"-- Filas origen: {source_rows}",
                "-- Incluye definicion completa de MySQL: indices, constraints y foreign keys.",
                f"-- Crear tabla {tgt_schema}.{tgt_table} en destino",
                create_table_sql + ";",
                "",
            ])
            return lines, {
                "creates": 1,
                "deletes": 0,
                "inserts": source_rows,
                "updates": 0,
                "source_rows": source_rows,
                "target_rows": 0,
            }

        if mode == "table_only_in_target":
            tgt_columns = compare_data.get("tgt_columns", [])
            lines.extend([
                "-- MODO: Tabla solo existe en destino",
                f"-- La tabla {src_schema}.{src_table} NO existe en el servidor de ORIGEN.",
                f"-- Columnas en destino ({len(tgt_columns)}): {', '.join(tgt_columns)}",
                "-- No se genera SQL. Si deseas eliminar la tabla del destino, usa:",
                f"-- DROP TABLE {tgt_schema}.{tgt_table};",
                "",
            ])
            return lines, {"creates": 0, "deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}

        source_rows = compare_data["source_rows"]
        target_rows = compare_data["target_rows"]
        common_columns = compare_data["common_columns"]
        sync_columns = compare_data.get("sync_columns", common_columns)
        key_columns = compare_data["key_columns"]
        geometry_columns = compare_data.get("geometry_columns", set())
        missing_in_target = compare_data.get("missing_in_target", [])
        extra_in_target = compare_data.get("extra_in_target", [])

        statements: list[str] = []
        if missing_in_target:
            missing_col_defs = compare_data.get("missing_column_definitions", [])
            tgt_columns_for_alter = compare_data.get("tgt_columns_for_alter", [])
            alter_stmts = build_alter_table_add_columns(
                tgt_schema, tgt_table, missing_col_defs, list(tgt_columns_for_alter)
            )
            if alter_stmts:
                statements.append("-- AGREGAR COLUMNAS FALTANTES EN DESTINO")
                statements.extend(alter_stmts)
                statements.append("")

        diff_statements, stats = build_sql_diff(
            source_rows=source_rows,
            target_rows=target_rows,
            schema_target=tgt_schema,
            table_target=tgt_table,
            all_columns=sync_columns,
            key_columns=key_columns,
            force_update_columns=set(missing_in_target),
            geometry_columns=geometry_columns,
            limit_records=limit_records,
            delete_one_by_one=self.delete_one_by_one_var.get(),
            insert_one_by_one=self.insert_one_by_one_var.get(),
            update_one_by_one=self.update_one_by_one_var.get(),
        )
        generated_records = self._total_different_records(stats)
        pending_records = self._total_pending_records(stats)

        lines.extend([
            f"-- CLAVE: {', '.join(key_columns)}",
            f"-- Columnas sincronizadas ({len(sync_columns)}): {', '.join(sync_columns)}",
            f"-- Columnas ya existentes en destino ({len(common_columns)}): {', '.join(common_columns)}",
            f"-- Filas origen: {stats['source_rows']}",
            f"-- Filas destino: {stats['target_rows']}",
            f"-- DELETE: {stats['deletes']} | INSERT: {stats['inserts']} | UPDATE: {stats['updates']}",
        ])
        if "record_range_start" in compare_data and "record_range_end" in compare_data:
            lines.append(
                f"-- Rango consultado: registros {compare_data['record_range_start']} "
                f"a {compare_data['record_range_end']} ordenados por clave."
            )
        statement_modes = []
        if self.delete_one_by_one_var.get():
            statement_modes.append("DELETE una a una")
        if self.insert_one_by_one_var.get():
            statement_modes.append("INSERT una a una")
        if self.update_one_by_one_var.get():
            statement_modes.append("UPDATE una a una")
        if statement_modes:
            lines.append(f"-- Modo sentencias: {', '.join(statement_modes)}.")
        if limit_records is not None and generated_records < pending_records:
            lines.append(f"-- LIMITADO: generados {generated_records} de {pending_records} registros pendientes.")
        if missing_in_target:
            lines.append(f"-- Columnas agregadas: {', '.join(missing_in_target)}")
        if extra_in_target:
            lines.append(f"-- AVISO: Columnas solo en destino (no comparadas): {', '.join(extra_in_target)}")
        lines.append("")
        if statements or diff_statements:
            lines.extend(statements)
            lines.extend(diff_statements)
        else:
            lines.append("-- No hay diferencias.")
        lines.append("")

        stats = dict(stats)
        stats["creates"] = 0
        return lines, stats

    def _comparison_stats(self, compare_data: dict[str, Any]) -> dict[str, int]:
        mode = compare_data.get("mode", "sync_rows")
        if mode == "create_table":
            source_rows = int(compare_data.get("source_row_count", 0))
            return {
                "creates": 1,
                "deletes": 0,
                "inserts": source_rows,
                "updates": 0,
                "source_rows": source_rows,
                "target_rows": 0,
            }
        if mode == "table_only_in_target":
            return {"creates": 0, "deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}

        common_columns = compare_data["common_columns"]
        sync_columns = compare_data.get("sync_columns", common_columns)
        statements, stats = build_sql_diff(
            source_rows=compare_data["source_rows"],
            target_rows=compare_data["target_rows"],
            schema_target=compare_data["tgt_schema"],
            table_target=compare_data["tgt_table"],
            all_columns=sync_columns,
            key_columns=compare_data["key_columns"],
            force_update_columns=set(compare_data.get("missing_in_target", [])),
            geometry_columns=compare_data.get("geometry_columns", set()),
            delete_one_by_one=self.delete_one_by_one_var.get(),
            insert_one_by_one=self.insert_one_by_one_var.get(),
            update_one_by_one=self.update_one_by_one_var.get(),
        )
        stats = dict(stats)
        stats["creates"] = 0
        stats["statements"] = len(statements)
        return stats

    def _write_pending_tables_report(self, compare_data_list: list[dict[str, Any]]) -> Path:
        timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        report_path = Path(__file__).resolve().with_name(f"tablas_pendientes_sincronizar_{timestamp}.txt")
        lines = [
            "TABLAS PENDIENTES DE SINCRONIZAR",
            f"Fecha: {dt.datetime.now().isoformat(sep=' ', timespec='seconds')}",
            "",
        ]

        pending_tables: dict[str, dict[str, Any]] = {}
        for compare_data in compare_data_list:
            stats = self._comparison_stats(compare_data)
            pending_records = self._total_different_records(stats)
            mode = str(compare_data.get("mode", "sync_rows"))
            include_table = pending_records > 0 or mode == "table_only_in_target"
            if not include_table:
                continue

            table_name = str(compare_data["src_table"])
            item = pending_tables.setdefault(
                table_name,
                {
                    "creates": 0,
                    "deletes": 0,
                    "inserts": 0,
                    "updates": 0,
                    "total": 0,
                    "table_only_in_target": False,
                    "missing_columns": set(),
                    "extra_columns": set(),
                },
            )
            item["creates"] += int(stats.get("creates", 0))
            item["deletes"] += int(stats.get("deletes", 0))
            item["inserts"] += int(stats.get("inserts", 0))
            item["updates"] += int(stats.get("updates", 0))
            item["total"] += pending_records
            item["table_only_in_target"] = bool(item["table_only_in_target"] or mode == "table_only_in_target")
            item["missing_columns"].update(str(col) for col in compare_data.get("missing_in_target", []))
            item["extra_columns"].update(str(col) for col in compare_data.get("extra_in_target", []))

        total_records = 0
        for index, table_name in enumerate(sorted(pending_tables), start=1):
            item = pending_tables[table_name]
            total_records += int(item["total"])
            lines.append(f"{index}. {table_name}")
            lines.append(
                "   "
                f"CREATE: {item['creates']} | "
                f"DELETE: {item['deletes']} | "
                f"INSERT: {item['inserts']} | "
                f"UPDATE: {item['updates']} | "
                f"TOTAL REGISTROS: {item['total']}"
            )
            if item["table_only_in_target"]:
                lines.append("   AVISO: tabla solo existe en destino; no se genera SQL automatico.")
            missing_columns = sorted(item["missing_columns"])
            if missing_columns:
                lines.append(f"   Columnas a agregar: {', '.join(missing_columns)}")
            extra_columns = sorted(item["extra_columns"])
            if extra_columns:
                lines.append(f"   Columnas solo en destino: {', '.join(extra_columns)}")
            lines.append("")

        pending_count = len(pending_tables)
        if pending_count == 0:
            lines.append("No hay tablas pendientes de sincronizar.")
        else:
            lines.extend([
                "RESUMEN",
                f"Tablas pendientes: {pending_count}",
                f"Registros distintos en destino: {total_records}",
            ])

        report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return report_path

    def _maybe_write_pending_tables_report(self, compare_data_list: list[dict[str, Any]]) -> Path | None:
        if not self.pending_report_var.get():
            return None
        return self._write_pending_tables_report(compare_data_list)

    def _report_status_suffix(self, report_path: Path | None) -> str:
        if report_path is None:
            return ""
        return f" | TXT: {report_path.name}"

    def _generate_worker(self) -> None:
        try:
            limit_records = self._first_records_limit()
            remaining_records = limit_records
            compare_data_list = self._collect_all_comparison_data()
            env_src = compare_data_list[0]["env_src"]
            env_tgt = compare_data_list[0]["env_tgt"]

            create_body: list[str] = []
            sync_body: list[str] = []
            totals = {"creates": 0, "deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}
            full_totals = {"deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}
            ordered_compare_data = sorted(
                compare_data_list,
                key=lambda item: 0 if item.get("mode") == "create_table" else 1,
            )
            for compare_data in ordered_compare_data:
                section_lines, stats = self._build_sql_section(compare_data, limit_records=remaining_records)
                if compare_data.get("mode") == "create_table":
                    create_body.extend(section_lines)
                else:
                    sync_body.extend(section_lines)
                for key in totals:
                    totals[key] += int(stats.get(key, 0))
                for key in ("source_rows", "target_rows"):
                    full_totals[key] += int(stats.get(key, 0))
                full_totals["deletes"] += int(stats.get("total_deletes", stats.get("deletes", 0)))
                full_totals["inserts"] += int(stats.get("total_inserts", stats.get("inserts", 0)))
                full_totals["updates"] += int(stats.get("total_updates", stats.get("updates", 0)))
                if remaining_records is not None and compare_data.get("mode") == "sync_rows":
                    remaining_records = max(0, remaining_records - self._total_different_records(stats))

            header = [
                "-- SINCRONIZACION DE TABLAS",
                f"-- ORIGEN (fuente):  {env_src['_MYSQL_HOST']}",
                f"-- DESTINO (objetivo): {env_tgt['_MYSQL_HOST']}",
                f"-- Tablas seleccionadas: {len(compare_data_list)}",
                f"-- Filas origen: {totals['source_rows']}",
                f"-- Filas destino: {totals['target_rows']}",
                (
                    f"-- CREATE: {totals['creates']} | DELETE: {totals['deletes']} | "
                    f"INSERT: {totals['inserts']} | UPDATE: {totals['updates']}"
                ),
                "",
            ]
            if limit_records is not None:
                header.extend([
                    f"-- Limite activado: primeros {limit_records} registros de sincronizacion.",
                    (
                        f"-- Total pendiente sin limitar: DELETE: {full_totals['deletes']} | "
                        f"INSERT: {full_totals['inserts']} | UPDATE: {full_totals['updates']}"
                    ),
                    "",
                ])
            body: list[str] = []
            if create_body:
                body.extend([
                    "-- CREACION DE TABLAS (prioridad alta)",
                    "SET FOREIGN_KEY_CHECKS=0;",
                    "",
                ])
                body.extend(create_body)
                body.extend([
                    "SET FOREIGN_KEY_CHECKS=1;",
                    "",
                ])
            body.extend(["START TRANSACTION;", ""])
            body.extend(sync_body)
            body.append("COMMIT;")
            sql_text = "\n".join(header + body) + "\n"
            diff_total = (
                int(full_totals["deletes"])
                + int(full_totals["inserts"])
                + int(full_totals["updates"])
            )
            report_path = self._maybe_write_pending_tables_report(compare_data_list)
            report_suffix = self._report_status_suffix(report_path)
            limit_suffix = f" | Limite: primeros {limit_records} registros" if limit_records is not None else ""
            self.after(0, self._show_sql_view)
            self.after(0, lambda: self._set_output(sql_text))
            self.after(0, lambda: self._set_diff_count(diff_total))
            self.after(
                0,
                lambda: self._set_status(
                    f"SQL generado para {len(compare_data_list)} tabla(s). "
                    f"DELETE: {totals['deletes']} | INSERT: {totals['inserts']} | UPDATE: {totals['updates']}"
                    f"{limit_suffix}"
                    f"{report_suffix}"
                ),
            )
        except Exception as exc:
            exc_text = str(exc)
            error_msg = f"{exc}\n\n{traceback.format_exc()}"
            self.after(0, self._show_sql_view)
            self.after(0, lambda: self._set_output(error_msg))
            self.after(0, lambda: self._set_status("Error al generar SQL."))
            self.after(0, lambda: messagebox.showerror("Sincronizar Tabla", exc_text))
        finally:
            self.after(0, lambda: self._set_busy(False))

    def _show_differences_worker(self) -> None:
        try:
            compare_data_list = self._collect_all_comparison_data()
            report_path = self._maybe_write_pending_tables_report(compare_data_list)
            report_suffix = self._report_status_suffix(report_path)
            if self.check_all_var.get():
                full_section_texts, full_diff_count, full_comparison_maps = self._collect_full_check_data()
                totals = {"creates": 0, "deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}
                data_lines = ["Datos", "=====", "", f"Tablas comparadas: {len(compare_data_list)}", ""]
                changed_data_tables: list[str] = []
                for compare_data in compare_data_list:
                    stats = self._comparison_stats(compare_data)
                    for key in totals:
                        totals[key] += int(stats.get(key, 0))
                    table_diff_count = self._total_different_records(stats)
                    table_name = f"{compare_data['src_schema']}.{compare_data['src_table']}"
                    if table_diff_count:
                        changed_data_tables.append(table_name)
                    data_lines.extend([
                        f"{table_name} -> "
                        f"{compare_data['tgt_schema']}.{compare_data['tgt_table']}",
                        (
                            f"  Filas origen: {stats['source_rows']} | Filas destino: {stats['target_rows']} | "
                            f"CREATE: {stats['creates']} | DELETE: {stats['deletes']} | "
                            f"INSERT: {stats['inserts']} | UPDATE: {stats['updates']}"
                        ),
                        "",
                    ])
                data_diff_total = self._total_different_records(totals)
                data_lines.extend([
                    "TOTALES",
                    (
                        f"Filas origen: {totals['source_rows']} | Filas destino: {totals['target_rows']} | "
                        f"CREATE: {totals['creates']} | DELETE: {totals['deletes']} | "
                        f"INSERT: {totals['inserts']} | UPDATE: {totals['updates']}"
                    ),
                    f"Registros distintos en destino: {data_diff_total}",
                ])
                data_lines.extend([
                    "",
                    "Resumen simplificado:",
                    (
                        f"- {len(changed_data_tables)} tabla(s) con diferencias de datos; "
                        f"CREATE: {totals['creates']}; DELETE: {totals['deletes']}; "
                        f"INSERT: {totals['inserts']}; UPDATE: {totals['updates']}."
                    ),
                ])
                if changed_data_tables:
                    data_lines.append(f"- Tablas con diferencias: {', '.join(changed_data_tables)}.")
                else:
                    data_lines.append("- No hay tablas con diferencias de datos.")
                full_section_texts["data"] = "\n".join(data_lines) + "\n"

                def ui_update_full_check() -> None:
                    self._set_full_check_output(full_section_texts)
                    self._set_full_check_comparison_maps(full_comparison_maps)
                    self._show_full_check_view()
                    self._set_diff_count(data_diff_total)
                    self._set_status(
                        f"Comprobacion completa: datos {data_diff_total} diferencia(s), "
                        f"estructura {full_diff_count} diferencia(s).{report_suffix}"
                    )

                self.after(0, ui_update_full_check)
                return

            if len(compare_data_list) > 1:
                totals = {"creates": 0, "deletes": 0, "inserts": 0, "updates": 0, "source_rows": 0, "target_rows": 0}
                lines = ["-- RESUMEN DE DIFERENCIAS", f"-- Tablas comparadas: {len(compare_data_list)}", ""]
                for compare_data in compare_data_list:
                    stats = self._comparison_stats(compare_data)
                    for key in totals:
                        totals[key] += int(stats.get(key, 0))
                    lines.extend([
                        f"-- {compare_data['src_schema']}.{compare_data['src_table']} -> "
                        f"{compare_data['tgt_schema']}.{compare_data['tgt_table']}",
                        (
                            f"--   Filas origen: {stats['source_rows']} | Filas destino: {stats['target_rows']} | "
                            f"CREATE: {stats['creates']} | DELETE: {stats['deletes']} | "
                            f"INSERT: {stats['inserts']} | UPDATE: {stats['updates']}"
                        ),
                    ])
                    missing_in_target = compare_data.get("missing_in_target", [])
                    extra_in_target = compare_data.get("extra_in_target", [])
                    if missing_in_target:
                        lines.append(f"--   Columnas a agregar: {', '.join(missing_in_target)}")
                    if extra_in_target:
                        lines.append(f"--   Columnas solo en destino: {', '.join(extra_in_target)}")
                    lines.append("")

                lines.extend([
                    "-- TOTALES",
                    (
                        f"-- Filas origen: {totals['source_rows']} | Filas destino: {totals['target_rows']} | "
                        f"CREATE: {totals['creates']} | DELETE: {totals['deletes']} | "
                        f"INSERT: {totals['inserts']} | UPDATE: {totals['updates']}"
                    ),
                    "",
                ])
                summary_text = "\n".join(lines)
                diff_total = self._total_different_records(totals)
                self.after(0, self._show_sql_view)
                self.after(0, lambda: self._set_output(summary_text))
                self.after(0, lambda: self._set_diff_count(diff_total))
                self.after(
                    0,
                    lambda: self._set_status(
                        f"Diferencias calculadas para {len(compare_data_list)} tabla(s). "
                        f"DELETE: {totals['deletes']} | INSERT: {totals['inserts']} | UPDATE: {totals['updates']}"
                        f"{report_suffix}"
                    ),
                )
                return

            compare_data = compare_data_list[0]
            mode = compare_data.get("mode", "sync_rows")

            if mode == "create_table":
                src_columns = compare_data.get("src_columns", [])
                src_schema = compare_data["src_schema"]
                src_table = compare_data["src_table"]
                tgt_schema = compare_data["tgt_schema"]
                tgt_table = compare_data["tgt_table"]

                def ui_update() -> None:
                    columns = src_columns
                    self.diff_src_tree.delete(*self.diff_src_tree.get_children())
                    self.diff_tgt_tree.delete(*self.diff_tgt_tree.get_children())
                    self.diff_src_tree["columns"] = columns
                    self.diff_tgt_tree["columns"] = columns
                    for col in columns:
                        self.diff_src_tree.heading(col, text=col)
                        self.diff_src_tree.column(col, width=160, minwidth=80, stretch=True, anchor="w")
                        self.diff_tgt_tree.heading(col, text=col)
                        self.diff_tgt_tree.column(col, width=160, minwidth=80, stretch=True, anchor="w")
                    self._show_diff_view()
                    self._set_status(
                        f"Tabla no existe en destino. Usa 'Generar SQL' para crear {tgt_schema}.{tgt_table}"
                        f"{report_suffix}"
                    )
                    self.diff_src_tree.master.configure(text=f"Estructura ORIGEN: {src_schema}.{src_table}")
                    self.diff_tgt_tree.master.configure(text=f"DESTINO: tabla no existe")

                self.after(0, ui_update)
                return

            if mode == "table_only_in_target":
                tgt_columns = compare_data.get("tgt_columns", [])
                src_schema = compare_data["src_schema"]
                src_table = compare_data["src_table"]
                tgt_schema = compare_data["tgt_schema"]
                tgt_table = compare_data["tgt_table"]

                def ui_update() -> None:
                    columns = tgt_columns
                    self.diff_src_tree.delete(*self.diff_src_tree.get_children())
                    self.diff_tgt_tree.delete(*self.diff_tgt_tree.get_children())
                    self.diff_src_tree["columns"] = columns
                    self.diff_tgt_tree["columns"] = columns
                    for col in columns:
                        self.diff_src_tree.heading(col, text=col)
                        self.diff_src_tree.column(col, width=160, minwidth=80, stretch=True, anchor="w")
                        self.diff_tgt_tree.heading(col, text=col)
                        self.diff_tgt_tree.column(col, width=160, minwidth=80, stretch=True, anchor="w")
                    self._show_diff_view()
                    self._set_status(
                        f"Tabla solo existe en destino. No hay datos que comparar.{report_suffix}"
                    )
                    self.diff_src_tree.master.configure(text=f"ORIGEN: tabla no existe")
                    self.diff_tgt_tree.master.configure(text=f"Estructura DESTINO: {tgt_schema}.{tgt_table}")

                self.after(0, ui_update)
                return

            source_by_key, target_by_key, only_source, only_target, both = split_row_differences_by_key(
                source_rows=compare_data["source_rows"],
                target_rows=compare_data["target_rows"],
                key_columns=compare_data["key_columns"],
            )
            key_columns = compare_data["key_columns"]
            common_columns = compare_data["common_columns"]
            sync_columns = compare_data.get("sync_columns", common_columns)
            geometry_columns = compare_data.get("geometry_columns", set())
            missing_in_target = compare_data.get("missing_in_target", [])
            update_columns = [col for col in sync_columns if col not in key_columns]
            changed_keys = [
                key
                for key in both
                if changed_columns_for_row(
                    source_by_key[key],
                    target_by_key[key],
                    update_columns,
                    force_update_columns=set(missing_in_target),
                    geometry_columns=geometry_columns,
                )
            ]
            source_only_rows = [source_by_key[key] for key in only_source]
            target_only_rows = [target_by_key[key] for key in only_target]
            source_changed_rows = [source_by_key[key] for key in changed_keys]
            target_changed_rows = [target_by_key[key] for key in changed_keys]

            columns = sync_columns
            src_schema = compare_data["src_schema"]
            src_table = compare_data["src_table"]
            tgt_schema = compare_data["tgt_schema"]
            tgt_table = compare_data["tgt_table"]
            extra_in_target = compare_data.get("extra_in_target", [])

            def ui_update() -> None:
                self._render_diff_rows(self.diff_src_tree, columns, source_only_rows + source_changed_rows)
                self._render_diff_rows(self.diff_tgt_tree, columns, target_changed_rows + target_only_rows)
                self._show_diff_view()
                self._set_diff_count(len(source_only_rows) + len(target_only_rows) + len(changed_keys))
                status = (
                    f"Diferencias cargadas. Solo origen: {len(source_only_rows)} | "
                    f"Solo destino: {len(target_only_rows)} | Modificadas: {len(changed_keys)}"
                )
                if missing_in_target:
                    status += f" | Columnas a agregar: {len(missing_in_target)}"
                if extra_in_target:
                    status += " (hay columnas solo en destino)"
                status += report_suffix
                self._set_status(status)
                self.diff_src_tree.master.configure(text=f"ORIGEN: faltan en destino + version nueva: {src_schema}.{src_table}")
                self.diff_tgt_tree.master.configure(text=f"DESTINO: version actual + sobran: {tgt_schema}.{tgt_table}")

            self.after(0, ui_update)
        except Exception as exc:
            exc_text = str(exc)
            error_msg = f"{exc}\n\n{traceback.format_exc()}"
            self.after(0, self._show_sql_view)
            self.after(0, lambda: self._set_output(error_msg))
            self.after(0, lambda: self._set_status("Error al calcular diferencias."))
            self.after(0, lambda: messagebox.showerror("Sincronizar Tabla", exc_text))
        finally:
            self.after(0, lambda: self._set_busy(False))


def main() -> None:
    app = SyncTablaApp()
    app.mainloop()


if __name__ == "__main__":
    main()
