#!/usr/bin/env python3
"""Genera un mapa HTML de puntos de red y contadores por balsa."""

from __future__ import annotations

import argparse
import gc
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as xml_escape

import folium
import openpyxl
import pymysql
from dotenv import dotenv_values


DATABASES_BY_BALSA = {
    "1": "hidrasmart_is_b1",
    "2": "hidrasmart_is_b2",
    "3": "hidrasmart_is_b3",
    "4": "hidrasmart_is_b4",
    "5": "hidrasmart_is_b5",
}

BALSA_SHEETS = {
    "hidrasmart_is_b1": "Balsa 1",
    "hidrasmart_is_b2": "Balsa 2",
    "hidrasmart_is_b3": "Balsa 3",
    "hidrasmart_is_b4": "Balsa 4",
    "hidrasmart_is_b5": "Balsa 5",
}

TRUTHY = {"1", "true", "yes", "on", "si", "s"}
IDENT_CHARS = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
NETWORK_POINTS_TABLE = "ge_puntos_red"
NETWORK_POINTS_CODE_COLUMN = "serina"
NETWORK_POINTS_GEOMETRY_COLUMN = "geometrygood"
CONDUCTIONS_TABLE = "ge_conducciones"
LEGACY_NODES_TABLE = "ge_nodos"
LEGACY_NODES_CODE_COLUMNS = ["idNodo", "codigo", "idPunto", "id"]
COMBINED_NODE_CODE_COLUMN = "__node_code"
COUNTER_ICON_OFFSET_PX = 2
MATPLOTLIB_NODE_MARKER_SIZE = 4
MATPLOTLIB_NODE_OFFSET_DOWN_DEG = 0.00025
COUNTER_STATUS_INSTALLED_NAME = "telemedida-telecontrol"
COUNTER_STATUS_EXCEL_NAME = "telemedida"
WGS84_PRJ = (
    'GEOGCS["WGS 84",DATUM["WGS_1984",'
    'SPHEROID["WGS 84",6378137,298.257223563]],'
    'PRIMEM["Greenwich",0],UNIT["degree",0.0174532925199433]]'
)


@dataclass(frozen=True)
class ExcelCounter:
    node_id: str
    pulgadas: Any
    riega: str
    general: str
    row_number: int


@dataclass
class MapData:
    database: str
    excel_path: Path
    output_path: Path
    image_path: Path
    shapefile_path: Path
    include_only_installed: bool
    include_only_excel: bool
    nodes: list[dict[str, Any]]
    existing_nodes: list[dict[str, Any]]
    existing_counters: list[dict[str, Any]]
    future_counters: list[dict[str, Any]]
    missing_excel_codes: list[str]
    conducciones_geojson: dict[str, Any]
    parcelas_geojson: dict[str, Any]


@dataclass(frozen=True)
class NodeCodeComparison:
    database: str
    excel_path: Path
    node_column: str
    excel_codes: list[str]
    db_codes: list[str]
    common_codes: list[str]
    only_excel_codes: list[str]
    only_db_codes: list[str]


@dataclass(frozen=True)
class CounterStatusShapefileResult:
    database: str
    installed_path: Path
    not_installed_path: Path
    installed_count: int
    not_installed_count: int
    excel_installed_count: int
    missing_excel_codes: list[str]


def script_dir() -> Path:
    root = project_root()
    candidates = [
        root / "old" / "Mapa_Contadores",
        root / "Mapa_Contadores",
        Path(__file__).resolve().parent,
    ]
    for candidate in candidates:
        if (candidate / "contador.png").is_file() or any(candidate.glob("*.xls*")):
            return candidate
    return candidates[0]


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def is_identifier(value: str) -> bool:
    return bool(value) and all(ch in IDENT_CHARS for ch in value)


def q_ident(identifier: str) -> str:
    if not is_identifier(identifier):
        raise ValueError(f"Identificador SQL invalido: {identifier!r}")
    return "`" + identifier.replace("`", "``") + "`"


def q_table(database: str, table: str) -> str:
    return f"{q_ident(database)}.{q_ident(table)}"


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value)).strip()
    return str(value).strip()


def normalize_header(value: Any) -> str:
    text = normalize_text(value).lower().replace(" ", "").replace("_", "")
    return "".join(
        char for char in unicodedata.normalize("NFKD", text) if not unicodedata.combining(char)
    )


def resolve_database(value: str) -> str:
    text = normalize_text(value).lower()
    if text.startswith("balsa"):
        text = text.replace("balsa", "").strip()
    if text.startswith("b"):
        text = text[1:]
    database = DATABASES_BY_BALSA.get(text, value.strip())
    if database not in BALSA_SHEETS:
        allowed = ", ".join(BALSA_SHEETS)
        raise ValueError(f"Base de datos no permitida: {value!r}. Usa una de: {allowed}.")
    return database


def default_excel_path() -> Path:
    candidates = [
        path
        for path in script_dir().glob("*.xls*")
        if path.is_file() and not path.name.startswith("~$")
    ]
    if not candidates:
        return script_dir() / "Contadores Manuales Penarroya.xlsx"
    return candidates[0]


def default_output_dir(include_only_installed: bool = False, include_only_excel: bool = False) -> Path:
    if include_only_installed and include_only_excel:
        raise ValueError("No se puede activar solo instalados y solo Excel a la vez.")
    if include_only_excel:
        return script_dir() / "hidrantes_por_instalar"
    if include_only_installed:
        return script_dir() / "hidrantes_instalados"
    return script_dir() / "hidrantes_completos"


def default_output_path(
    database: str,
    include_only_installed: bool = False,
    include_only_excel: bool = False,
) -> Path:
    return default_output_dir(include_only_installed, include_only_excel) / f"mapa_contadores_{database}.html"


def default_image_path(
    database: str,
    include_only_installed: bool = False,
    include_only_excel: bool = False,
) -> Path:
    return default_output_dir(include_only_installed, include_only_excel) / f"mapa_contadores_{database}.png"


def default_shapefile_path(
    database: str,
    include_only_installed: bool = False,
    include_only_excel: bool = False,
) -> Path:
    return default_output_dir(include_only_installed, include_only_excel) / f"mapa_contadores_{database}_shapefiles.zip"


def default_counter_icon_path() -> Path:
    return script_dir() / "contador.png"


def default_maps_output_dir() -> Path:
    return default_output_dir(False)


def default_installed_output_dir() -> Path:
    return default_output_dir(True)


def default_excel_output_dir() -> Path:
    return default_output_dir(False, True)


def default_installed_counter_shapefile_dir() -> Path:
    return script_dir() / COUNTER_STATUS_INSTALLED_NAME


def default_not_installed_counter_shapefile_dir() -> Path:
    return script_dir() / COUNTER_STATUS_EXCEL_NAME


def balsa_number_for_database(database: str) -> str:
    for number, mapped_database in DATABASES_BY_BALSA.items():
        if mapped_database == database:
            return number
    if "_b" in database:
        return database.rsplit("_b", 1)[1]
    return database


def counter_status_balsa_dir_name(database: str) -> str:
    return f"balsa_{balsa_number_for_database(database)}"


def default_counter_status_shapefile_path(database: str, installed: bool) -> Path:
    balsa_number = balsa_number_for_database(database)
    balsa_dir = counter_status_balsa_dir_name(database)
    if installed:
        return (
            default_installed_counter_shapefile_dir()
            / balsa_dir
            / f"{COUNTER_STATUS_INSTALLED_NAME}_balsa_{balsa_number}.shp"
        )
    return (
        default_not_installed_counter_shapefile_dir()
        / balsa_dir
        / f"{COUNTER_STATUS_EXCEL_NAME}_balsa_{balsa_number}.shp"
    )


def resolve_env_file(explicit_path: str | None = None) -> Path:
    if explicit_path:
        path = Path(explicit_path).expanduser().resolve()
        if path.is_file():
            return path
        raise FileNotFoundError(f"No existe el .env indicado: {path}")

    search_roots: list[Path] = []
    for root in [script_dir(), project_root(), Path.cwd(), *script_dir().parents[:4], *Path.cwd().parents[:4]]:
        resolved_root = root.resolve()
        if resolved_root not in search_roots:
            search_roots.append(resolved_root)

    candidates: list[Path] = []
    for root in search_roots:
        candidates.extend(
            [
                root / ".env",
                root / "Sincronizar Tabla" / ".env prod",
                root / "Sincronizar Tabla" / ".env prueba",
            ]
        )
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env en Mapa_Contadores, padres del repo ni Sincronizar Tabla.")


def load_env(env_path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(env_path))
    host = normalize_text(env.get("AZURE_MYSQL_HOST"))
    user = normalize_text(env.get("AZURE_MYSQL_USER") or env.get("USUARIO"))
    password = normalize_text(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE"))
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en el .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_ENV_PATH"] = str(env_path)
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = normalize_text(env.get("AZURE_MYSQL_SSL")).lower() in TRUTHY
    if not ssl_enabled:
        return None, None

    pem_value = normalize_text(env.get("PEM_CERTIFICATE_DDBB"))
    if not pem_value:
        return {}, None

    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(pem_value.replace("\\n", "\n"))
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            raise
        return {"ca": temp_path}, temp_path

    return {"ca": pem_value}, None


def connect_mysql(env: dict[str, Any], database: str) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": database,
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def fetch_columns(connection: pymysql.connections.Connection, database: str, table: str) -> list[str]:
    sql = """
        SELECT COLUMN_NAME
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
        ORDER BY ORDINAL_POSITION
    """
    with connection.cursor() as cursor:
        cursor.execute(sql, (database, table))
        return [str(row["COLUMN_NAME"]) for row in cursor.fetchall()]


def find_column(columns: list[str], candidates: list[str], required: bool = True) -> str | None:
    by_lower = {column.lower(): column for column in columns}
    for candidate in candidates:
        if candidate.lower() in by_lower:
            return by_lower[candidate.lower()]
    if required:
        raise ValueError(f"No se encontro ninguna columna de {candidates}. Columnas: {', '.join(columns)}")
    return None


def read_excel_counters(excel_path: Path, database: str) -> list[ExcelCounter]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")

    sheet_name = BALSA_SHEETS[database]
    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"El Excel no tiene la hoja {sheet_name!r}. Hojas: {', '.join(workbook.sheetnames)}")

    worksheet = workbook[sheet_name]
    rows = worksheet.iter_rows(values_only=True)
    try:
        headers = next(rows)
    except StopIteration:
        return []

    header_indexes = {normalize_header(value): index for index, value in enumerate(headers)}
    code_index = header_indexes.get("codigo")
    if code_index is None:
        code_index = header_indexes.get("codigonodo")
    if code_index is None:
        raise ValueError(f"La hoja {sheet_name!r} no tiene columna Codigo.")
    pulgadas_index = header_indexes.get("pulgadas")
    riega_index = header_indexes.get("riega")
    general_index = header_indexes.get("general")

    counters: list[ExcelCounter] = []
    seen: set[str] = set()
    for row_number, row in enumerate(rows, start=2):
        code = normalize_text(row[code_index] if code_index < len(row) else "")
        if not code:
            continue
        if code in seen:
            continue
        seen.add(code)
        counters.append(
            ExcelCounter(
                node_id=code,
                pulgadas=row[pulgadas_index] if pulgadas_index is not None and pulgadas_index < len(row) else "",
                riega=normalize_text(row[riega_index] if riega_index is not None and riega_index < len(row) else ""),
                general=normalize_text(row[general_index] if general_index is not None and general_index < len(row) else ""),
                row_number=row_number,
            )
        )
    return counters


def fetch_node_rows_from_table(
    connection: pymysql.connections.Connection,
    database: str,
    table: str,
    code_candidates: list[str],
    excel_codes: set[str] | None = None,
) -> tuple[list[dict[str, Any]], str | None]:
    columns = fetch_columns(connection, database, table)
    if not columns:
        return [], None
    node_col = find_column(columns, code_candidates, required=False)
    geom_col = find_column(columns, [NETWORK_POINTS_GEOMETRY_COLUMN], required=False)
    if not node_col or not geom_col:
        return [], None
    if excel_codes is not None and not excel_codes:
        return [], f"{table}.{node_col}"

    params: list[str] = []
    excel_filter = ""
    if excel_codes is not None:
        params = sorted(excel_codes)
        placeholders = ", ".join(["%s"] * len(params))
        excel_filter = f"AND TRIM(CAST(n.{q_ident(node_col)} AS CHAR)) IN ({placeholders})"

    sql = f"""
        SELECT TRIM(CAST(n.{q_ident(node_col)} AS CHAR)) AS {q_ident(COMBINED_NODE_CODE_COLUMN)},
               ST_X(n.{q_ident(geom_col)}) AS __lon,
               ST_Y(n.{q_ident(geom_col)}) AS __lat
        FROM {q_table(database, table)} n
        WHERE n.{q_ident(geom_col)} IS NOT NULL
          AND n.{q_ident(node_col)} IS NOT NULL
          AND TRIM(CAST(n.{q_ident(node_col)} AS CHAR)) <> ''
          {excel_filter}
    """
    with connection.cursor() as cursor:
        cursor.execute(sql, params)
        rows = list(cursor.fetchall())
    return rows, f"{table}.{node_col}"


def fetch_nodes(
    connection: pymysql.connections.Connection,
    database: str,
    excel_codes: set[str] | None = None,
) -> tuple[list[dict[str, Any]], str]:
    sources = [
        (NETWORK_POINTS_TABLE, [NETWORK_POINTS_CODE_COLUMN]),
        (LEGACY_NODES_TABLE, LEGACY_NODES_CODE_COLUMNS),
    ]
    rows_by_code: dict[str, dict[str, Any]] = {}
    used_sources: list[str] = []

    for table, code_candidates in sources:
        rows, source = fetch_node_rows_from_table(connection, database, table, code_candidates, excel_codes)
        if source:
            used_sources.append(source)
        for row in rows:
            code = normalize_text(row.get(COMBINED_NODE_CODE_COLUMN))
            if code and code not in rows_by_code:
                rows_by_code[code] = row

    if not used_sources:
        raise ValueError(
            f"No se pudieron leer codigos desde {database}.{NETWORK_POINTS_TABLE} "
            f"ni desde {database}.{LEGACY_NODES_TABLE}."
        )
    return list(rows_by_code.values()), COMBINED_NODE_CODE_COLUMN


def fetch_excel_nodes_with_network_fallback(
    connection: pymysql.connections.Connection,
    database: str,
    excel_codes: set[str],
) -> tuple[list[dict[str, Any]], str]:
    rows_by_code: dict[str, dict[str, Any]] = {}
    legacy_rows, legacy_source = fetch_node_rows_from_table(
        connection,
        database,
        LEGACY_NODES_TABLE,
        LEGACY_NODES_CODE_COLUMNS,
        excel_codes,
    )
    for row in legacy_rows:
        code = normalize_text(row.get(COMBINED_NODE_CODE_COLUMN))
        if code and code not in rows_by_code:
            rows_by_code[code] = row

    missing_codes = excel_codes - set(rows_by_code)
    fallback_source = None
    if missing_codes:
        fallback_rows, fallback_source = fetch_node_rows_from_table(
            connection,
            database,
            NETWORK_POINTS_TABLE,
            [NETWORK_POINTS_CODE_COLUMN],
            missing_codes,
        )
        for row in fallback_rows:
            code = normalize_text(row.get(COMBINED_NODE_CODE_COLUMN))
            if code and code not in rows_by_code:
                rows_by_code[code] = row

    if not legacy_source and not fallback_source:
        raise ValueError(
            f"No se pudieron leer codigos desde {database}.{LEGACY_NODES_TABLE} "
            f"ni desde {database}.{NETWORK_POINTS_TABLE}."
        )
    return list(rows_by_code.values()), COMBINED_NODE_CODE_COLUMN


def fetch_node_codes_from_table(
    connection: pymysql.connections.Connection,
    database: str,
    table: str,
    code_candidates: list[str],
) -> tuple[list[str], str | None]:
    columns = fetch_columns(connection, database, table)
    if not columns:
        return [], None
    node_col = find_column(columns, code_candidates, required=False)
    if not node_col:
        return [], None
    sql = f"""
        SELECT DISTINCT {q_ident(node_col)} AS node_code
        FROM {q_table(database, table)}
        WHERE {q_ident(node_col)} IS NOT NULL
          AND TRIM(CAST({q_ident(node_col)} AS CHAR)) <> ''
    """
    with connection.cursor() as cursor:
        cursor.execute(sql)
        codes = sorted({normalize_text(row["node_code"]) for row in cursor.fetchall() if normalize_text(row["node_code"])})
    return codes, f"{table}.{node_col}"


def fetch_node_codes(connection: pymysql.connections.Connection, database: str) -> tuple[list[str], str]:
    sources = [
        (NETWORK_POINTS_TABLE, [NETWORK_POINTS_CODE_COLUMN]),
        (LEGACY_NODES_TABLE, LEGACY_NODES_CODE_COLUMNS),
    ]
    codes: set[str] = set()
    used_sources: list[str] = []
    for table, code_candidates in sources:
        source_codes, source = fetch_node_codes_from_table(connection, database, table, code_candidates)
        if source:
            used_sources.append(source)
        codes.update(source_codes)

    if not used_sources:
        raise ValueError(
            f"No se pudieron leer codigos desde {database}.{NETWORK_POINTS_TABLE} "
            f"ni desde {database}.{LEGACY_NODES_TABLE}."
        )
    return sorted(codes), " + ".join(used_sources)


def fetch_existing_counters(connection: pymysql.connections.Connection, database: str) -> list[dict[str, Any]]:
    counter_columns = fetch_columns(connection, database, "ge_contadores")
    node_columns = fetch_columns(connection, database, LEGACY_NODES_TABLE)
    if not counter_columns or not node_columns:
        return []

    counter_node_col = find_column(counter_columns, ["idNodo", "idNodoCont", "idNodoContador", "codigo"], required=False)
    node_col = find_column(node_columns, LEGACY_NODES_CODE_COLUMNS, required=False)
    geom_col = find_column(node_columns, [NETWORK_POINTS_GEOMETRY_COLUMN], required=False)
    if not counter_node_col or not node_col or not geom_col:
        return []

    sql = f"""
        SELECT TRIM(CAST(n.{q_ident(node_col)} AS CHAR)) AS __node_id,
               ST_X(n.{q_ident(geom_col)}) AS __lon,
               ST_Y(n.{q_ident(geom_col)}) AS __lat
        FROM {q_table(database, "ge_contadores")} c
        JOIN {q_table(database, LEGACY_NODES_TABLE)} n
          ON TRIM(CAST(c.{q_ident(counter_node_col)} AS CHAR)) = TRIM(CAST(n.{q_ident(node_col)} AS CHAR))
        WHERE n.{q_ident(geom_col)} IS NOT NULL
          AND n.{q_ident(node_col)} IS NOT NULL
          AND TRIM(CAST(n.{q_ident(node_col)} AS CHAR)) <> ''
    """
    with connection.cursor() as cursor:
        cursor.execute(sql)
        return list(cursor.fetchall())


def fetch_parcelas_geojson(connection: pymysql.connections.Connection, database: str) -> dict[str, Any]:
    columns = fetch_columns(connection, database, "ge_parcelas")
    if not columns:
        raise ValueError(f"No existe la tabla {database}.ge_parcelas o no tiene columnas.")
    geom_col = find_column(columns, ["geometrygood"], required=True)
    sql = f"""
        SELECT ST_AsGeoJSON(p.{q_ident(geom_col)}) AS __geometry_json
        FROM {q_table(database, "ge_parcelas")} p
        WHERE p.{q_ident(geom_col)} IS NOT NULL
    """
    features: list[dict[str, Any]] = []
    with connection.cursor() as cursor:
        cursor.execute(sql)
        for row in cursor.fetchall():
            geometry_text = row.pop("__geometry_json", None)
            if not geometry_text:
                continue
            try:
                geometry = json.loads(geometry_text)
            except json.JSONDecodeError:
                continue
            features.append({"type": "Feature", "properties": {}, "geometry": geometry})
    return {"type": "FeatureCollection", "features": features}


def parse_wkt_point_sequence(text: str) -> list[list[float]]:
    points: list[list[float]] = []
    for part in text.split(","):
        values = part.strip().split()
        if len(values) < 2:
            continue
        try:
            lon = float(values[0])
            lat = float(values[1])
        except ValueError:
            continue
        points.append([lon, lat])
    return points


def strip_wkt_srid(text: str) -> str:
    value = text.strip()
    if value.upper().startswith("SRID=") and ";" in value:
        return value.split(";", 1)[1].strip()
    return value


def wkt_parenthesized_body(text: str) -> str | None:
    start = text.find("(")
    end = text.rfind(")")
    if start < 0 or end <= start:
        return None
    return text[start + 1 : end].strip()


def split_wkt_groups(text: str) -> list[str]:
    groups: list[str] = []
    depth = 0
    start: int | None = None
    for index, char in enumerate(text):
        if char == "(":
            if depth == 0:
                start = index + 1
            depth += 1
        elif char == ")":
            depth -= 1
            if depth == 0 and start is not None:
                groups.append(text[start:index].strip())
                start = None
    return groups


def parse_line_wkt_geometry(wkt: str) -> dict[str, Any] | None:
    text = strip_wkt_srid(wkt)
    upper_text = text.upper()
    body = wkt_parenthesized_body(text)
    if body is None:
        return None

    if upper_text.startswith("LINESTRING"):
        coordinates = parse_wkt_point_sequence(body)
        if len(coordinates) >= 2:
            return {"type": "LineString", "coordinates": coordinates}
        return None

    if upper_text.startswith("MULTILINESTRING"):
        lines = [parse_wkt_point_sequence(group) for group in split_wkt_groups(body)]
        valid_lines = [line for line in lines if len(line) >= 2]
        if valid_lines:
            return {"type": "MultiLineString", "coordinates": valid_lines}
    return None


def fetch_conducciones_geojson(connection: pymysql.connections.Connection, database: str) -> dict[str, Any]:
    columns = fetch_columns(connection, database, CONDUCTIONS_TABLE)
    if not columns:
        return {"type": "FeatureCollection", "features": []}
    geom_col = find_column(columns, [NETWORK_POINTS_GEOMETRY_COLUMN], required=False)
    if not geom_col:
        return {"type": "FeatureCollection", "features": []}
    id_col = find_column(columns, ["idConduccion"], required=False)
    id_select = f", c.{q_ident(id_col)} AS __feature_id" if id_col else ""
    sql = f"""
        SELECT ST_AsText(c.{q_ident(geom_col)}) AS __geometry_wkt
               {id_select}
        FROM {q_table(database, CONDUCTIONS_TABLE)} c
        WHERE c.{q_ident(geom_col)} IS NOT NULL
    """
    features: list[dict[str, Any]] = []
    with connection.cursor() as cursor:
        cursor.execute(sql)
        for row in cursor.fetchall():
            geometry_wkt = row.pop("__geometry_wkt", None)
            if not geometry_wkt:
                continue
            geometry = parse_line_wkt_geometry(str(geometry_wkt))
            if geometry is None:
                continue
            properties = {"idConduccion": row["__feature_id"]} if id_col and row.get("__feature_id") is not None else {}
            features.append({"type": "Feature", "properties": properties, "geometry": geometry})
    return {"type": "FeatureCollection", "features": features}


def collect_bounds_from_geometry(geometry: dict[str, Any], bounds: list[float]) -> None:
    coords = geometry.get("coordinates")
    if coords is None:
        return

    def walk(value: Any) -> None:
        if not isinstance(value, list):
            return
        if len(value) >= 2 and all(isinstance(item, (int, float)) for item in value[:2]):
            lon, lat = float(value[0]), float(value[1])
            bounds[0] = min(bounds[0], lat)
            bounds[1] = min(bounds[1], lon)
            bounds[2] = max(bounds[2], lat)
            bounds[3] = max(bounds[3], lon)
            return
        for item in value:
            walk(item)

    walk(coords)


def add_point_to_bounds(lat: Any, lon: Any, bounds: list[float]) -> None:
    if lat is None or lon is None:
        return
    lat_f = float(lat)
    lon_f = float(lon)
    bounds[0] = min(bounds[0], lat_f)
    bounds[1] = min(bounds[1], lon_f)
    bounds[2] = max(bounds[2], lat_f)
    bounds[3] = max(bounds[3], lon_f)


def valid_bounds(bounds: list[float]) -> bool:
    return bounds[0] <= bounds[2] and bounds[1] <= bounds[3]


def center_from_bounds(bounds: list[float]) -> list[float]:
    return [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2]


def padded_bounds(bounds: list[float], padding_ratio: float = 0.08) -> list[float]:
    lat_span = bounds[2] - bounds[0]
    lon_span = bounds[3] - bounds[1]
    lat_pad = max(lat_span * padding_ratio, 0.0008)
    lon_pad = max(lon_span * padding_ratio, 0.0008)
    return [bounds[0] - lat_pad, bounds[1] - lon_pad, bounds[2] + lat_pad, bounds[3] + lon_pad]


def point_bounds_for_map(data: MapData) -> list[float]:
    bounds = [90.0, 180.0, -90.0, -180.0]
    for feature in data.conducciones_geojson.get("features", []):
        collect_bounds_from_geometry(feature.get("geometry") or {}, bounds)
    for node in data.nodes:
        add_point_to_bounds(node.get("__lat"), node.get("__lon"), bounds)
    for node in data.existing_nodes:
        add_point_to_bounds(node.get("__lat"), node.get("__lon"), bounds)
    for row in data.existing_counters:
        add_point_to_bounds(row.get("__lat"), row.get("__lon"), bounds)
    for row in data.future_counters:
        add_point_to_bounds(row.get("__lat"), row.get("__lon"), bounds)
    return bounds


def build_future_counter_rows(
    excel_counters: list[ExcelCounter],
    nodes: list[dict[str, Any]],
    node_col: str,
) -> tuple[list[dict[str, Any]], list[str]]:
    nodes_by_id = {normalize_text(row.get(node_col)): row for row in nodes}
    future: list[dict[str, Any]] = []
    missing: list[str] = []
    for counter in excel_counters:
        node = nodes_by_id.get(counter.node_id)
        if not node:
            missing.append(counter.node_id)
            continue
        future.append(
            {
                "__node_id": counter.node_id,
                "__lat": node.get("__lat"),
                "__lon": node.get("__lon"),
                "Codigo": counter.node_id,
                "Pulgadas": counter.pulgadas,
                "Riega": counter.riega,
                "GENERAL": counter.general,
                "Fila Excel": counter.row_number,
            }
        )
    return future, missing


def counter_icon() -> folium.features.CustomIcon:
    icon_path = default_counter_icon_path()
    if not icon_path.is_file():
        raise FileNotFoundError(f"No existe el icono de contador: {icon_path}")
    return folium.features.CustomIcon(
        icon_image=str(icon_path),
        icon_size=(28, 28),
        icon_anchor=(14, 14 + COUNTER_ICON_OFFSET_PX),
        popup_anchor=(0, -14 - COUNTER_ICON_OFFSET_PX),
    )


def create_map(data: MapData) -> Path:
    bounds = point_bounds_for_map(data)
    if not valid_bounds(bounds):
        raise ValueError("No se encontraron geometria/coordenadas para generar el mapa.")

    center = center_from_bounds(bounds)
    fmap = folium.Map(location=center, zoom_start=16, tiles=None, control_scale=True, max_zoom=22)

    folium.WmsTileLayer(
        url="https://www.ign.es/wms-inspire/pnoa-ma?",
        name="Ortofoto PNOA",
        layers="OI.OrthoimageCoverage",
        styles="",
        fmt="image/png",
        transparent=False,
        version="1.3.0",
        attr="PNOA - Instituto Geografico Nacional",
        overlay=False,
        control=True,
        show=True,
    ).add_to(fmap)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery",
        name="Ortofoto Esri",
        overlay=False,
        control=True,
        max_zoom=22,
    ).add_to(fmap)
    folium.TileLayer("OpenStreetMap", name="OpenStreetMap", overlay=False, control=True).add_to(fmap)

    if data.parcelas_geojson["features"]:
        folium.GeoJson(
            data.parcelas_geojson,
            name=f"Parcelas ({len(data.parcelas_geojson['features'])})",
            style_function=lambda _feature: {
                "color": "#f97316",
                "weight": 1,
                "fillColor": "#f97316",
                "fillOpacity": 0.08,
            },
            highlight_function=lambda _feature: {"weight": 3, "fillOpacity": 0.18},
        ).add_to(fmap)

    if data.conducciones_geojson["features"]:
        folium.GeoJson(
            data.conducciones_geojson,
            name=f"Conducciones ({len(data.conducciones_geojson['features'])})",
            style_function=lambda _feature: {
                "color": "#000000",
                "weight": 2,
                "opacity": 0.95,
            },
            highlight_function=lambda _feature: {"weight": 4, "opacity": 1.0},
        ).add_to(fmap)

    if data.nodes:
        nodes_label = "Nodos Excel" if data.include_only_excel else "Nodos Excel combinados"
        nodes_group = folium.FeatureGroup(name=f"{nodes_label} ({len(data.nodes)})", show=True)
        for node in data.nodes:
            lat = node.get("__lat")
            lon = node.get("__lon")
            if lat is None or lon is None:
                continue
            folium.CircleMarker(
                location=[lat, lon],
                radius=3,
                color="#000000",
                weight=1,
                fill=True,
                fill_color="#000000",
                fill_opacity=1.0,
            ).add_to(nodes_group)
        nodes_group.add_to(fmap)

    if data.existing_nodes:
        existing_nodes_label = "Nodos instalados" if data.include_only_installed else "Nodos existentes ocupados"
        existing_nodes_group = folium.FeatureGroup(
            name=f"{existing_nodes_label} ({len(data.existing_nodes)})",
            show=True,
        )
        for node in data.existing_nodes:
            lat = node.get("__lat")
            lon = node.get("__lon")
            if lat is None or lon is None:
                continue
            folium.CircleMarker(
                location=[lat, lon],
                radius=3,
                color="#000000",
                weight=1,
                fill=True,
                fill_color="#000000",
                fill_opacity=1.0,
            ).add_to(existing_nodes_group)
        existing_nodes_group.add_to(fmap)

    if data.existing_counters:
        existing_counters_label = "Contadores instalados" if data.include_only_installed else "Contadores existentes"
        existing_group = folium.FeatureGroup(
            name=f"{existing_counters_label} ({len(data.existing_counters)})",
            show=True,
        )
        for row in data.existing_counters:
            lat = row.get("__lat")
            lon = row.get("__lon")
            if lat is None or lon is None:
                continue
            folium.Marker(
                location=[lat, lon],
                icon=counter_icon(),
            ).add_to(existing_group)
        existing_group.add_to(fmap)

    if data.future_counters:
        future_label = "Contadores Excel" if data.include_only_excel else "Contadores futuros Excel"
        future_group = folium.FeatureGroup(
            name=f"{future_label} ({len(data.future_counters)})",
            show=True,
        )
        for row in data.future_counters:
            lat = row.get("__lat")
            lon = row.get("__lon")
            if lat is None or lon is None:
                continue
            folium.Marker(
                location=[lat, lon],
                icon=counter_icon(),
            ).add_to(future_group)
        future_group.add_to(fmap)

    folium.LayerControl(collapsed=False).add_to(fmap)
    fitted_bounds = padded_bounds(bounds)
    fmap.fit_bounds([[fitted_bounds[0], fitted_bounds[1]], [fitted_bounds[2], fitted_bounds[3]]], padding=(12, 12))

    data.output_path.parent.mkdir(parents=True, exist_ok=True)
    fmap.save(str(data.output_path))
    return data.output_path


def iter_geometry_rings(geometry: dict[str, Any]) -> list[list[tuple[float, float]]]:
    geom_type = geometry.get("type")
    coords = geometry.get("coordinates") or []
    rings: list[list[tuple[float, float]]] = []

    def ring_from_coords(values: Any) -> list[tuple[float, float]]:
        ring: list[tuple[float, float]] = []
        if not isinstance(values, list):
            return ring
        for point in values:
            if isinstance(point, list) and len(point) >= 2:
                ring.append((float(point[1]), float(point[0])))
        return ring

    if geom_type == "Polygon":
        for ring_coords in coords:
            ring = ring_from_coords(ring_coords)
            if ring:
                rings.append(ring)
    elif geom_type == "MultiPolygon":
        for polygon in coords:
            for ring_coords in polygon:
                ring = ring_from_coords(ring_coords)
                if ring:
                    rings.append(ring)
    return rings


def iter_geometry_lines(geometry: dict[str, Any]) -> list[list[tuple[float, float]]]:
    geom_type = geometry.get("type")
    coords = geometry.get("coordinates") or []
    lines: list[list[tuple[float, float]]] = []

    def line_from_coords(values: Any) -> list[tuple[float, float]]:
        line: list[tuple[float, float]] = []
        if not isinstance(values, list):
            return line
        for point in values:
            if isinstance(point, list) and len(point) >= 2:
                line.append((float(point[1]), float(point[0])))
        return line

    if geom_type == "LineString":
        line = line_from_coords(coords)
        if line:
            lines.append(line)
    elif geom_type == "MultiLineString":
        for line_coords in coords:
            line = line_from_coords(line_coords)
            if line:
                lines.append(line)
    return lines


def geometry_type_for_qgs(shape_type: str) -> str:
    if shape_type == "point":
        return "Point"
    if shape_type == "line":
        return "Line"
    return "Polygon"


def polygon_parts_for_shapefile(geometry: dict[str, Any]) -> list[list[tuple[float, float]]]:
    parts: list[list[tuple[float, float]]] = []
    for ring in iter_geometry_rings(geometry):
        part = [(lon, lat) for lat, lon in ring]
        if len(part) < 3:
            continue
        if part[0] != part[-1]:
            part.append(part[0])
        if len(part) >= 4:
            parts.append(part)
    return parts


def line_parts_for_shapefile(geometry: dict[str, Any]) -> list[list[tuple[float, float]]]:
    parts: list[list[tuple[float, float]]] = []
    for line in iter_geometry_lines(geometry):
        part = [(lon, lat) for lat, lon in line]
        if len(part) >= 2:
            parts.append(part)
    return parts


def write_prj_and_cpg(base_path: Path) -> None:
    base_path.with_suffix(".prj").write_text(WGS84_PRJ, encoding="utf-8")
    base_path.with_suffix(".cpg").write_text("UTF-8", encoding="utf-8")


def write_point_shapefile(layer_path: Path, rows: list[dict[str, Any]], code_key: str, origin: str) -> int:
    import shapefile

    writer = shapefile.Writer(str(layer_path), shapeType=shapefile.POINT)
    writer.autoBalance = 1
    writer.field("codigo", "C", size=40)
    writer.field("tipo", "C", size=20)
    writer.field("origen", "C", size=20)

    count = 0
    for row in rows:
        lat = row.get("__lat")
        lon = row.get("__lon")
        if lat is None or lon is None:
            continue
        writer.point(float(lon), float(lat))
        writer.record(normalize_text(row.get(code_key))[:40], "punto", origin)
        count += 1
    writer.close()
    write_prj_and_cpg(layer_path)
    return count


def shapefile_base_path(layer_path: Path) -> Path:
    if layer_path.suffix.lower() in {".shp", ".shx", ".dbf", ".prj", ".cpg"}:
        return layer_path.with_suffix("")
    return layer_path


def write_counter_status_shapefile(
    layer_path: Path,
    rows: list[dict[str, Any]],
    code_key: str,
    status: str,
    origin: str,
) -> int:
    import shapefile

    base_path = shapefile_base_path(layer_path)
    base_path.parent.mkdir(parents=True, exist_ok=True)
    writer = shapefile.Writer(str(base_path), shapeType=shapefile.POINT)
    writer.autoBalance = 1
    writer.field("codigo", "C", size=40)
    writer.field("estado", "C", size=40)
    writer.field("origen", "C", size=20)
    writer.field("pulgadas", "C", size=20)
    writer.field("riega", "C", size=80)
    writer.field("general", "C", size=80)
    writer.field("fila_exc", "C", size=10)

    count = 0
    for row in rows:
        lat = row.get("__lat")
        lon = row.get("__lon")
        if lat is None or lon is None:
            continue
        writer.point(float(lon), float(lat))
        writer.record(
            normalize_text(row.get(code_key))[:40],
            status[:40],
            origin[:20],
            normalize_text(row.get("Pulgadas"))[:20],
            normalize_text(row.get("Riega"))[:80],
            normalize_text(row.get("GENERAL"))[:80],
            normalize_text(row.get("Fila Excel"))[:10],
        )
        count += 1
    writer.close()
    write_prj_and_cpg(base_path)
    return count


def write_polygon_shapefile(layer_path: Path, geojson: dict[str, Any]) -> int:
    import shapefile

    writer = shapefile.Writer(str(layer_path), shapeType=shapefile.POLYGON)
    writer.autoBalance = 1
    writer.field("tipo", "C", size=20)
    writer.field("origen", "C", size=20)

    count = 0
    for feature in geojson.get("features", []):
        parts = polygon_parts_for_shapefile(feature.get("geometry") or {})
        if not parts:
            continue
        writer.poly(parts)
        writer.record("parcela", "ge_parcelas")
        count += 1
    writer.close()
    write_prj_and_cpg(layer_path)
    return count


def write_line_shapefile(layer_path: Path, geojson: dict[str, Any]) -> int:
    import shapefile

    writer = shapefile.Writer(str(layer_path), shapeType=shapefile.POLYLINE)
    writer.autoBalance = 1
    writer.field("tipo", "C", size=20)
    writer.field("origen", "C", size=20)

    count = 0
    for feature in geojson.get("features", []):
        parts = line_parts_for_shapefile(feature.get("geometry") or {})
        if not parts:
            continue
        writer.line(parts)
        writer.record("conduccion", CONDUCTIONS_TABLE)
        count += 1
    writer.close()
    write_prj_and_cpg(layer_path)
    return count


def qml_style_text(shape_type: str, color: str, outline: str | None = None) -> str:
    if shape_type == "point":
        return f"""<!DOCTYPE qgis PUBLIC 'http://mrcc.com/qgis.dtd' 'SYSTEM'>
<qgis version="3.34">
  <renderer-v2 type="singleSymbol">
    <symbols>
      <symbol name="0" type="marker">
        <layer class="SimpleMarker" enabled="1">
          <prop k="name" v="circle"/>
          <prop k="color" v="{color}"/>
          <prop k="outline_color" v="0,0,0,255"/>
          <prop k="size" v="2.8"/>
        </layer>
      </symbol>
    </symbols>
  </renderer-v2>
</qgis>
"""
    if shape_type == "line":
        return f"""<!DOCTYPE qgis PUBLIC 'http://mrcc.com/qgis.dtd' 'SYSTEM'>
<qgis version="3.34">
  <renderer-v2 type="singleSymbol">
    <symbols>
      <symbol name="0" type="line">
        <layer class="SimpleLine" enabled="1">
          <prop k="line_color" v="{color}"/>
          <prop k="line_width" v="0.35"/>
        </layer>
      </symbol>
    </symbols>
  </renderer-v2>
</qgis>
"""
    return f"""<!DOCTYPE qgis PUBLIC 'http://mrcc.com/qgis.dtd' 'SYSTEM'>
<qgis version="3.34">
  <renderer-v2 type="singleSymbol">
    <symbols>
      <symbol name="0" type="fill">
        <layer class="SimpleFill" enabled="1">
          <prop k="color" v="{color}"/>
          <prop k="outline_color" v="{outline or color}"/>
          <prop k="outline_width" v="0.26"/>
        </layer>
      </symbol>
    </symbols>
  </renderer-v2>
</qgis>
"""


def write_qgis_project(package_dir: Path, database: str, layers: list[dict[str, str]]) -> Path:
    layer_entries = [
        """
    <maplayer type="raster" name="OpenStreetMap" provider="wms">
      <datasource>type=xyz&amp;url=https://tile.openstreetmap.org/%7Bz%7D/%7Bx%7D/%7By%7D.png&amp;zmax=19&amp;zmin=0</datasource>
    </maplayer>"""
    ]
    for layer in layers:
        layer_entries.append(
            f"""
    <maplayer type="vector" geometry="{geometry_type_for_qgs(layer['shape_type'])}" name="{xml_escape(layer['title'])}" provider="ogr">
      <datasource>./{xml_escape(layer['name'])}.shp</datasource>
      <layername>{xml_escape(layer['name'])}</layername>
    </maplayer>"""
        )
    project_path = package_dir / f"proyecto_{database}.qgs"
    project_path.write_text(
        f"""<!DOCTYPE qgis PUBLIC 'http://mrcc.com/qgis.dtd' 'SYSTEM'>
<qgis version="3.34" projectname="Mapa contadores {xml_escape(database)}">
  <title>Mapa contadores {xml_escape(database)}</title>
  <projectlayers>
{''.join(layer_entries)}
  </projectlayers>
</qgis>
""",
        encoding="utf-8",
    )
    return project_path


def create_shapefile_package(data: MapData) -> Path:
    output_path = data.shapefile_path
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        output_path.unlink()

    with tempfile.TemporaryDirectory(prefix="mapa_contadores_shp_") as tmp_name:
        package_dir = Path(tmp_name)
        def conducciones_layer() -> dict[str, Any]:
            return {
                "name": "conducciones",
                "title": "Conducciones",
                "shape_type": "line",
                "color": "0,0,0,255",
                "count": str(write_line_shapefile(package_dir / "conducciones", data.conducciones_geojson)),
            }

        def parcelas_layer() -> dict[str, Any]:
            return {
                "name": "parcelas",
                "title": "Parcelas",
                "shape_type": "polygon",
                "color": "249,115,22,35",
                "outline": "249,115,22,180",
                "count": str(write_polygon_shapefile(package_dir / "parcelas", data.parcelas_geojson)),
            }

        def excel_node_layer() -> dict[str, Any]:
            return {
                "name": "nodos_excel",
                "title": "Nodos Excel" if data.include_only_excel else "Nodos Excel combinados",
                "shape_type": "point",
                "color": "0,0,0,255",
                "count": str(
                    write_point_shapefile(
                        package_dir / "nodos_excel",
                        data.nodes,
                        COMBINED_NODE_CODE_COLUMN,
                        "excel",
                    )
                ),
            }

        def excel_counter_layer() -> dict[str, Any]:
            return {
                "name": "contadores_excel",
                "title": "Contadores Excel" if data.include_only_excel else "Contadores futuros Excel",
                "shape_type": "point",
                "color": "160,160,160,255",
                "count": str(
                    write_point_shapefile(
                        package_dir / "contadores_excel",
                        data.future_counters,
                        "__node_id",
                        "excel",
                    )
                ),
            }

        def existing_node_layer() -> dict[str, Any]:
            return {
                "name": "nodos_existentes",
                "title": "Nodos instalados" if data.include_only_installed else "Nodos existentes ocupados",
                "shape_type": "point",
                "color": "0,0,0,255",
                "count": str(
                    write_point_shapefile(
                        package_dir / "nodos_existentes",
                        data.existing_nodes,
                        COMBINED_NODE_CODE_COLUMN,
                        "bbdd",
                    )
                ),
            }

        def existing_counter_layer() -> dict[str, Any]:
            return {
                "name": "contadores_existentes",
                "title": "Contadores instalados" if data.include_only_installed else "Contadores existentes",
                "shape_type": "point",
                "color": "110,110,110,255",
                "count": str(
                    write_point_shapefile(
                        package_dir / "contadores_existentes",
                        data.existing_counters,
                        "__node_id",
                        "bbdd",
                    )
                ),
            }

        if data.include_only_excel:
            layers = [conducciones_layer(), excel_node_layer(), excel_counter_layer(), parcelas_layer()]
        elif data.include_only_installed:
            layers = [conducciones_layer(), existing_node_layer(), existing_counter_layer(), parcelas_layer()]
        else:
            layers = [
                conducciones_layer(),
                excel_node_layer(),
                existing_node_layer(),
                excel_counter_layer(),
                existing_counter_layer(),
                parcelas_layer(),
            ]

        for layer in layers:
            (package_dir / f"{layer['name']}.qml").write_text(
                qml_style_text(layer["shape_type"], layer["color"], layer.get("outline")),
                encoding="utf-8",
            )

        legend_lines = [
            f"Mapa contadores {data.database}",
            "",
            "Fondo: OpenStreetMap en el proyecto QGIS incluido.",
            "CRS capas shapefile: EPSG:4326 / WGS84.",
            "",
            "Capas:",
        ]
        legend_lines.extend(f"- {layer['title']}: {layer['count']} elementos" for layer in layers)
        legend_lines.extend(
            [
                "",
                "Nota: el formato ESRI Shapefile no puede incrustar teselas OpenStreetMap ni una leyenda visual.",
                "Para abrirlo con fondo OSM, usa el archivo proyecto_*.qgs incluido en QGIS.",
            ]
        )
        (package_dir / "leyenda.txt").write_text("\n".join(legend_lines) + "\n", encoding="utf-8")
        write_qgis_project(package_dir, data.database, layers)

        icon_path = default_counter_icon_path()
        if icon_path.is_file():
            shutil.copy2(icon_path, package_dir / icon_path.name)

        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
            for path in sorted(package_dir.iterdir()):
                if path.is_file():
                    zip_file.write(path, path.name)
    return output_path


def _offset_coords(lat: float, lon: float, bounds: list[float], factor: float = 0.0006) -> tuple[float, float]:
    import hashlib
    import math

    h = hashlib.md5(f"{lat},{lon}".encode()).hexdigest()
    angle = int(h[:8], 16) / 0xFFFFFFFF * 2 * math.pi
    lat_span = bounds[2] - bounds[0]
    lon_span = bounds[3] - bounds[1]
    d_lat = factor * lat_span * 0.008 * (0.5 + 0.5 * math.sin(angle))
    d_lon = factor * lon_span * 0.008 * (0.5 + 0.5 * math.cos(angle))
    return lat + d_lat, lon + d_lon


def _offset_coords_down(lat: float, lon: float, bounds: list[float], factor: float = 0.0006) -> tuple[float, float]:
    import hashlib
    import math

    h = hashlib.md5(f"{lat},{lon}".encode()).hexdigest()
    angle = int(h[:8], 16) / 0xFFFFFFFF * 2 * math.pi
    lat_span = bounds[2] - bounds[0]
    lon_span = bounds[3] - bounds[1]
    d_lat = (
        factor * lat_span * 0.008 * (0.5 + 0.5 * math.sin(angle))
        - MATPLOTLIB_NODE_OFFSET_DOWN_DEG
    )
    d_lon = factor * lon_span * 0.008 * (0.5 + 0.5 * math.cos(angle))
    return lat + d_lat, lon + d_lon


def plot_node_points(
    axis: Any,
    rows: list[dict[str, Any]],
    label: str,
    size: int = MATPLOTLIB_NODE_MARKER_SIZE,
    bounds: list[float] | None = None,
    offset: bool = False,
) -> bool:
    points = [
        (float(row["__lon"]), float(row["__lat"]))
        if not offset else
        (lambda la, lo: (lo, la))(*_offset_coords_down(float(row["__lat"]), float(row["__lon"]), bounds))
        for row in rows
        if row.get("__lat") is not None and row.get("__lon") is not None
    ]
    if not points:
        return False
    xs, ys = zip(*points)
    axis.scatter(xs, ys, s=size, c="#000000", marker="o", linewidths=0, label=label, zorder=4)
    return True


def plot_counter_icons(axis: Any, rows: list[dict[str, Any]], icon_image: Any, zoom: float, bounds: list[float] | None = None, offset: bool = False) -> bool:
    from matplotlib.offsetbox import AnnotationBbox, OffsetImage

    plotted = False
    for row in rows:
        lat = row.get("__lat")
        lon = row.get("__lon")
        if lat is None or lon is None:
            continue
        lat_f, lon_f = float(lat), float(lon)
        if offset and bounds:
            lat_f, lon_f = _offset_coords(lat_f, lon_f, bounds)
        image_box = OffsetImage(icon_image, zoom=zoom)
        annotation = AnnotationBbox(
            image_box,
            (lon_f, lat_f),
            xybox=(0, COUNTER_ICON_OFFSET_PX),
            xycoords="data",
            boxcoords="offset points",
            frameon=False,
            pad=0,
            zorder=5,
        )
        axis.add_artist(annotation)
        plotted = True
    return plotted


def create_matplotlib_image(data: MapData, image_path: Path, width: int = 4000, height: int = 3000) -> Path:
    if width <= 0 or height <= 0:
        raise ValueError("El ancho y alto de la imagen deben ser mayores que 0.")

    matplotlib_cache_dir = Path(tempfile.gettempdir()) / "mapa_contadores_matplotlib_cache"
    font_cache_dir = Path(tempfile.gettempdir()) / "mapa_contadores_font_cache"
    matplotlib_cache_dir.mkdir(parents=True, exist_ok=True)
    font_cache_dir.mkdir(parents=True, exist_ok=True)
    os.environ.setdefault("MPLCONFIGDIR", str(matplotlib_cache_dir))
    os.environ.setdefault("XDG_CACHE_HOME", str(font_cache_dir))

    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.image as mpimg
    import matplotlib.pyplot as plt
    from matplotlib.legend_handler import HandlerBase
    from matplotlib.lines import Line2D
    from matplotlib.offsetbox import AnnotationBbox, OffsetImage
    from matplotlib.patches import Polygon

    import contextily as cx

    class CounterIconLegendHandler(HandlerBase):
        def __init__(self, image: Any, zoom: float = 0.20) -> None:
            super().__init__()
            self.image = image
            self.zoom = zoom

        def create_artists(
            self,
            legend: Any,
            orig_handle: Any,
            xdescent: float,
            ydescent: float,
            width: float,
            height: float,
            fontsize: float,
            trans: Any,
        ) -> list[Any]:
            image_box = OffsetImage(self.image, zoom=self.zoom)
            annotation = AnnotationBbox(
                image_box,
                (xdescent + width / 2, ydescent),
                xycoords=trans,
                frameon=False,
                pad=0,
            )
            return [annotation]

    bounds = padded_bounds(point_bounds_for_map(data), 0.08)
    if not valid_bounds(bounds):
        raise ValueError("No se encontraron geometria/coordenadas para generar la imagen.")

    dpi = 600
    fig_width = width / dpi
    fig_height = height / dpi
    figure, axis = plt.subplots(figsize=(fig_width, fig_height), dpi=dpi)
    figure.patch.set_facecolor("white")
    axis.set_facecolor("#f8fafc")

    has_parcelas = False
    for feature in data.parcelas_geojson.get("features", []):
        for ring in iter_geometry_rings(feature.get("geometry") or {}):
            if len(ring) < 3:
                continue
            polygon = Polygon(
                [(lon, lat) for lat, lon in ring],
                closed=True,
                facecolor="#f97316",
                edgecolor="#c2410c",
                linewidth=0.45,
                alpha=0.12,
                zorder=1,
            )
            axis.add_patch(polygon)
            has_parcelas = True

    has_conducciones = False
    for feature in data.conducciones_geojson.get("features", []):
        for line in iter_geometry_lines(feature.get("geometry") or {}):
            if len(line) < 2:
                continue
            ys, xs = zip(*line)
            axis.plot(xs, ys, color="#000000", linewidth=0.35, alpha=0.95, zorder=2.5)
            has_conducciones = True

    has_excel_nodes = plot_node_points(axis, data.nodes, "Nodos Excel combinados", bounds=bounds, offset=True)
    has_existing_nodes = plot_node_points(axis, data.existing_nodes, "Nodos existentes ocupados", bounds=bounds, offset=True)

    icon_path = default_counter_icon_path()
    if not icon_path.is_file():
        raise FileNotFoundError(f"No existe el icono de contador: {icon_path}")
    icon_image = mpimg.imread(icon_path)
    has_existing_counters = plot_counter_icons(axis, data.existing_counters, icon_image, 0.20, bounds=bounds, offset=True)
    has_future_counters = plot_counter_icons(axis, data.future_counters, icon_image, 0.20, bounds=bounds, offset=True)

    axis.set_xlim(bounds[1], bounds[3])
    axis.set_ylim(bounds[0], bounds[2])
    axis.set_aspect("equal", adjustable="box")
    axis.axis("off")

    try:
        cx.add_basemap(axis, source=cx.providers.OpenStreetMap.Mapnik, crs="EPSG:4326", zorder=0, alpha=0.7)
    except Exception:
        pass

    legend_items: list[Any] = []
    legend_handlers: dict[Any, Any] = {}
    if has_conducciones:
        legend_items.append(Line2D([0], [0], color="#000000", linewidth=1.0, label="Conducciones"))
    if has_excel_nodes or has_existing_nodes:
        legend_items.append(
            Line2D([0], [0], marker="o", color="none", markerfacecolor="#000000", markersize=2.5, label="Nodos")
        )
    if has_existing_counters or has_future_counters:
        counter_legend_item = Line2D([], [], linestyle="none", label="Hidrantes")
        legend_items.append(counter_legend_item)
        legend_handlers[counter_legend_item] = CounterIconLegendHandler(icon_image)
    if legend_items:
        axis.legend(
            handles=legend_items,
            handler_map=legend_handlers,
            loc="upper right",
            frameon=True,
            framealpha=0.94,
            facecolor="white",
            edgecolor="#cbd5e1",
            fontsize=6,
            handleheight=1.8,
            labelspacing=0.45,
        )

    image_path.parent.mkdir(parents=True, exist_ok=True)
    figure.tight_layout(pad=0.4)
    figure.savefig(image_path, dpi=dpi)
    plt.close(figure)
    return image_path


def create_static_image(data: MapData, width: int = 4000, height: int = 3000) -> Path:
    image_path = data.image_path
    image_path.parent.mkdir(parents=True, exist_ok=True)
    return create_matplotlib_image(data, image_path, width, height)


def generate_map(
    database_value: str,
    excel_path: Path,
    output_path: Path | None = None,
    env_path: Path | None = None,
    image_path: Path | None = None,
    generate_html: bool = True,
    generate_image: bool = True,
    shapefile_path: Path | None = None,
    generate_shapefile: bool = False,
    image_width: int = 4000,
    image_height: int = 3000,
    include_only_installed: bool = False,
    include_only_excel: bool = False,
) -> MapData:
    if include_only_installed and include_only_excel:
        raise ValueError("Selecciona solo uno de estos modos: solo instalados o solo Excel.")

    database = resolve_database(database_value)
    env_file = resolve_env_file(str(env_path) if env_path else None)
    env = load_env(env_file)
    output = output_path or default_output_path(database, include_only_installed, include_only_excel)
    image_output = image_path or default_image_path(database, include_only_installed, include_only_excel)
    shapefile_output = shapefile_path or default_shapefile_path(database, include_only_installed, include_only_excel)
    default_output_dir(include_only_installed, include_only_excel).mkdir(parents=True, exist_ok=True)

    if include_only_installed:
        excel_counters: list[ExcelCounter] = []
        excel_codes: set[str] | None = None
        nodes: list[dict[str, Any]] = []
        node_col = COMBINED_NODE_CODE_COLUMN
    else:
        excel_counters = read_excel_counters(excel_path, database)
        excel_codes = {counter.node_id for counter in excel_counters}
    temp_pem: str | None = None
    connection: pymysql.connections.Connection | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        if not include_only_installed:
            nodes, node_col = fetch_nodes(connection, database, excel_codes)
        existing_counters = [] if include_only_excel else fetch_existing_counters(connection, database)
        conducciones_geojson = fetch_conducciones_geojson(connection, database)
        parcelas_geojson = fetch_parcelas_geojson(connection, database)
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            try:
                os.unlink(temp_pem)
            except OSError:
                pass

    future_counters, missing = build_future_counter_rows(excel_counters, nodes, node_col)
    excel_node_codes = {normalize_text(row.get(node_col)) for row in nodes}
    future_counter_codes = {normalize_text(row.get("__node_id")) for row in future_counters}
    if future_counter_codes:
        existing_counters = [
            row
            for row in existing_counters
            if normalize_text(row.get("__node_id")) not in future_counter_codes
        ]
    existing_nodes_by_code: dict[str, dict[str, Any]] = {}
    for row in existing_counters:
        code = normalize_text(row.get("__node_id"))
        if not code or code in excel_node_codes or code in existing_nodes_by_code:
            continue
        existing_nodes_by_code[code] = {
            COMBINED_NODE_CODE_COLUMN: code,
            "__lat": row.get("__lat"),
            "__lon": row.get("__lon"),
        }
    existing_nodes = list(existing_nodes_by_code.values())
    data = MapData(
        database=database,
        excel_path=excel_path,
        output_path=output,
        image_path=image_output,
        shapefile_path=shapefile_output,
        include_only_installed=include_only_installed,
        include_only_excel=include_only_excel,
        nodes=nodes,
        existing_nodes=existing_nodes,
        existing_counters=existing_counters,
        future_counters=future_counters,
        missing_excel_codes=missing,
        conducciones_geojson=conducciones_geojson,
        parcelas_geojson=parcelas_geojson,
    )
    if generate_html:
        create_map(data)
    if generate_image:
        create_static_image(data, image_width, image_height)
    if generate_shapefile:
        create_shapefile_package(data)
    return data


def clean_output_dir(output_dir: Path) -> Path:
    target = output_dir.expanduser().resolve()
    allowed_parent = script_dir().resolve()
    allowed_names = {"hidrantes_completos", "hidrantes_instalados", "hidrantes_por_instalar"}
    if target.parent != allowed_parent or target.name not in allowed_names:
        allowed_text = ", ".join(str(allowed_parent / name) for name in sorted(allowed_names))
        raise ValueError(f"Por seguridad solo se pueden limpiar estas carpetas: {allowed_text}.")
    if target.exists():
        shutil.rmtree(target)
    target.mkdir(parents=True, exist_ok=True)
    return target


def clean_counter_shapefile_dir(output_dir: Path) -> Path:
    target = output_dir.expanduser().resolve()
    allowed_parent = script_dir().resolve()
    allowed_names = {COUNTER_STATUS_INSTALLED_NAME, COUNTER_STATUS_EXCEL_NAME}
    if target.parent != allowed_parent or target.name not in allowed_names:
        allowed_text = ", ".join(str(allowed_parent / name) for name in sorted(allowed_names))
        raise ValueError(f"Por seguridad solo se pueden limpiar estas carpetas: {allowed_text}.")
    if target.exists():
        shutil.rmtree(target)
    target.mkdir(parents=True, exist_ok=True)
    return target


def generate_all_maps(
    excel_path: Path,
    env_path: Path | None = None,
    output_dir: Path | None = None,
    include_only_installed: bool = False,
    include_only_excel: bool = False,
    generate_html: bool = True,
) -> list[MapData]:
    maps_dir = clean_output_dir(output_dir or default_output_dir(include_only_installed, include_only_excel))
    generated: list[MapData] = []
    for database in BALSA_SHEETS:
        html_path = maps_dir / f"mapa_contadores_{database}.html"
        png_path = maps_dir / f"mapa_contadores_{database}.png"
        shapefile_path = maps_dir / f"mapa_contadores_{database}_shapefiles.zip"
        generated.append(
            generate_map(
                database_value=database,
                excel_path=excel_path,
                output_path=html_path,
                env_path=env_path,
                image_path=png_path,
                generate_html=generate_html,
                generate_image=True,
                shapefile_path=shapefile_path,
                generate_shapefile=False,
                include_only_installed=include_only_installed,
                include_only_excel=include_only_excel,
            )
        )
    return generated


def run_map_generation_subprocess(
    database: str,
    excel_path: Path,
    env_path: Path | None,
    output_dir: Path,
    include_only_installed: bool,
    include_only_excel: bool = False,
    generate_html: bool = True,
) -> dict[str, Any]:
    if include_only_installed and include_only_excel:
        raise ValueError("No se puede generar solo instalados y solo Excel a la vez.")

    html_path = output_dir / f"mapa_contadores_{database}.html"
    png_path = output_dir / f"mapa_contadores_{database}.png"
    shapefile_path = output_dir / f"mapa_contadores_{database}_shapefiles.zip"
    command = [
        sys.executable,
        str(Path(__file__).resolve()),
        "--balsa",
        database,
        "--excel",
        str(excel_path),
        "--output",
        str(html_path),
        "--image-output",
        str(png_path),
        "--shapefile-output",
        str(shapefile_path),
    ]
    if not generate_html:
        command.append("--no-html")
    if env_path:
        command.extend(["--env", str(env_path)])
    if include_only_installed:
        command.append("--solo-instalados")
    if include_only_excel:
        command.append("--solo-excel")

    result = subprocess.run(command, capture_output=True, text=True)
    if result.returncode != 0:
        if include_only_excel:
            mode = "solo Excel"
        elif include_only_installed:
            mode = "solo instalados"
        else:
            mode = "completos"
        details = (result.stderr or result.stdout or "").strip()
        raise RuntimeError(f"Error generando {mode} para {database}.\n{details}")
    return {
        "database": database,
        "include_only_installed": include_only_installed,
        "include_only_excel": include_only_excel,
        "output_path": html_path,
        "image_path": png_path,
        "shapefile_path": shapefile_path,
    }


def generate_all_map_sets(
    excel_path: Path,
    env_path: Path | None = None,
    progress_callback: Any | None = None,
    pause_seconds: float = 0.5,
) -> list[Any]:
    complete_dir = clean_output_dir(default_maps_output_dir())
    installed_dir = clean_output_dir(default_installed_output_dir())
    pending_dir = clean_output_dir(default_excel_output_dir())
    generated: list[Any] = []
    total_steps = len(BALSA_SHEETS) * 3
    step = 0

    for database in BALSA_SHEETS:
        step += 1
        if progress_callback:
            progress_callback(step, total_steps, database, "completos")
        generated.append(
            run_map_generation_subprocess(
                database,
                excel_path,
                env_path,
                complete_dir,
                include_only_installed=False,
                include_only_excel=False,
                generate_html=False,
            )
        )
        gc.collect()
        time.sleep(pause_seconds)

        step += 1
        if progress_callback:
            progress_callback(step, total_steps, database, "instalados")
        generated.append(
            run_map_generation_subprocess(
                database,
                excel_path,
                env_path,
                installed_dir,
                include_only_installed=True,
                include_only_excel=False,
                generate_html=False,
            )
        )
        gc.collect()
        time.sleep(pause_seconds)

        step += 1
        if progress_callback:
            progress_callback(step, total_steps, database, "por instalar")
        generated.append(
            run_map_generation_subprocess(
                database,
                excel_path,
                env_path,
                pending_dir,
                include_only_installed=False,
                include_only_excel=True,
                generate_html=False,
            )
        )
        gc.collect()
        time.sleep(pause_seconds)

    return generated


def generate_counter_status_shapefiles_for_database(
    database_value: str,
    excel_path: Path,
    env_path: Path | None = None,
    installed_dir: Path | None = None,
    not_installed_dir: Path | None = None,
) -> CounterStatusShapefileResult:
    database = resolve_database(database_value)
    env_file = resolve_env_file(str(env_path) if env_path else None)
    env = load_env(env_file)
    excel_counters = read_excel_counters(excel_path, database)
    excel_codes = {counter.node_id for counter in excel_counters}

    temp_pem: str | None = None
    connection: pymysql.connections.Connection | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        existing_counters = fetch_existing_counters(connection, database)
        nodes, node_col = fetch_excel_nodes_with_network_fallback(connection, database, excel_codes)
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            try:
                os.unlink(temp_pem)
            except OSError:
                pass

    excel_counter_rows, missing_excel_codes = build_future_counter_rows(excel_counters, nodes, node_col)
    installed_codes = {
        normalize_text(row.get("__node_id"))
        for row in existing_counters
        if normalize_text(row.get("__node_id"))
    }
    not_installed_rows = [
        row
        for row in excel_counter_rows
        if normalize_text(row.get("__node_id")) not in installed_codes
    ]
    excel_installed_count = sum(1 for counter in excel_counters if counter.node_id in installed_codes)

    if installed_dir:
        installed_output = (
            installed_dir
            / counter_status_balsa_dir_name(database)
            / default_counter_status_shapefile_path(database, installed=True).name
        )
    else:
        installed_output = default_counter_status_shapefile_path(database, installed=True)
    if not_installed_dir:
        not_installed_output = (
            not_installed_dir
            / counter_status_balsa_dir_name(database)
            / default_counter_status_shapefile_path(database, installed=False).name
        )
    else:
        not_installed_output = default_counter_status_shapefile_path(database, installed=False)
    installed_count = write_counter_status_shapefile(
        installed_output,
        existing_counters,
        "__node_id",
        COUNTER_STATUS_INSTALLED_NAME,
        "bbdd",
    )
    not_installed_count = write_counter_status_shapefile(
        not_installed_output,
        not_installed_rows,
        "__node_id",
        COUNTER_STATUS_EXCEL_NAME,
        "excel",
    )
    return CounterStatusShapefileResult(
        database=database,
        installed_path=installed_output,
        not_installed_path=not_installed_output,
        installed_count=installed_count,
        not_installed_count=not_installed_count,
        excel_installed_count=excel_installed_count,
        missing_excel_codes=missing_excel_codes,
    )


def generate_all_counter_status_shapefiles(
    excel_path: Path,
    env_path: Path | None = None,
    progress_callback: Any | None = None,
) -> list[CounterStatusShapefileResult]:
    installed_dir = clean_counter_shapefile_dir(default_installed_counter_shapefile_dir())
    not_installed_dir = clean_counter_shapefile_dir(default_not_installed_counter_shapefile_dir())
    generated: list[CounterStatusShapefileResult] = []
    total_steps = len(BALSA_SHEETS)

    for step, database in enumerate(BALSA_SHEETS, start=1):
        if progress_callback:
            progress_callback(step, total_steps, database, "shapefiles")
        generated.append(
            generate_counter_status_shapefiles_for_database(
                database,
                excel_path,
                env_path,
                installed_dir,
                not_installed_dir,
            )
        )
    return generated


def compare_excel_and_db_node_codes(
    database_value: str,
    excel_path: Path,
    env_path: Path | None = None,
) -> NodeCodeComparison:
    database = resolve_database(database_value)
    env_file = resolve_env_file(str(env_path) if env_path else None)
    env = load_env(env_file)
    excel_codes = sorted({counter.node_id for counter in read_excel_counters(excel_path, database)})

    temp_pem: str | None = None
    connection: pymysql.connections.Connection | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        db_codes, node_col = fetch_node_codes(connection, database)
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            try:
                os.unlink(temp_pem)
            except OSError:
                pass

    excel_set = set(excel_codes)
    db_set = set(db_codes)
    return NodeCodeComparison(
        database=database,
        excel_path=excel_path,
        node_column=node_col,
        excel_codes=excel_codes,
        db_codes=db_codes,
        common_codes=sorted(excel_set & db_set),
        only_excel_codes=sorted(excel_set - db_set),
        only_db_codes=sorted(db_set - excel_set),
    )


def format_code_list(title: str, codes: list[str]) -> str:
    if not codes:
        return f"{title} (0)\n  Ninguno\n"
    return f"{title} ({len(codes)})\n  " + "\n  ".join(codes) + "\n"


def format_node_code_comparison(result: NodeCodeComparison) -> str:
    source_label = f"{NETWORK_POINTS_TABLE} + {LEGACY_NODES_TABLE}"
    lines = [
        f"Comparacion de codigos Excel vs {source_label}",
        f"BBDD: {result.database}",
        f"Excel: {result.excel_path}",
        f"Columnas usadas: {result.node_column}",
        "",
        f"Codigos en Excel: {len(result.excel_codes)}",
        f"Codigos en {source_label}: {len(result.db_codes)}",
        f"Coinciden: {len(result.common_codes)}",
        f"Solo en Excel: {len(result.only_excel_codes)}",
        f"Solo en {source_label}: {len(result.only_db_codes)}",
        "",
        format_code_list(f"EXISTEN EN EXCEL Y EN {source_label}", result.common_codes),
        format_code_list(f"ESTAN EN EXCEL Y NO ESTAN EN {source_label}", result.only_excel_codes),
        format_code_list(f"ESTAN EN {source_label} Y NO ESTAN EN EXCEL", result.only_db_codes),
    ]
    return "\n".join(lines)


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Genera un mapa HTML con ge_puntos_red, ge_nodos, ge_parcelas "
            "y contadores futuros del Excel o instalados en BBDD."
        )
    )
    parser.add_argument(
        "--balsa",
        "--database",
        dest="database",
        default="hidrasmart_is_b1",
        help="Balsa/base de datos: 1, 2, 3, 4, 5 o hidrasmart_is_bN.",
    )
    parser.add_argument("--excel", type=Path, default=default_excel_path(), help="Excel de contadores futuros.")
    parser.add_argument("--env", type=Path, default=None, help="Ruta al .env de conexion.")
    parser.add_argument("--output", type=Path, default=None, help="HTML de salida.")
    parser.add_argument("--image-output", type=Path, default=None, help="PNG Matplotlib de alta resolucion.")
    parser.add_argument("--shapefile-output", type=Path, default=None, help="ZIP de shapefiles de salida.")
    parser.add_argument("--image-width", type=int, default=4000, help="Ancho del PNG Matplotlib en pixeles.")
    parser.add_argument("--image-height", type=int, default=3000, help="Alto del PNG Matplotlib en pixeles.")
    parser.add_argument("--no-html", action="store_true", help="No generar HTML.")
    parser.add_argument("--no-image", action="store_true", help="No generar PNG Matplotlib.")
    parser.add_argument("--shapefile", action="store_true", help="Generar ZIP de shapefiles.")
    parser.add_argument(
        "--shapefiles-contadores",
        action="store_true",
        help=(
            "Generar dos carpetas con un shapefile por balsa: "
            f"{COUNTER_STATUS_INSTALLED_NAME} desde BBDD y {COUNTER_STATUS_EXCEL_NAME} desde Excel."
        ),
    )
    parser.add_argument(
        "--solo-instalados",
        action="store_true",
        help="Ignorar el Excel y generar el mapa solo con contadores ya instalados en la BBDD.",
    )
    parser.add_argument(
        "--solo-excel",
        action="store_true",
        help="Generar el mapa solo con los contadores indicados en el Excel.",
    )
    parser.add_argument("--gui", action="store_true", help="Abrir selector grafico.")
    return parser.parse_args(argv)


class MapaContadoresFrame:
    def __new__(cls, master: Any) -> Any:
        import tkinter as tk

        try:
            master.columnconfigure(0, weight=1)
            master.rowconfigure(0, weight=1)
        except Exception:
            pass
        frame = tk.Frame(master, bg="#0b1626")
        build_embedded_mapa_contadores(frame)
        frame.grid(row=0, column=0, sticky="nsew")
        return frame


def build_embedded_mapa_contadores(parent: Any) -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    parent.columnconfigure(0, weight=1)
    parent.rowconfigure(3, weight=1)

    balsa_var = tk.StringVar(value="hidrasmart_is_b1")
    excel_var = tk.StringVar(value=str(default_excel_path()))
    try:
        default_env = os.environ.get("HIDRASMART_ENV_PATH") or os.environ.get("HIDRASMART_GLOBAL_ENV") or str(resolve_env_file())
    except Exception:
        default_env = os.environ.get("HIDRASMART_ENV_PATH") or os.environ.get("HIDRASMART_GLOBAL_ENV") or ""
    env_var = tk.StringVar(value=default_env)
    output_var = tk.StringVar(value=str(default_output_path("hidrasmart_is_b1")))
    image_output_var = tk.StringVar(value=str(default_image_path("hidrasmart_is_b1")))
    shapefile_output_var = tk.StringVar(value=str(default_shapefile_path("hidrasmart_is_b1")))
    include_only_installed_var = tk.BooleanVar(value=False)
    include_only_excel_var = tk.BooleanVar(value=False)
    status_var = tk.StringVar(value="Selecciona balsa, Excel y genera.")

    title = tk.Label(
        parent,
        text="Mapa contadores",
        bg="#0b1626",
        fg="#f2f7ff",
        font=("Arial", 22, "bold"),
        anchor="w",
    )
    title.grid(row=0, column=0, sticky="ew", padx=18, pady=(16, 8))

    form = tk.Frame(parent, bg="#111e2f", padx=14, pady=12)
    form.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 12))
    form.columnconfigure(1, weight=1)

    def refresh_output(*_args: Any) -> None:
        try:
            database = resolve_database(balsa_var.get())
        except ValueError:
            return
        include_only_installed = include_only_installed_var.get()
        include_only_excel = include_only_excel_var.get()
        output_var.set(str(default_output_path(database, include_only_installed, include_only_excel)))
        image_output_var.set(str(default_image_path(database, include_only_installed, include_only_excel)))
        shapefile_output_var.set(str(default_shapefile_path(database, include_only_installed, include_only_excel)))

    def browse_excel() -> None:
        path = filedialog.askopenfilename(
            title="Selecciona Excel de contadores",
            initialdir=str(script_dir()),
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
        )
        if path:
            excel_var.set(path)

    def browse_env() -> None:
        path = filedialog.askopenfilename(
            title="Selecciona .env",
            initialdir=str(project_root()),
            filetypes=[("ENV", ".env*"), ("Todos", "*.*")],
        )
        if path:
            env_var.set(path)

    def browse_output(target_var: Any, title_text: str, extension: str, filetypes: list[tuple[str, str]]) -> None:
        path = filedialog.asksaveasfilename(
            title=title_text,
            initialdir=str(script_dir()),
            initialfile=Path(target_var.get()).name,
            defaultextension=extension,
            filetypes=filetypes,
        )
        if path:
            target_var.set(path)

    def entry_row(row: int, label: str, variable: Any, command: Any | None = None) -> None:
        tk.Label(form, text=label, bg="#111e2f", fg="#a8b7ca").grid(
            row=row, column=0, sticky="w", padx=(0, 8), pady=4
        )
        tk.Entry(
            form,
            textvariable=variable,
            bg="#0b1626",
            fg="#f2f7ff",
            insertbackground="#f2f7ff",
            relief=tk.FLAT,
        ).grid(row=row, column=1, sticky="ew", pady=4)
        if command is not None:
            ttk.Button(form, text="Buscar", command=command).grid(row=row, column=2, padx=(8, 0), pady=4)

    tk.Label(form, text="Balsa", bg="#111e2f", fg="#a8b7ca").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
    balsa_combo = ttk.Combobox(form, textvariable=balsa_var, values=list(BALSA_SHEETS), state="readonly")
    balsa_combo.grid(row=0, column=1, sticky="ew", pady=4)
    balsa_combo.bind("<<ComboboxSelected>>", refresh_output)
    entry_row(1, "Excel", excel_var, browse_excel)
    entry_row(2, ".env", env_var, browse_env)
    entry_row(
        3,
        "HTML",
        output_var,
        lambda: browse_output(output_var, "Guardar mapa HTML", ".html", [("HTML", "*.html"), ("Todos", "*.*")]),
    )
    entry_row(
        4,
        "PNG",
        image_output_var,
        lambda: browse_output(image_output_var, "Guardar imagen PNG", ".png", [("PNG", "*.png"), ("Todos", "*.*")]),
    )
    entry_row(
        5,
        "ZIP SHP",
        shapefile_output_var,
        lambda: browse_output(shapefile_output_var, "Guardar ZIP shapefiles", ".zip", [("ZIP", "*.zip"), ("Todos", "*.*")]),
    )

    def select_only_installed() -> None:
        if include_only_installed_var.get():
            include_only_excel_var.set(False)
        refresh_output()

    def select_only_excel() -> None:
        if include_only_excel_var.get():
            include_only_installed_var.set(False)
        refresh_output()

    checks = tk.Frame(form, bg="#111e2f")
    checks.grid(row=6, column=1, sticky="w", pady=(6, 0))
    tk.Checkbutton(
        checks,
        text="incluir solo instalados",
        variable=include_only_installed_var,
        command=select_only_installed,
        bg="#111e2f",
        fg="#f2f7ff",
        selectcolor="#0b1626",
        activebackground="#111e2f",
        activeforeground="#f2f7ff",
    ).pack(side=tk.LEFT, padx=(0, 12))
    tk.Checkbutton(
        checks,
        text="incluir solo Excel",
        variable=include_only_excel_var,
        command=select_only_excel,
        bg="#111e2f",
        fg="#f2f7ff",
        selectcolor="#0b1626",
        activebackground="#111e2f",
        activeforeground="#f2f7ff",
    ).pack(side=tk.LEFT)

    actions = tk.Frame(parent, bg="#0b1626")
    actions.grid(row=2, column=0, sticky="ew", padx=18, pady=(0, 10))

    output = tk.Text(
        parent,
        height=12,
        wrap="word",
        bg="#111e2f",
        fg="#f2f7ff",
        insertbackground="#f2f7ff",
        relief=tk.FLAT,
    )
    output.grid(row=3, column=0, sticky="nsew", padx=18, pady=(0, 12))

    buttons: list[Any] = []

    def set_buttons_state(state: str) -> None:
        for button in buttons:
            button.configure(state=state)

    def write_output(text: str) -> None:
        output.configure(state="normal")
        output.delete("1.0", tk.END)
        output.insert("1.0", text)
        output.configure(state="disabled")

    def run_worker(label: str, target: Any) -> None:
        def worker() -> None:
            try:
                parent.after(0, lambda: set_buttons_state("disabled"))
                parent.after(0, lambda: status_var.set(label))
                text = target()
                parent.after(0, lambda: write_output(text))
                parent.after(0, lambda: status_var.set("Finalizado."))
            except Exception as exc:
                error_message = str(exc)
                parent.after(0, lambda: status_var.set("Error."))
                parent.after(0, lambda: messagebox.showerror("Error", error_message))
            finally:
                parent.after(0, lambda: set_buttons_state("normal"))

        threading.Thread(target=worker, daemon=True).start()

    def env_path_or_none() -> Path | None:
        return Path(env_var.get()) if env_var.get().strip() else None

    def compare_codes_text() -> str:
        result = compare_excel_and_db_node_codes(balsa_var.get(), Path(excel_var.get()), env_path_or_none())
        return format_node_code_comparison(result)

    def generate_map_text() -> str:
        data = generate_map(
            database_value=balsa_var.get(),
            excel_path=Path(excel_var.get()),
            output_path=Path(output_var.get()),
            env_path=env_path_or_none(),
            image_path=Path(image_output_var.get()),
            generate_html=not include_only_excel_var.get(),
            generate_image=True,
            shapefile_path=Path(shapefile_output_var.get()),
            generate_shapefile=False,
            include_only_installed=include_only_installed_var.get(),
            include_only_excel=include_only_excel_var.get(),
        )
        lines = [
            f"BBDD: {data.database}",
            f"HTML: {data.output_path if not data.include_only_excel else 'no generado'}",
            f"PNG: {data.image_path}",
            f"Conducciones: {len(data.conducciones_geojson['features'])}",
        ]
        if data.include_only_installed:
            lines.extend([f"Nodos instalados: {len(data.existing_nodes)}", f"Contadores instalados: {len(data.existing_counters)}"])
        elif data.include_only_excel:
            lines.extend([f"Nodos Excel: {len(data.nodes)}", f"Contadores Excel ubicados: {len(data.future_counters)}", f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}"])
        else:
            lines.extend(
                [
                    f"Nodos combinados coincidentes con Excel: {len(data.nodes)}",
                    f"Nodos existentes ocupados: {len(data.existing_nodes)}",
                    f"Contadores existentes: {len(data.existing_counters)}",
                    f"Contadores futuros ubicados: {len(data.future_counters)}",
                    f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}",
                ]
            )
        return "\n".join(lines)

    def generate_all_text() -> str:
        def progress(step: int, total_steps: int, database: str, mode: str) -> None:
            parent.after(0, lambda: status_var.set(f"Generando PNG {mode}: {database} ({step}/{total_steps})."))

        generated = generate_all_map_sets(Path(excel_var.get()), env_path_or_none(), progress_callback=progress)
        return "\n".join(
            [
                f"Completos: {default_maps_output_dir()}",
                f"Instalados: {default_installed_output_dir()}",
                f"Por instalar: {default_excel_output_dir()}",
                f"PNG generados: {len(generated)}",
            ]
        )

    def generate_counter_shapefiles_text() -> str:
        def progress(step: int, total_steps: int, database: str, _mode: str) -> None:
            parent.after(0, lambda: status_var.set(f"Generando SHP contadores: {database} ({step}/{total_steps})."))

        generated = generate_all_counter_status_shapefiles(
            Path(excel_var.get()),
            env_path_or_none(),
            progress_callback=progress,
        )
        lines = [
            f"Carpeta {COUNTER_STATUS_INSTALLED_NAME}: {default_installed_counter_shapefile_dir()}",
            f"Carpeta {COUNTER_STATUS_EXCEL_NAME}: {default_not_installed_counter_shapefile_dir()}",
            f"Shapefiles por balsa generados: {len(generated) * 2}",
            "",
        ]
        lines.extend(
            (
                f"{result.database}: {COUNTER_STATUS_INSTALLED_NAME} {result.installed_count}, "
                f"{COUNTER_STATUS_EXCEL_NAME} {result.not_installed_count}, "
                f"Excel ya instalados {result.excel_installed_count}, "
                f"sin ubicacion {len(result.missing_excel_codes)}"
            )
            for result in generated
        )
        return "\n".join(lines)

    actions_map = [
        ("Comparar codigos", "Comparando codigos...", compare_codes_text),
        ("Generar mapa", "Generando mapa...", generate_map_text),
        ("Generar todos", "Generando imagenes...", generate_all_text),
        ("Generar SHP contadores", "Generando SHP contadores...", generate_counter_shapefiles_text),
    ]
    for text, label, callback in actions_map:
        button = ttk.Button(actions, text=text, command=lambda l=label, c=callback: run_worker(l, c))
        button.pack(side=tk.LEFT, padx=(0, 8))
        buttons.append(button)

    tk.Label(parent, textvariable=status_var, bg="#0b1626", fg="#a8b7ca", anchor="w").grid(
        row=4, column=0, sticky="ew", padx=18, pady=(0, 8)
    )
    write_output("Panel incrustado. Usa los botones para generar PNG, comparar codigos o crear SHP.")


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Mapa contadores")
    root.geometry("980x540")

    balsa_var = tk.StringVar(value="hidrasmart_is_b1")
    excel_var = tk.StringVar(value=str(default_excel_path()))
    env_var = tk.StringVar(value=str(resolve_env_file()))
    output_var = tk.StringVar(value=str(default_output_path("hidrasmart_is_b1")))
    image_output_var = tk.StringVar(value=str(default_image_path("hidrasmart_is_b1")))
    shapefile_output_var = tk.StringVar(value=str(default_shapefile_path("hidrasmart_is_b1")))
    include_only_installed_var = tk.BooleanVar(value=False)
    include_only_excel_var = tk.BooleanVar(value=False)
    status_var = tk.StringVar(value="Selecciona balsa, Excel y genera el mapa.")
    excel_widgets: list[Any] = []
    action_buttons: list[Any] = []

    def refresh_output(*_args: Any) -> None:
        try:
            database = resolve_database(balsa_var.get())
        except ValueError:
            return
        include_only_installed = include_only_installed_var.get()
        include_only_excel = include_only_excel_var.get()
        output_var.set(str(default_output_path(database, include_only_installed, include_only_excel)))
        image_output_var.set(str(default_image_path(database, include_only_installed, include_only_excel)))
        shapefile_output_var.set(str(default_shapefile_path(database, include_only_installed, include_only_excel)))

    def browse_excel() -> None:
        path = filedialog.askopenfilename(
            title="Selecciona Excel de contadores",
            initialdir=str(script_dir()),
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
        )
        if path:
            excel_var.set(path)

    def browse_env() -> None:
        path = filedialog.askopenfilename(
            title="Selecciona .env",
            initialdir=str(project_root()),
            filetypes=[("ENV", ".env*"), ("Todos", "*.*")],
        )
        if path:
            env_var.set(path)

    def browse_output() -> None:
        path = filedialog.asksaveasfilename(
            title="Guardar mapa HTML",
            initialdir=str(script_dir()),
            initialfile=Path(output_var.get()).name,
            defaultextension=".html",
            filetypes=[("HTML", "*.html"), ("Todos", "*.*")],
        )
        if path:
            output_var.set(path)

    def browse_image_output() -> None:
        path = filedialog.asksaveasfilename(
            title="Guardar imagen PNG",
            initialdir=str(script_dir()),
            initialfile=Path(image_output_var.get()).name,
            defaultextension=".png",
            filetypes=[("PNG", "*.png"), ("Todos", "*.*")],
        )
        if path:
            image_output_var.set(path)

    def browse_shapefile_output() -> None:
        path = filedialog.asksaveasfilename(
            title="Guardar ZIP shapefiles",
            initialdir=str(script_dir()),
            initialfile=Path(shapefile_output_var.get()).name,
            defaultextension=".zip",
            filetypes=[("ZIP", "*.zip"), ("Todos", "*.*")],
        )
        if path:
            shapefile_output_var.set(path)

    def refresh_excel_state(*_args: Any) -> None:
        refresh_output()
        state = "disabled" if include_only_installed_var.get() else "normal"
        for widget in excel_widgets:
            widget.configure(state=state)
        if include_only_installed_var.get():
            status_var.set("Modo solo instalados: el Excel no se leera para generar este mapa.")
        elif include_only_excel_var.get():
            status_var.set("Modo hidrantes por instalar: solo se generara PNG desde el Excel.")
        else:
            status_var.set("Selecciona balsa, Excel y genera el mapa.")

    def select_only_installed() -> None:
        if include_only_installed_var.get():
            include_only_excel_var.set(False)
        refresh_excel_state()

    def select_only_excel() -> None:
        if include_only_excel_var.get():
            include_only_installed_var.set(False)
        refresh_excel_state()

    def run_generate() -> None:
        def worker() -> None:
            try:
                if include_only_excel_var.get():
                    status_var.set("Conectando y generando PNG de hidrantes por instalar...")
                else:
                    status_var.set("Conectando y generando mapa e imagen...")
                data = generate_map(
                    database_value=balsa_var.get(),
                    excel_path=Path(excel_var.get()),
                    output_path=Path(output_var.get()),
                    env_path=Path(env_var.get()),
                    image_path=Path(image_output_var.get()),
                    generate_html=not include_only_excel_var.get(),
                    generate_image=True,
                    shapefile_path=Path(shapefile_output_var.get()),
                    generate_shapefile=False,
                    include_only_installed=include_only_installed_var.get(),
                    include_only_excel=include_only_excel_var.get(),
                )
                if data.include_only_excel:
                    status_var.set(f"PNG generado: {data.image_path}")
                else:
                    status_var.set(
                        f"Mapa generado: {data.output_path} | Imagen: {data.image_path} | SHP: {data.shapefile_path}"
                    )
                count_lines = [f"Conducciones: {len(data.conducciones_geojson['features'])}"]
                if data.include_only_installed:
                    count_lines.extend(
                        [
                            f"Nodos instalados: {len(data.existing_nodes)}",
                            f"Contadores instalados: {len(data.existing_counters)}",
                        ]
                    )
                elif data.include_only_excel:
                    count_lines.extend(
                        [
                            f"Nodos Excel: {len(data.nodes)}",
                            f"Contadores Excel ubicados: {len(data.future_counters)}",
                            f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}",
                        ]
                    )
                else:
                    count_lines.extend(
                        [
                            f"Nodos combinados coincidentes con Excel: {len(data.nodes)}",
                            f"Nodos existentes ocupados: {len(data.existing_nodes)}",
                            f"Contadores existentes: {len(data.existing_counters)}",
                            f"Contadores futuros ubicados: {len(data.future_counters)}",
                            f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}",
                        ]
                    )
                if data.include_only_excel:
                    message = (
                        "PNG generado correctamente.\n\n"
                        f"Imagen: {data.image_path}\n"
                        + "\n".join(count_lines)
                    )
                else:
                    message = (
                        "Mapa generado correctamente.\n\n"
                        f"Salida: {data.output_path}\n"
                        f"Imagen: {data.image_path}\n"
                        f"Shapefiles: {data.shapefile_path}\n"
                        + "\n".join(count_lines)
                    )
                messagebox.showinfo("Mapa generado", message)
            except Exception as exc:
                status_var.set("Error generando mapa.")
                messagebox.showerror("Error", str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def show_comparison_result(text: str) -> None:
        window = tk.Toplevel(root)
        window.title(f"Comparacion Excel vs {NETWORK_POINTS_TABLE} + {LEGACY_NODES_TABLE}")
        window.geometry("820x620")
        window.columnconfigure(0, weight=1)
        window.rowconfigure(0, weight=1)

        frame = ttk.Frame(window)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        text_widget = tk.Text(frame, wrap="none")
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=text_widget.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=text_widget.xview)
        text_widget.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        text_widget.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        text_widget.insert("1.0", text)
        text_widget.configure(state="disabled")

    def run_compare_codes() -> None:
        def worker() -> None:
            try:
                status_var.set(f"Comparando codigos Excel y {NETWORK_POINTS_TABLE} + {LEGACY_NODES_TABLE}...")
                result = compare_excel_and_db_node_codes(
                    balsa_var.get(),
                    Path(excel_var.get()),
                    Path(env_var.get()),
                )
                text = format_node_code_comparison(result)
                root.after(0, lambda: show_comparison_result(text))
                root.after(
                    0,
                    lambda: status_var.set(
                        "Comparacion finalizada: "
                        f"coinciden {len(result.common_codes)}, "
                        f"solo Excel {len(result.only_excel_codes)}, "
                        f"solo BBDD combinada {len(result.only_db_codes)}."
                    ),
                )
            except Exception as exc:
                error_message = str(exc)
                root.after(0, lambda: status_var.set("Error comparando codigos."))
                root.after(0, lambda: messagebox.showerror("Error", error_message))

        threading.Thread(target=worker, daemon=True).start()

    def run_generate_all_maps() -> None:
        excel_path = Path(excel_var.get())
        env_path = Path(env_var.get())

        def set_actions_state(state: str) -> None:
            for button in action_buttons:
                button.configure(state=state)

        def restore_actions_state() -> None:
            set_actions_state("normal")
            excel_state = "disabled" if include_only_installed_var.get() else "normal"
            for widget in excel_widgets:
                widget.configure(state=excel_state)

        def report_progress(step: int, total_steps: int, database: str, mode: str) -> None:
            root.after(
                0,
                lambda: status_var.set(
                    f"Generando PNG {mode}: {database} ({step}/{total_steps})."
                ),
            )

        def worker() -> None:
            try:
                root.after(0, lambda: set_actions_state("disabled"))
                root.after(
                    0,
                    lambda: status_var.set(
                        "Limpiando carpetas y generando PNG de completos, instalados y por instalar..."
                    ),
                )
                generated = generate_all_map_sets(
                    excel_path,
                    env_path,
                    progress_callback=report_progress,
                )
                complete_dir = default_maps_output_dir()
                installed_dir = default_installed_output_dir()
                pending_dir = default_excel_output_dir()
                root.after(
                    0,
                    lambda: status_var.set(
                        f"Generados {len(generated)} PNG en {complete_dir}, {installed_dir} y {pending_dir}."
                    ),
                )
                root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Mapas generados",
                        "Se han limpiado y rellenado las carpetas de salida solo con PNG.\n\n"
                        f"Completos: {complete_dir}\n"
                        f"Instalados: {installed_dir}\n"
                        f"Por instalar: {pending_dir}\n"
                        f"PNG generados: {len(generated)}",
                    ),
                )
            except Exception as exc:
                error_message = str(exc)
                root.after(0, lambda: status_var.set("Error generando todos los mapas."))
                root.after(0, lambda: messagebox.showerror("Error", error_message))
            finally:
                root.after(0, restore_actions_state)

        threading.Thread(target=worker, daemon=True).start()

    def run_generate_counter_shapefiles() -> None:
        excel_path = Path(excel_var.get())
        env_path = Path(env_var.get())

        def set_actions_state(state: str) -> None:
            for button in action_buttons:
                button.configure(state=state)

        def restore_actions_state() -> None:
            set_actions_state("normal")
            excel_state = "disabled" if include_only_installed_var.get() else "normal"
            for widget in excel_widgets:
                widget.configure(state=excel_state)

        def report_progress(step: int, total_steps: int, database: str, _mode: str) -> None:
            root.after(
                0,
                lambda: status_var.set(
                    f"Generando SHP contadores: {database} ({step}/{total_steps})."
                ),
            )

        def worker() -> None:
            try:
                root.after(0, lambda: set_actions_state("disabled"))
                root.after(
                    0,
                    lambda: status_var.set(
                        f"Limpiando carpetas y generando SHP {COUNTER_STATUS_INSTALLED_NAME} y {COUNTER_STATUS_EXCEL_NAME}..."
                    ),
                )
                generated = generate_all_counter_status_shapefiles(
                    excel_path,
                    env_path,
                    progress_callback=report_progress,
                )
                installed_total = sum(result.installed_count for result in generated)
                not_installed_total = sum(result.not_installed_count for result in generated)
                missing_total = sum(len(result.missing_excel_codes) for result in generated)
                installed_dir = default_installed_counter_shapefile_dir()
                not_installed_dir = default_not_installed_counter_shapefile_dir()
                root.after(
                    0,
                    lambda: status_var.set(
                        f"SHP generados en {installed_dir} y {not_installed_dir}."
                    ),
                )
                root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Shapefiles generados",
                        "Se han limpiado y rellenado las carpetas de salida.\n\n"
                        f"{COUNTER_STATUS_INSTALLED_NAME}: {installed_dir}\n"
                        f"{COUNTER_STATUS_EXCEL_NAME}: {not_installed_dir}\n"
                        f"SHP generados: {len(generated) * 2}\n"
                        f"{COUNTER_STATUS_INSTALLED_NAME}: {installed_total}\n"
                        f"{COUNTER_STATUS_EXCEL_NAME}: {not_installed_total}\n"
                        f"Codigos Excel sin ubicacion: {missing_total}",
                    ),
                )
            except Exception as exc:
                error_message = str(exc)
                root.after(0, lambda: status_var.set("Error generando SHP de contadores."))
                root.after(0, lambda: messagebox.showerror("Error", error_message))
            finally:
                root.after(0, restore_actions_state)

        threading.Thread(target=worker, daemon=True).start()

    root.columnconfigure(1, weight=1)
    ttk.Label(root, text="Balsa / BBDD").grid(row=0, column=0, padx=10, pady=8, sticky="w")
    combo = ttk.Combobox(root, textvariable=balsa_var, values=list(BALSA_SHEETS), state="readonly")
    combo.grid(row=0, column=1, padx=10, pady=8, sticky="ew")
    combo.bind("<<ComboboxSelected>>", refresh_output)

    ttk.Label(root, text="Excel contadores").grid(row=1, column=0, padx=10, pady=8, sticky="w")
    excel_entry = ttk.Entry(root, textvariable=excel_var)
    excel_entry.grid(row=1, column=1, padx=10, pady=8, sticky="ew")
    excel_button = ttk.Button(root, text="Buscar", command=browse_excel)
    excel_button.grid(row=1, column=2, padx=10, pady=8)
    excel_widgets.extend([excel_entry, excel_button])

    ttk.Checkbutton(
        root,
        text="incluir solo instalados",
        variable=include_only_installed_var,
        command=select_only_installed,
    ).grid(row=2, column=1, padx=10, pady=4, sticky="w")

    ttk.Checkbutton(
        root,
        text="incluir solo Excel",
        variable=include_only_excel_var,
        command=select_only_excel,
    ).grid(row=3, column=1, padx=10, pady=4, sticky="w")

    ttk.Label(root, text=".env").grid(row=4, column=0, padx=10, pady=8, sticky="w")
    ttk.Entry(root, textvariable=env_var).grid(row=4, column=1, padx=10, pady=8, sticky="ew")
    ttk.Button(root, text="Buscar", command=browse_env).grid(row=4, column=2, padx=10, pady=8)

    ttk.Label(root, text="HTML salida").grid(row=5, column=0, padx=10, pady=8, sticky="w")
    ttk.Entry(root, textvariable=output_var).grid(row=5, column=1, padx=10, pady=8, sticky="ew")
    ttk.Button(root, text="Guardar como", command=browse_output).grid(row=5, column=2, padx=10, pady=8)

    ttk.Label(root, text="PNG salida").grid(row=6, column=0, padx=10, pady=8, sticky="w")
    ttk.Entry(root, textvariable=image_output_var).grid(row=6, column=1, padx=10, pady=8, sticky="ew")
    ttk.Button(root, text="Guardar como", command=browse_image_output).grid(row=6, column=2, padx=10, pady=8)

    ttk.Label(root, text="ZIP shapefiles").grid(row=7, column=0, padx=10, pady=8, sticky="w")
    ttk.Entry(root, textvariable=shapefile_output_var).grid(row=7, column=1, padx=10, pady=8, sticky="ew")
    ttk.Button(root, text="Guardar como", command=browse_shapefile_output).grid(row=7, column=2, padx=10, pady=8)

    actions = ttk.Frame(root)
    actions.grid(row=8, column=1, padx=10, pady=12, sticky="e")
    compare_button = ttk.Button(actions, text="Comparar codigos", command=run_compare_codes)
    compare_button.pack(side=tk.LEFT, padx=(0, 8))
    excel_widgets.append(compare_button)
    shp_button = ttk.Button(actions, text="Generar SHP contadores", command=run_generate_counter_shapefiles)
    shp_button.pack(side=tk.LEFT, padx=(0, 8))
    all_maps_button = ttk.Button(actions, text="Generar todos", command=run_generate_all_maps)
    all_maps_button.pack(side=tk.LEFT, padx=(0, 8))
    generate_button = ttk.Button(actions, text="Generar mapa", command=run_generate)
    generate_button.pack(side=tk.LEFT)
    action_buttons.extend([compare_button, shp_button, all_maps_button, generate_button])
    ttk.Label(root, textvariable=status_var, wraplength=660).grid(
        row=9, column=0, columnspan=3, padx=10, pady=8, sticky="ew"
    )
    refresh_excel_state()
    root.mainloop()


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv if argv is not None else sys.argv[1:])
    if args.gui:
        launch_gui()
        return 0
    if args.shapefiles_contadores:
        generated = generate_all_counter_status_shapefiles(args.excel, args.env)
        print(f"Carpeta {COUNTER_STATUS_INSTALLED_NAME}: {default_installed_counter_shapefile_dir()}")
        print(f"Carpeta {COUNTER_STATUS_EXCEL_NAME}: {default_not_installed_counter_shapefile_dir()}")
        print(f"Shapefiles por balsa generados: {len(generated) * 2}")
        for result in generated:
            print(
                f"{result.database}: {COUNTER_STATUS_INSTALLED_NAME} {result.installed_count}, "
                f"{COUNTER_STATUS_EXCEL_NAME} {result.not_installed_count}, "
                f"Excel ya instalados {result.excel_installed_count}, "
                f"sin ubicacion {len(result.missing_excel_codes)}"
            )
        return 0

    data = generate_map(
        database_value=args.database,
        excel_path=args.excel,
        output_path=args.output,
        env_path=args.env,
        image_path=args.image_output,
        generate_html=not args.no_html and not args.solo_excel,
        generate_image=not args.no_image,
        shapefile_path=args.shapefile_output,
        generate_shapefile=args.shapefile,
        image_width=args.image_width,
        image_height=args.image_height,
        include_only_installed=args.solo_instalados,
        include_only_excel=args.solo_excel,
    )
    if args.no_html or data.include_only_excel:
        print(f"PNG generado: {data.image_path}")
    else:
        print(f"Mapa generado: {data.output_path}")
    if not args.no_image:
        print(f"Imagen generada: {data.image_path}")
    if args.shapefile:
        print(f"Shapefiles generados: {data.shapefile_path}")
    print(f"BBDD: {data.database}")
    print(f"Solo instalados: {'si' if data.include_only_installed else 'no'}")
    print(f"Solo Excel: {'si' if data.include_only_excel else 'no'}")
    print(f"Conducciones: {len(data.conducciones_geojson['features'])}")
    if data.include_only_installed:
        print(f"Nodos instalados: {len(data.existing_nodes)}")
        print(f"Contadores instalados: {len(data.existing_counters)}")
    elif data.include_only_excel:
        print(f"Nodos Excel: {len(data.nodes)}")
        print(f"Contadores Excel ubicados: {len(data.future_counters)}")
        print(f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}")
    else:
        print(f"Nodos combinados coincidentes con Excel: {len(data.nodes)}")
        print(f"Nodos existentes ocupados: {len(data.existing_nodes)}")
        print(f"Contadores existentes: {len(data.existing_counters)}")
        print(f"Contadores futuros ubicados: {len(data.future_counters)}")
        print(f"Codigos Excel sin ubicacion: {len(data.missing_excel_codes)}")
    if data.missing_excel_codes:
        print("Codigos sin ubicacion:", ", ".join(data.missing_excel_codes))
    return 0


if __name__ == "__main__":
    if len(sys.argv) == 1:
        launch_gui()
    else:
        raise SystemExit(main())
