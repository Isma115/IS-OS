#!/usr/bin/env python3
"""Importa declaraciones de cultivo desde usuariosParcelasUsos a HidraSmart.

Por defecto genera SQL revisable en disco. Con ``--execute`` aplica el mismo
plan en MySQL dentro de una transaccion por base de datos.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import queue
import re
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import unicodedata
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, Iterable

import pandas as pd
import pymysql
from dotenv import dotenv_values


CENTRAL_DB = "hidrasmart_is"
DECLARACIONES_TABLE = "aw_declaracionescultivos"
USOS_TABLE = "aw_declaracionescultivos_usos"
ARRENDAMIENTOS_TABLE = "aw_arrendamientos"
GE_PARCELAS_TABLE = "ge_parcelas"
GE_POLIGONOS_CULTIVO_TABLE = "ge_poligonoscultivo"
DEFAULT_ESTADO_PRESENTADO = "presentado"
DEFAULT_ESTADO_NO_PRESENTADO = "no presentado"
TRUTHY = {"1", "true", "yes", "on", "si", "s", "x"}
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
DEFAULT_REFCAT_PREFIX = "13019A"
DEFAULT_IGNORE_FILE_NAME = "poligonos_ignorar_declaraciones.txt"
MISSING_REFCATS_FILE_NAME = "refcats_faltantes_todas_bases.txt"
MISSING_POLIGONOS_SQL_FILE_NAME = "insert_poligonos_cultivo_faltantes.sql"
MISSING_CLIENTS_FILE_NAME = "clientes_faltantes_aw_clientes.txt"
ARRENDAMIENTOS_SQL_FILE_NAME = "insert_arrendamientos.sql"
DEFAULT_CLIENT_COLUMN = "nº usuario Arrendatario"
DEFAULT_EXCEL_COLUMN_MAPPING: dict[str, tuple[str, ...]] = {
    "sector": ("sector",),
    "poligono": ("poligono",),
    "parcela": ("parcela",),
    "subparcela": ("subparcela",),
    "refcat": ("refcat",),
    "id_propietario": ("nº usuario",),
    "id_cliente": (DEFAULT_CLIENT_COLUMN,),
    "propietario": ("propietario",),
    "client_name": ("arrendatario",),
    "dni": ("nif", "NIF", "dni", "DNI"),
    "cultivo": ("cultivo",),
    "variedad": ("variedad",),
    "tipo_riego": ("tipo Riego",),
    "tipo_uso": ("tipo Uso",),
    "superficie_uso": ("superficie Uso(ha)",),
    "presentado": ("plan de cultivo presentado",),
    "contador": ("nombre Contador",),
    "hidrante": ("nombre Hidrante",),
    "linea": ("nombre Linea",),
    "num_registro": ("codigo plan de cultivo",),
    "parcela_label": ("PARCELA",),
}
EXCEL_COLUMN_MAPPING_LABELS: dict[str, str] = {
    "sector": "Sector",
    "poligono": "Poligono",
    "parcela": "Parcela",
    "subparcela": "Subparcela",
    "refcat": "Refcat",
    "id_propietario": "Usuario propietario",
    "id_cliente": "Usuario declaracion",
    "propietario": "Propietario",
    "client_name": "Arrendatario",
    "dni": "DNI/NIF",
    "cultivo": "Cultivo",
    "variedad": "Variedad",
    "tipo_riego": "Tipo riego",
    "tipo_uso": "Tipo uso",
    "superficie_uso": "Superficie uso",
    "presentado": "Presentado",
    "contador": "Contador",
    "hidrante": "Hidrante",
    "linea": "Linea",
    "num_registro": "Codigo plan",
    "parcela_label": "Parcela Excel",
}
REQUIRED_EXCEL_COLUMN_KEYS = {
    "sector",
    "poligono",
    "parcela",
    "subparcela",
    "refcat",
    "id_propietario",
    "id_cliente",
    "cultivo",
    "variedad",
    "tipo_riego",
    "superficie_uso",
}
AREA_MATCH_ABS_TOLERANCE = 0.15
AREA_MATCH_REL_TOLERANCE = 0.02
INVALID_NUM_REGISTRO_KEYS = {
    "activadoparapoderfacturar",
}

CATASTRO_DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
CATASTRO_DNPPP_CODIGOS_URL = (
    "https://ovc.catastro.meh.es/ovcservweb/OVCSWLocalizacionRC/"
    "OVCCallejeroCodigos.asmx/Consulta_DNPPP_Codigos"
)
CATASTRO_IMPRODUCTIVO_VALUES = {"improductivo", "improductiva"}
CATASTRO_RATE_LIMIT_DELAY = 0.25
_last_catastro_request_time = 0.0
MYSQL_FETCH_BATCH_SIZE = 5000
MYSQL_EXECUTE_BATCH_SIZE = 500
GUI_SQL_INSERT_CHUNK_SIZE = 200000
MYSQL_CONNECT_TIMEOUT = 10
MYSQL_READ_TIMEOUT = 60
MYSQL_WRITE_TIMEOUT = 60
FK_CHECKS_OFF_SQL = "SET FOREIGN_KEY_CHECKS = 0;"
FK_CHECKS_ON_SQL = "SET FOREIGN_KEY_CHECKS = 1;"
GE_PARCELAS_COLUMNS = [
    "idParcela",
    "refCat",
    "dimension",
    "provisional",
    "fechaAlta",
    "geometrygood",
    "poligono",
    "parcela",
    "paraje",
    "sector",
    "terminoMunicipal",
]
GE_POLIGONOS_CULTIVO_COLUMNS = [
    "refcatPoligono",
    "fechaAlta",
    "geometrygood",
    "dimension",
    "poligonoCat",
    "cultivoAprovechamiento",
    "variedad",
    "superficieCatastral",
    "superficieRegadio",
    "tipoSuelo",
    "comentarios",
    "gruposGestion",
    "hidrante",
    "linea",
]

DATABASE_SECTORS: dict[str, set[int]] = {
    "hidrasmart_is_b1": {1},
    "hidrasmart_is_b2": {2, 6},
    "hidrasmart_is_b3": {3},
    "hidrasmart_is_b4": {4},
    "hidrasmart_is_b5": {5},
}

RIEGO_ALIASES = {
    "": "ninguno",
    "noasignado": "ninguno",
    "nodefinido": "ninguno",
    "sinriego": "ninguno",
    "ninguno": "ninguno",
}

CULTIVO_ALIASES = {
    "noasignado": "ninguno",
    "nodefinido": "ninguno",
    "nocultivo": "ninguno",
    "sinriego": "ninguno",
    "ninguno": "ninguno",
    "vinedodevinificacion": "vid",
    "vinodevinificacion": "vid",
    "praderaspastosptes": "praderas",
    "olivardeaceitunaparaaceite": "olivardeaceituna",
    "nogales": "nogales",
    "almendros": "almendros",
}

@dataclass(frozen=True)
class ExcelUseRow:
    row_number: int
    database: str
    sector: int
    poligono: int
    parcela: int
    subparcela: str
    refcat_poligono: str
    id_propietario: int
    propietario: str
    id_cliente: int
    client_name: str
    dni: str
    cultivo: str
    variedad: str
    tipo_riego: str
    tipo_uso: str
    area: float
    estado: str
    id_nodo: str | None
    nombre_linea: str | None
    num_registro: str | None
    parcela_label: str


@dataclass
class ResolvedUseRow:
    source: ExcelUseRow
    refcat_poligono: str
    id_cliente: int
    id_cultivo: int
    id_riego: int
    area: float
    num_registro: str = ""


@dataclass(frozen=True)
class ValidatedUseRow:
    source: ExcelUseRow
    parent_refcat: str
    id_cliente: int
    id_cultivo: int
    id_riego: int


@dataclass(frozen=True)
class PoligonoCultivoTarget:
    refcat_poligono: str
    dimension: float


@dataclass(frozen=True)
class ParentPoligonoCounts:
    parent_refcat: str
    ge_parcelas_count: int = 0
    ge_poligonos_count: int = 0


@dataclass
class DeclarationImport:
    id_declaracion: int
    refcat_poligono: str
    id_campana: int
    id_cliente: int
    estado: str
    area_declarada: float = 0.0
    id_nodo: str | None = None
    num_registro: str | None = None
    source_rows: list[int] = field(default_factory=list)
    usos: list[ResolvedUseRow] = field(default_factory=list)


@dataclass
class DatabasePlan:
    database: str
    id_campana: int
    declarations: list[DeclarationImport]
    existing_ids_to_replace: list[int]
    warnings: list[str]
    stats: dict[str, int]


@dataclass
class ArrendamientoImport:
    id_arrendamiento: str
    refcat_poligono: str
    id_propietario: int
    id_arrendatario: int
    fecha_inicio: date
    fecha_fin: date
    area: float
    id_nodo: str | None
    source_declarations: list[int] = field(default_factory=list)
    source_refcats: list[str] = field(default_factory=list)
    source_rows: list[int] = field(default_factory=list)


@dataclass(frozen=True)
class ClientResolution:
    requested_id: int
    resolved_id: int
    dni: str
    used_dni_fallback: bool


@dataclass(frozen=True)
class ExcelCounterCandidate:
    row_number: int
    name: str
    key: str
    source_column: str


@dataclass(frozen=True)
class ExcelParcelRefcat:
    row_number: int
    refcat: str
    expected_database: str | None
    sector: int | None
    label: str


@dataclass(frozen=True)
class ParcelRefcatLocation:
    database: str
    refcat: str
    sector: int | None
    poligono: int | None
    parcela: int | None


@dataclass(frozen=True)
class MissingPoligonoCultivoInsert:
    database: str
    parent_refcat: str
    target_refcat: str
    row_numbers: tuple[int, ...]


def script_dir() -> Path:
    return project_root() / "Importar declaraciones"


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def default_excel_path() -> Path:
    candidates = [
        script_dir() / "2usuariosParcelasUsos 1_con_refcat.xlsx",
        script_dir() / "usuariosParcelasUsos 1_con_refcat.xlsx",
        script_dir() / "usuariosParcelasUsos 1.xls",
        script_dir() / "usuariosParcelasUsos 1.xlsx",
        project_root() / "ficheros" / "usuariosParcelasUsos.xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


def default_output_dir() -> Path:
    return script_dir() / "reportes" / "sql_declaraciones"


def default_ignore_path() -> Path:
    return script_dir() / DEFAULT_IGNORE_FILE_NAME


def ensure_ignore_file(ignore_path: Path | None) -> None:
    if ignore_path is None:
        return
    ignore_path.parent.mkdir(parents=True, exist_ok=True)
    ignore_path.touch(exist_ok=True)


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if math.isnan(value):
            return ""
        if value.is_integer():
            return str(int(value)).strip()
    return str(value).strip()


def clean_optional_text(value: Any) -> str | None:
    text = normalize_text(value)
    if not text:
        return None
    if normalize_key(text) in {"noasignado", "nodefinido", "nan", "none"}:
        return None
    return text


def clean_counter_text(value: Any) -> str | None:
    text = clean_optional_text(value)
    if not text:
        return None
    if normalize_key(text) == "sincontador":
        return None
    return text


def select_counter_text(contador: Any, hidrante: Any) -> str | None:
    contador_text = clean_optional_text(contador)
    if contador_text:
        if normalize_key(contador_text) == "sincontador":
            return None
        return contador_text
    return clean_counter_text(hidrante)


def normalize_num_registro(value: Any) -> str | None:
    text = clean_optional_text(value)
    if not text:
        return None
    text = text.strip()
    if normalize_key(text) in INVALID_NUM_REGISTRO_KEYS:
        return None
    if text.upper().startswith("DEC-"):
        suffix = text[4:].strip()
    else:
        suffix = text
    suffix = suffix.strip()
    if not suffix:
        return None
    return f"DEC-{suffix}"


def normalize_counter_key(value: Any) -> str:
    return " ".join(normalize_text(value).split()).casefold()


def normalize_key(value: Any) -> str:
    text = normalize_text(value).lower()
    text = "".join(
        char for char in unicodedata.normalize("NFKD", text) if not unicodedata.combining(char)
    )
    return "".join(char for char in text if char.isalnum())


def normalize_riego_key(value: Any) -> str:
    key = normalize_key(value)
    return RIEGO_ALIASES.get(key, key)


def normalize_cultivo_key(value: Any) -> str:
    key = normalize_key(value)
    return CULTIVO_ALIASES.get(key, key)


def normalize_refcat(value: Any) -> str:
    return "".join(ch for ch in normalize_text(value).upper() if ch.isalnum())


def normalize_dni(value: Any) -> str:
    return "".join(ch for ch in normalize_text(value).upper() if ch.isalnum())


def normalize_row_dni(row: Any) -> str:
    for column in ("nif", "NIF", "dni", "DNI"):
        dni = normalize_dni(row.get(column))
        if dni:
            return dni
    return ""


def normalize_subparcela(value: Any) -> str:
    text = normalize_refcat(value)
    if not text:
        return ""
    text = text.lstrip("0")
    if not text or set(text) == {"0"}:
        return ""
    return text


def normalize_int(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    text = normalize_text(value).replace(",", ".")
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    if not number.is_integer():
        return None
    return int(number)


def normalize_float(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    text = normalize_text(value).replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_excel_sector(value: Any) -> int | None:
    text = normalize_text(value).upper()
    if not text:
        return None
    match = re.search(r"(\d+)", text)
    if match:
        return int(match.group(1))
    return normalize_int(value)


def parse_poligono_parcela_from_refcat(refcat: str) -> tuple[int | None, int | None]:
    cleaned = normalize_refcat(refcat)
    if len(cleaned) >= 14 and cleaned[5:6].isalpha():
        try:
            return int(cleaned[6:9]), int(cleaned[9:14])
        except ValueError:
            return None, None
    return None, None


def parent_refcat_from_poligono(refcat_poligono: str) -> str:
    cleaned = normalize_refcat(refcat_poligono)
    return cleaned[:14] if len(cleaned) >= 14 else cleaned


def internal_refcat_from_catastro_refcat(refcat: str) -> str:
    cleaned = normalize_refcat(refcat)
    if len(cleaned) <= 14:
        return cleaned
    parent_refcat = cleaned[:14]
    suffix = cleaned[14:]
    if len(suffix) == 4:
        internal_suffix = normalize_subparcela(suffix)
        return f"{parent_refcat}{internal_suffix}" if internal_suffix else parent_refcat
    return cleaned


def build_refcat_poligono(parent_refcat: str, subparcela: str) -> str:
    return f"{parent_refcat}{subparcela}" if subparcela else parent_refcat


def build_excel_parent_refcat_values(poligono: int | None, parcela: int | None) -> str:
    if poligono is None or parcela is None:
        return ""
    return f"{DEFAULT_REFCAT_PREFIX}{poligono:03d}{parcela:05d}"


def build_excel_refcat_candidate_values(
    poligono: int | None,
    parcela: int | None,
    subparcela: str | None,
) -> str:
    parent_refcat = build_excel_parent_refcat_values(poligono, parcela)
    if not parent_refcat:
        return ""
    return build_refcat_poligono(parent_refcat, subparcela or "")


def build_excel_poligono_label_values(
    sector: int | None,
    poligono: int | None,
    parcela: int | None,
    subparcela: str | None,
) -> str:
    subparcela_text = subparcela or "<sin subparcela>"
    if poligono is None or parcela is None:
        return f"{DEFAULT_REFCAT_PREFIX}???{subparcela_text}"
    return f"{build_excel_parent_refcat_values(poligono, parcela)}{subparcela_text}"


def build_excel_poligono_label(source: ExcelUseRow) -> str:
    if source.refcat_poligono:
        return source.refcat_poligono
    return build_excel_poligono_label_values(
        source.sector,
        source.poligono,
        source.parcela,
        source.subparcela,
    )


def sector_database(sector: int) -> str | None:
    for database, sectors in DATABASE_SECTORS.items():
        if sector in sectors:
            return database
    return None


def validate_identifier(identifier: str, label: str = "identificador") -> str:
    if not IDENT_RE.fullmatch(identifier):
        raise ValueError(f"{label} SQL invalido: {identifier!r}")
    return identifier


def q_ident(identifier: str) -> str:
    return f"`{validate_identifier(identifier)}`"


def q_table(database: str, table: str) -> str:
    return f"{q_ident(database)}.{q_ident(table)}"


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, float):
        if math.isnan(value):
            return "NULL"
        return f"{value:.4f}"
    if isinstance(value, int):
        return str(value)
    return "'" + str(value).replace("'", "''") + "'"


def sql_values_insert(table: str, columns: list[str], rows: list[list[Any]]) -> str:
    if not rows:
        return ""
    values = ",\n".join("(" + ", ".join(sql_literal(value) for value in row) + ")" for row in rows)
    column_sql = ", ".join(q_ident(column) for column in columns)
    return f"INSERT INTO {table} ({column_sql})\nVALUES\n{values};"


def split_csv(value: str) -> list[str]:
    return [item.strip() for item in value.split(",") if item.strip()]


def parse_databases(value: str) -> list[str]:
    if normalize_key(value) in {"all", "todas", "todos"}:
        return list(DATABASE_SECTORS)
    databases: list[str] = []
    for raw_item in split_csv(value):
        item = raw_item.lower()
        if item.startswith("b") and item[1:].isdigit():
            item = f"hidrasmart_is_{item}"
        if item.isdigit():
            item = f"hidrasmart_is_b{item}"
        if item not in DATABASE_SECTORS:
            allowed = ", ".join(DATABASE_SECTORS)
            raise ValueError(f"Base de datos no permitida: {raw_item!r}. Permitidas: {allowed}.")
        if item not in databases:
            databases.append(item)
    if not databases:
        raise ValueError("No se ha seleccionado ninguna base de datos.")
    return databases


def resolve_env_file(explicit_path: str | None = None) -> Path:
    if explicit_path:
        path = Path(explicit_path).expanduser().resolve()
        if path.is_file():
            return path
        raise FileNotFoundError(f"No existe el .env indicado: {path}")

    candidates = [
        script_dir() / ".env",
        project_root() / ".env",
        project_root() / "Sincronizar Tabla" / ".env prod",
        project_root() / "Sincronizar Tabla" / ".env prueba",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env en Importar declaraciones, raiz del repo ni Sincronizar Tabla.")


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


def connect_mysql(env: dict[str, Any], database: str, *, autocommit: bool = True) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": database,
        "charset": "utf8mb4",
        "autocommit": autocommit,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": MYSQL_CONNECT_TIMEOUT,
        "read_timeout": MYSQL_READ_TIMEOUT,
        "write_timeout": MYSQL_WRITE_TIMEOUT,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def load_ignored_refcats(ignore_path: Path | None) -> set[str]:
    if ignore_path is None:
        return set()
    ensure_ignore_file(ignore_path)

    ignored: set[str] = set()
    for line in ignore_path.read_text(encoding="utf-8").splitlines():
        value = line.split("#", 1)[0].strip()
        if not value:
            continue
        refcat = normalize_refcat(value)
        if refcat:
            ignored.add(refcat)
            ignored.add(internal_refcat_from_catastro_refcat(refcat))
    return ignored


def load_excel_rows(
    excel_path: Path,
    estado_presentado: str,
    estado_no_presentado: str,
    ignored_refcats: set[str],
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
    custom_column_mapping: dict[str, Any] | None = None,
) -> tuple[list[ExcelUseRow], list[str]]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")

    try:
        frame = pd.read_excel(excel_path, sheet_name=0)
    except ImportError as exc:
        raise RuntimeError(
            f"No se pudo leer {excel_path.name}. Para .xls hace falta xlrd; "
            "ejecuta este script con el Python del sistema que ya tiene xlrd instalado."
        ) from exc

    column_mapping = resolve_excel_column_mapping(custom_column_mapping, client_column)
    excel_columns, missing_columns = resolve_excel_columns(
        frame,
        column_mapping,
        REQUIRED_EXCEL_COLUMN_KEYS,
    )
    if missing_columns:
        raise ValueError(f"Faltan columnas en el Excel: {', '.join(missing_columns)}")

    rows: list[ExcelUseRow] = []
    warnings: list[str] = []
    ignored_rows = 0

    for index, row in frame.iterrows():
        row_number = int(index) + 2
        tipo_uso = normalize_text(excel_value(row, excel_columns, "tipo_uso"))

        sector = parse_excel_sector(excel_value(row, excel_columns, "sector"))
        if sector is None:
            sector = parse_excel_sector(excel_value(row, excel_columns, "parcela_label"))
        if sector is None:
            warnings.append(f"Fila {row_number}: sin sector, ignorada.")
            continue

        database = sector_database(sector)
        if database is None:
            warnings.append(f"Fila {row_number}: sector {sector} sin base de datos configurada, ignorada.")
            continue

        poligono = normalize_int(excel_value(row, excel_columns, "poligono"))
        parcela = normalize_int(excel_value(row, excel_columns, "parcela"))
        subparcela = normalize_subparcela(excel_value(row, excel_columns, "subparcela"))
        excel_refcat = normalize_refcat(excel_value(row, excel_columns, "refcat"))
        refcat_poligono, refcat_parcela = parse_poligono_parcela_from_refcat(excel_refcat)
        if poligono is None and refcat_poligono is not None:
            poligono = refcat_poligono
        if parcela is None and refcat_parcela is not None:
            parcela = refcat_parcela
        id_propietario = normalize_int(excel_value(row, excel_columns, "id_propietario"))
        id_cliente = normalize_int(excel_value(row, excel_columns, "id_cliente"))
        dni = normalize_dni(excel_value(row, excel_columns, "dni")) if id_cliente == id_propietario else ""
        area = normalize_float(excel_value(row, excel_columns, "superficie_uso"))
        cultivo = normalize_text(excel_value(row, excel_columns, "cultivo")) or "NO DEFINIDO"
        variedad = normalize_text(excel_value(row, excel_columns, "variedad")) or "NO DEFINIDO"
        tipo_riego = normalize_text(excel_value(row, excel_columns, "tipo_riego")) or "NO DEFINIDO"

        parent_refcat = parent_refcat_from_poligono(excel_refcat)
        fallback_refcat = build_excel_refcat_candidate_values(poligono, parcela, subparcela or None)
        fallback_parent_refcat = parent_refcat_from_poligono(fallback_refcat)
        ignore_candidates = (
            {excel_refcat, parent_refcat}
            if excel_refcat
            else {fallback_refcat, fallback_parent_refcat}
        )
        if ignored_refcats and any(refcat and refcat in ignored_refcats for refcat in ignore_candidates):
            ignored_rows += 1
            continue

        missing = []
        if poligono is None:
            missing.append("poligono")
        if parcela is None:
            missing.append("parcela")
        if id_cliente is None:
            missing.append(column_display_name(column_mapping, excel_columns, "id_cliente"))
        if area is None:
            missing.append(column_display_name(column_mapping, excel_columns, "superficie_uso"))
        if missing:
            excel_label = excel_refcat or build_excel_poligono_label_values(sector, poligono, parcela, subparcela or None)
            descriptor = normalize_text(excel_value(row, excel_columns, "parcela_label"))
            descriptor_text = f" | PARCELA Excel: {descriptor}" if descriptor and descriptor != excel_label else ""
            warnings.append(
                f"Fila {row_number}: faltan {', '.join(missing)} en {excel_label}{descriptor_text}, ignorada."
            )
            continue

        presentado = normalize_key(excel_value(row, excel_columns, "presentado")) in TRUTHY
        rows.append(
            ExcelUseRow(
                row_number=row_number,
                database=database,
                sector=sector,
                poligono=poligono,
                parcela=parcela,
                subparcela=subparcela,
                refcat_poligono=excel_refcat,
                id_propietario=id_propietario,
                propietario=normalize_text(excel_value(row, excel_columns, "propietario")),
                id_cliente=id_cliente,
                client_name=normalize_text(excel_value(row, excel_columns, "client_name")),
                dni=dni,
                cultivo=cultivo,
                variedad=variedad,
                tipo_riego=tipo_riego,
                tipo_uso=tipo_uso,
                area=round(float(area), 4),
                estado=estado_presentado if presentado else estado_no_presentado,
                id_nodo=select_counter_text(
                    excel_value(row, excel_columns, "contador"),
                    excel_value(row, excel_columns, "hidrante"),
                ),
                nombre_linea=clean_optional_text(excel_value(row, excel_columns, "linea")),
                num_registro=normalize_num_registro(excel_value(row, excel_columns, "num_registro")),
                parcela_label=normalize_text(excel_value(row, excel_columns, "parcela_label")),
            )
        )

    if ignored_rows:
        warnings.append(f"Filas ignoradas por {DEFAULT_IGNORE_FILE_NAME}: {ignored_rows}.")

    return rows, warnings


def fetch_active_campaign(env: dict[str, Any], override: int | None) -> int:
    if override is not None:
        return override

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT idCampana
                FROM aw_campanas
                WHERE CURDATE() BETWEEN fechaInicio AND fechaFin
                ORDER BY fechaInicio DESC, idCampana DESC
                LIMIT 1
                """
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No hay campana activa en hidrasmart_is.aw_campanas para CURDATE(). Usa --campana.")
            return int(row["idCampana"])
    finally:
        close_connection(connection, temp_pem)


def parse_date_value(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = normalize_text(value)
    return datetime.strptime(text, "%Y-%m-%d").date()


def fetch_campaign_dates(env: dict[str, Any], id_campana: int) -> tuple[date, date]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT fechaInicio, fechaFin
                FROM aw_campanas
                WHERE idCampana = %s
                LIMIT 1
                """,
                (id_campana,),
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError(f"No existe idCampana {id_campana} en hidrasmart_is.aw_campanas.")
            return parse_date_value(row["fechaInicio"]), parse_date_value(row["fechaFin"])
    finally:
        close_connection(connection, temp_pem)


def fetch_client_resolutions(
    env: dict[str, Any],
    rows: Iterable[ExcelUseRow],
) -> tuple[dict[tuple[int, str], ClientResolution], set[str]]:
    row_keys = {(row.id_cliente, row.dni) for row in rows}
    if not row_keys:
        return {}, set()

    ids = {id_cliente for id_cliente, _dni in row_keys}
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        existing_ids: set[int] = set()
        with connection.cursor() as cursor:
            if ids:
                placeholders = ", ".join(["%s"] * len(ids))
                cursor.execute(f"SELECT idCliente FROM aw_clientes WHERE idCliente IN ({placeholders})", sorted(ids))
                existing_ids = {int(row["idCliente"]) for row in cursor.fetchall()}

        resolutions: dict[tuple[int, str], ClientResolution] = {}
        for id_cliente, dni in row_keys:
            if id_cliente in existing_ids:
                resolutions[(id_cliente, dni)] = ClientResolution(
                    requested_id=id_cliente,
                    resolved_id=id_cliente,
                    dni=dni,
                    used_dni_fallback=False,
                )
        return resolutions, set()
    finally:
        close_connection(connection, temp_pem)


def unique_lookup(rows: Iterable[dict[str, Any]], key_fn, value_column: str, label: str) -> dict[str, int]:
    buckets: dict[str, set[int]] = defaultdict(set)
    for row in rows:
        key = key_fn(row)
        if key:
            buckets[key].add(int(row[value_column]))
    lookup: dict[str, int] = {}
    for key, values in buckets.items():
        if len(values) == 1:
            lookup[key] = next(iter(values))
        else:
            raise ValueError(f"Relacion ambigua en {label} para {key!r}: {sorted(values)}")
    return lookup


def fetch_cultivo_lookup(env: dict[str, Any]) -> list[dict[str, Any]]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute("SELECT idCultivo, variedad, tipoGeneral, tipoEspecifico FROM aw_tiposcultivo")
            return list(cursor.fetchall())
    finally:
        close_connection(connection, temp_pem)


def resolve_cultivo_id(cultivo_rows: list[dict[str, Any]], variedad: str, cultivo: str) -> int | None:
    variedad_key = normalize_cultivo_key(variedad)
    cultivo_key = normalize_cultivo_key(cultivo)
    if not variedad_key and not cultivo_key:
        return None

    def row_variedad(row: dict[str, Any]) -> str:
        return normalize_cultivo_key(row.get("variedad"))

    def row_general(row: dict[str, Any]) -> str:
        return normalize_cultivo_key(row.get("tipoGeneral"))

    def row_especifico(row: dict[str, Any]) -> str:
        return normalize_cultivo_key(row.get("tipoEspecifico"))

    def fuzzy_same(left: str, right: str) -> bool:
        if not left or not right:
            return False
        return left == right or left.startswith(right) or right.startswith(left)

    strategies = [
        lambda row: (row_variedad(row) == variedad_key and row_especifico(row) == cultivo_key),
        lambda row: (row_variedad(row) == variedad_key and row_general(row) == cultivo_key),
        lambda row: (row_variedad(row) == variedad_key and fuzzy_same(row_especifico(row), cultivo_key)),
        lambda row: row_especifico(row) == cultivo_key,
        lambda row: row_variedad(row) == variedad_key,
        lambda row: row_general(row) == cultivo_key,
        lambda row: fuzzy_same(row_especifico(row), cultivo_key),
    ]
    for strategy in strategies:
        matches = {int(row["idCultivo"]) for row in cultivo_rows if strategy(row)}
        if len(matches) == 1:
            return next(iter(matches))
        if len(matches) > 1:
            return None
    return None


def resolve_default_cultivo_id(cultivo_rows: list[dict[str, Any]]) -> int | None:
    preferred_keys = ("ninguno", "nodefinido", "noasignado", "nocultivo", "sinriego")
    for key in preferred_keys:
        matches = {
            int(row["idCultivo"])
            for row in cultivo_rows
            if key
            in {
                normalize_cultivo_key(row.get("variedad")),
                normalize_cultivo_key(row.get("tipoGeneral")),
                normalize_cultivo_key(row.get("tipoEspecifico")),
            }
        }
        if matches:
            return min(matches)
    return None


def fetch_riego_lookup(env: dict[str, Any]) -> dict[str, int]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute("SELECT idRiego, tipo FROM aw_tiposriego")
            rows = list(cursor.fetchall())
            return unique_lookup(rows, lambda row: normalize_riego_key(row.get("tipo")), "idRiego", "aw_tiposriego.tipo")
    finally:
        close_connection(connection, temp_pem)


def resolve_default_riego_id(riego_lookup: dict[str, int]) -> int | None:
    for key in ("ninguno", "nodefinido", "noasignado", "sinriego", ""):
        resolved_key = RIEGO_ALIASES.get(key, key)
        if resolved_key in riego_lookup:
            return int(riego_lookup[resolved_key])
    return None


def fetch_geometry_lookup(env: dict[str, Any], database: str) -> dict[tuple[int, int], set[str]]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        parent_lookup: dict[tuple[int, int], set[str]] = defaultdict(set)
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT p.refCat, p.sector, p.poligono, p.parcela
                FROM ge_parcelas p
                WHERE EXISTS (
                      SELECT 1
                      FROM ge_poligonoscultivo pc
                      WHERE LEFT(pc.refcatPoligono, 14) = p.refCat
                  )
                """
            )
            for row in cursor.fetchall():
                parent_refcat = parent_refcat_from_poligono(row.get("refCat"))
                if not parent_refcat:
                    continue
                poligono = normalize_int(row.get("poligono"))
                parcela = normalize_int(row.get("parcela"))
                if poligono is None or parcela is None:
                    poligono, parcela = parse_poligono_parcela_from_refcat(parent_refcat)
                if poligono is None or parcela is None:
                    continue
                parent_lookup[(poligono, parcela)].add(parent_refcat)
        return dict(parent_lookup)
    finally:
        close_connection(connection, temp_pem)


def fetch_poligonos_by_parent(
    env: dict[str, Any],
    database: str,
    parent_refcats: set[str],
) -> dict[str, list[PoligonoCultivoTarget]]:
    if not parent_refcats:
        return {}
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        result: dict[str, list[PoligonoCultivoTarget]] = defaultdict(list)
        with connection.cursor() as cursor:
            parent_list = sorted(parent_refcats)
            for start in range(0, len(parent_list), 800):
                chunk = parent_list[start : start + 800]
                placeholders = ", ".join(["%s"] * len(chunk))
                cursor.execute(
                    f"""
                    SELECT
                        refcatPoligono,
                        COALESCE(dimension, superficieCatastral, superficieRegadio, 0) AS area_poligono
                    FROM ge_poligonoscultivo
                    WHERE LEFT(refcatPoligono, 14) IN ({placeholders})
                    ORDER BY refcatPoligono
                    """,
                    chunk,
                )
                for row in cursor.fetchall():
                    refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                    parent = parent_refcat_from_poligono(refcat_poligono)
                    if not parent:
                        continue
                    result[parent].append(
                        PoligonoCultivoTarget(
                            refcat_poligono=refcat_poligono,
                            dimension=round(float(row.get("area_poligono") or 0), 4),
                        )
                    )
        return {parent: sorted(poligonos, key=lambda item: item.refcat_poligono) for parent, poligonos in result.items()}
    finally:
        close_connection(connection, temp_pem)


def fetch_parent_poligono_counts(
    env: dict[str, Any],
    database: str,
    parent_refcats: set[str],
) -> dict[str, ParentPoligonoCounts]:
    if not parent_refcats:
        return {}
    counts = {
        parent_refcat: ParentPoligonoCounts(parent_refcat=parent_refcat)
        for parent_refcat in parent_refcats
    }
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        parent_list = sorted(parent_refcats)
        with connection.cursor() as cursor:
            for start in range(0, len(parent_list), 800):
                chunk = parent_list[start : start + 800]
                placeholders = ", ".join(["%s"] * len(chunk))
                cursor.execute(
                    f"""
                    SELECT refCat AS parent_refcat, COUNT(*) AS total
                    FROM ge_parcelas
                    WHERE refCat IN ({placeholders})
                    GROUP BY refCat
                    """,
                    chunk,
                )
                for row in cursor.fetchall():
                    parent_refcat = parent_refcat_from_poligono(row.get("parent_refcat"))
                    if parent_refcat in counts:
                        current = counts[parent_refcat]
                        counts[parent_refcat] = ParentPoligonoCounts(
                            parent_refcat=parent_refcat,
                            ge_parcelas_count=int(row.get("total") or 0),
                            ge_poligonos_count=current.ge_poligonos_count,
                        )

                cursor.execute(
                    f"""
                    SELECT LEFT(refcatPoligono, 14) AS parent_refcat, COUNT(*) AS total
                    FROM ge_poligonoscultivo
                    WHERE LEFT(refcatPoligono, 14) IN ({placeholders})
                    GROUP BY LEFT(refcatPoligono, 14)
                    """,
                    chunk,
                )
                for row in cursor.fetchall():
                    parent_refcat = parent_refcat_from_poligono(row.get("parent_refcat"))
                    if parent_refcat in counts:
                        current = counts[parent_refcat]
                        counts[parent_refcat] = ParentPoligonoCounts(
                            parent_refcat=parent_refcat,
                            ge_parcelas_count=current.ge_parcelas_count,
                            ge_poligonos_count=int(row.get("total") or 0),
                        )
        return counts
    finally:
        close_connection(connection, temp_pem)


def fetch_poligono_refcats(
    env: dict[str, Any],
    database: str,
    progress_callback: Callable[[str], None] | None = None,
) -> set[str]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        refcats: set[str] = set()
        next_progress = MYSQL_FETCH_BATCH_SIZE
        with connection.cursor(pymysql.cursors.SSDictCursor) as cursor:
            cursor.execute("SELECT refcatPoligono FROM ge_poligonoscultivo")
            while True:
                rows = cursor.fetchmany(MYSQL_FETCH_BATCH_SIZE)
                if not rows:
                    break
                for row in rows:
                    refcat = normalize_refcat(row.get("refcatPoligono"))
                    if refcat:
                        refcats.add(refcat)
                if progress_callback and len(refcats) >= next_progress:
                    progress_callback(f"Leyendo {database}: {len(refcats)} refcats...")
                    next_progress = len(refcats) + MYSQL_FETCH_BATCH_SIZE
        if progress_callback:
            progress_callback(f"Leyendo {database}: {len(refcats)} refcats completado.")
        return refcats
    finally:
        close_connection(connection, temp_pem)


def find_excel_column(frame: pd.DataFrame, candidates: Iterable[str]) -> str | None:
    columns_by_key = {normalize_key(column): column for column in frame.columns}
    for candidate in candidates:
        column = columns_by_key.get(normalize_key(candidate))
        if column is not None:
            return column
    return None


def read_excel_columns(excel_path: Path) -> list[str]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")
    try:
        frame = pd.read_excel(excel_path, sheet_name=0, nrows=0)
    except ImportError as exc:
        raise RuntimeError(
            f"No se pudo leer {excel_path.name}. Para .xls hace falta xlrd; "
            "ejecuta este script con el Python del sistema que ya tiene xlrd instalado."
        ) from exc
    return [str(column) for column in frame.columns]


def excel_has_refcat_column(excel_path: Path) -> bool:
    return any(normalize_key(column) == "refcat" for column in read_excel_columns(excel_path))


def create_temporary_refcat_excel(
    excel_path: Path,
    env_path: Path,
    databases: list[str],
    temporary_directory: Path,
    progress_callback: Callable[[str], None] | None = None,
) -> Path:
    """Genera una copia XLSX temporal con REFCAT mediante el resolvedor existente."""
    creator_script = Path(__file__).resolve().parents[1] / "excel" / "crear_columna_refcat_excel.py"
    if not creator_script.is_file():
        raise FileNotFoundError(f"No existe el creador de columna REFCAT: {creator_script}")

    output_path = temporary_directory / f"{excel_path.stem}_con_refcat_temporal.xlsx"
    command = [
        sys.executable,
        str(creator_script),
        "--input",
        str(excel_path),
        "--output",
        str(output_path),
        "--database",
        ",".join(databases),
        "--env",
        str(env_path),
    ]
    if progress_callback:
        progress_callback("Creando una copia temporal del Excel con la columna REFCAT...")

    completed = subprocess.run(
        command,
        cwd=project_root(),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        check=False,
    )
    if completed.returncode != 0:
        details = completed.stdout.strip()
        if len(details) > 4000:
            details = details[-4000:]
        raise RuntimeError(
            "No se pudo crear la copia temporal con REFCAT."
            + (f"\n\n{details}" if details else "")
        )
    if not output_path.is_file():
        raise RuntimeError("El creador de REFCAT no produjo el Excel temporal esperado.")
    if progress_callback:
        progress_callback("Copia temporal con REFCAT creada. Generando declaraciones...")
    return output_path


def parse_column_mapping_spec(spec: str | None) -> dict[str, Any]:
    text = (spec or "").strip()
    if not text:
        return {}

    if not text.startswith("{"):
        possible_path = Path(text).expanduser()
        if possible_path.is_file():
            text = possible_path.read_text(encoding="utf-8").strip()

    try:
        parsed = json.loads(text)
    except json.JSONDecodeError as exc:
        raise ValueError(
            "El mapeo de columnas debe ser JSON, por ejemplo "
            '{"superficie_uso": "Mi superficie", "id_cliente": "Mi usuario"}, '
            "o una ruta a un JSON."
        ) from exc

    if not isinstance(parsed, dict):
        raise ValueError("El mapeo de columnas debe ser un objeto JSON.")
    return parsed


def normalize_mapping_candidates(value: Any) -> tuple[str, ...]:
    if value is None:
        return ()
    if isinstance(value, str):
        text = value.strip()
        return (text,) if text else ()
    if isinstance(value, (list, tuple)):
        candidates = tuple(str(item).strip() for item in value if str(item).strip())
        return candidates
    raise ValueError("Cada entrada del mapeo debe ser texto o lista de textos.")


def normalize_custom_column_mapping(custom_mapping: dict[str, Any] | None) -> dict[str, tuple[str, ...]]:
    if not custom_mapping:
        return {}

    logical_keys = {normalize_key(key): key for key in DEFAULT_EXCEL_COLUMN_MAPPING}
    normalized: dict[str, tuple[str, ...]] = {}
    for raw_key, raw_value in custom_mapping.items():
        key = logical_keys.get(normalize_key(raw_key))
        if key is None:
            valid_keys = ", ".join(sorted(DEFAULT_EXCEL_COLUMN_MAPPING))
            raise ValueError(f"Clave de mapeo no valida: {raw_key!r}. Claves validas: {valid_keys}.")
        normalized[key] = normalize_mapping_candidates(raw_value)
    return normalized


def resolve_excel_column_mapping(
    custom_mapping: dict[str, Any] | None = None,
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
) -> dict[str, tuple[str, ...]]:
    mapping = dict(DEFAULT_EXCEL_COLUMN_MAPPING)
    normalized_custom = normalize_custom_column_mapping(custom_mapping)
    mapping.update(normalized_custom)

    selected_client_column = (client_column or "").strip()
    if selected_client_column and (
        selected_client_column != DEFAULT_CLIENT_COLUMN or "id_cliente" not in normalized_custom
    ):
        mapping["id_cliente"] = (selected_client_column,)
    return mapping


def resolve_excel_columns(
    frame: pd.DataFrame,
    column_mapping: dict[str, tuple[str, ...]],
    required_keys: set[str],
) -> tuple[dict[str, str | None], list[str]]:
    resolved: dict[str, str | None] = {}
    missing: list[str] = []
    for key, candidates in column_mapping.items():
        column = find_excel_column(frame, candidates)
        resolved[key] = column
        if key in required_keys and column is None:
            missing.append(column_display_name(column_mapping, resolved, key))
    return resolved, sorted(missing)


def column_display_name(
    column_mapping: dict[str, tuple[str, ...]],
    resolved_columns: dict[str, str | None],
    key: str,
) -> str:
    resolved = resolved_columns.get(key)
    if resolved:
        return resolved
    candidates = column_mapping.get(key) or ()
    if candidates:
        return "/".join(candidates)
    return key


def excel_value(row: Any, resolved_columns: dict[str, str | None], key: str) -> Any:
    column = resolved_columns.get(key)
    return row.get(column) if column else None


def load_excel_counter_candidates(
    excel_path: Path,
    custom_column_mapping: dict[str, Any] | None = None,
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
) -> tuple[list[ExcelCounterCandidate], list[str]]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")

    try:
        frame = pd.read_excel(excel_path, sheet_name=0)
    except ImportError as exc:
        raise RuntimeError(
            f"No se pudo leer {excel_path.name}. Para .xls hace falta xlrd; "
            "ejecuta este script con el Python del sistema que ya tiene xlrd instalado."
        ) from exc

    column_mapping = resolve_excel_column_mapping(custom_column_mapping, client_column)
    excel_columns, _missing_columns = resolve_excel_columns(frame, column_mapping, set())
    contador_column = excel_columns.get("contador")
    hidrante_column = excel_columns.get("hidrante")
    if contador_column is None and hidrante_column is None:
        contador_label = column_display_name(column_mapping, excel_columns, "contador")
        hidrante_label = column_display_name(column_mapping, excel_columns, "hidrante")
        return [], [f"No existen las columnas {contador_label} ni {hidrante_label} en el Excel."]

    counters: list[ExcelCounterCandidate] = []
    for index, row in frame.iterrows():
        row_number = int(index) + 2
        contador = clean_optional_text(row.get(contador_column)) if contador_column else None
        if contador and normalize_key(contador) == "sincontador":
            continue
        if contador:
            name = contador
            source_column = contador_column
        else:
            hidrante = clean_counter_text(row.get(hidrante_column)) if hidrante_column else None
            name = hidrante
            source_column = hidrante_column if hidrante else None
        if not name or not source_column:
            continue
        key = normalize_counter_key(name)
        if key:
            counters.append(
                ExcelCounterCandidate(
                    row_number=row_number,
                    name=name,
                    key=key,
                    source_column=source_column,
                )
            )
    return counters, []


def fetch_counter_keys(
    env: dict[str, Any],
    database: str,
    progress_callback: Callable[[str], None] | None = None,
) -> set[str]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        counters: set[str] = set()
        next_progress = MYSQL_FETCH_BATCH_SIZE
        with connection.cursor(pymysql.cursors.SSDictCursor) as cursor:
            cursor.execute("SELECT idNodoCont FROM ge_contadores WHERE idNodoCont IS NOT NULL")
            while True:
                rows = cursor.fetchmany(MYSQL_FETCH_BATCH_SIZE)
                if not rows:
                    break
                for row in rows:
                    key = normalize_counter_key(row.get("idNodoCont"))
                    if key:
                        counters.add(key)
                if progress_callback and len(counters) >= next_progress:
                    progress_callback(f"Leyendo {database}: {len(counters)} contadores...")
                    next_progress = len(counters) + MYSQL_FETCH_BATCH_SIZE
        if progress_callback:
            progress_callback(f"Leyendo {database}: {len(counters)} contadores completado.")
        return counters
    finally:
        close_connection(connection, temp_pem)


def fetch_counter_keys_for_all_databases(
    env: dict[str, Any],
    progress_callback: Callable[[str], None] | None = None,
) -> set[str]:
    counter_keys: set[str] = set()
    for database in DATABASE_SECTORS:
        if progress_callback:
            progress_callback(f"Comprobando contadores existentes en {database}...")
        counter_keys.update(fetch_counter_keys(env, database, progress_callback))
    return counter_keys


def filter_rows_with_existing_counters(
    env: dict[str, Any],
    rows: list[ExcelUseRow],
    progress_callback: Callable[[str], None] | None = None,
) -> tuple[list[ExcelUseRow], list[str]]:
    existing_counter_keys = fetch_counter_keys_for_all_databases(env, progress_callback)
    filtered_rows: list[ExcelUseRow] = []
    warnings: list[str] = []
    ignored_count = 0

    for row in rows:
        counter_name = row.id_nodo
        counter_key = normalize_counter_key(counter_name)
        if not counter_key:
            ignored_count += 1
            continue
        if counter_key not in existing_counter_keys:
            ignored_count += 1
            continue
        filtered_rows.append(row)

    if ignored_count:
        warnings.insert(0, f"Filas ignoradas por Solo contadores existentes: {ignored_count}.")
    return filtered_rows, warnings


def build_missing_counters_report(
    env: dict[str, Any],
    excel_path: Path,
    databases: list[str],
    progress_callback: Callable[[str], None] | None = None,
    custom_column_mapping: dict[str, Any] | None = None,
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
) -> str:
    if progress_callback:
        progress_callback("Leyendo contadores del Excel...")
    excel_counters, warnings = load_excel_counter_candidates(
        excel_path,
        custom_column_mapping,
        client_column,
    )

    candidates_by_key: dict[str, list[ExcelCounterCandidate]] = defaultdict(list)
    for counter in excel_counters:
        candidates_by_key[counter.key].append(counter)

    if not candidates_by_key:
        lines = [
            "-- CONTADORES FALTANTES",
            f"-- Bases consultadas: {', '.join(databases)}",
            "-- Contadores/hidrantes unicos en Excel: 0",
            "-- Encontrados en ge_contadores.idNodoCont: 0",
            "-- Faltantes: 0",
        ]
        if warnings:
            for warning in warnings:
                lines.append(f"-- Aviso: {warning}")
        else:
            lines.append("-- Aviso: No hay valores en nombre Contador ni nombre Hidrante.")
        return "\n".join(lines)

    database_counter_keys: set[str] = set()
    for database in databases:
        if progress_callback:
            progress_callback(f"Comprobando contadores en {database}...")
        database_counter_keys.update(fetch_counter_keys(env, database, progress_callback))

    missing_keys = sorted(key for key in candidates_by_key if key not in database_counter_keys)
    found_count = len(candidates_by_key) - len(missing_keys)

    lines = [
        "-- CONTADORES FALTANTES",
        f"-- Bases consultadas: {', '.join(databases)}",
        f"-- Contadores/hidrantes unicos en Excel: {len(candidates_by_key)}",
        f"-- Encontrados en ge_contadores.idNodoCont: {found_count}",
        f"-- Faltantes: {len(missing_keys)}",
    ]

    for warning in warnings:
        lines.append(f"-- Aviso: {warning}")

    for key in missing_keys:
        occurrences = candidates_by_key[key]
        first = occurrences[0]
        rows = ", ".join(str(item.row_number) for item in occurrences[:20])
        if len(occurrences) > 20:
            rows += f", ... (+{len(occurrences) - 20})"
        columns = sorted({item.source_column for item in occurrences})
        lines.append(f"-- - {first.name} | filas Excel: {rows} | columna: {', '.join(columns)}")

    return "\n".join(lines)


def load_excel_parcel_refcats(
    excel_path: Path,
    custom_column_mapping: dict[str, Any] | None = None,
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
) -> tuple[list[ExcelParcelRefcat], list[str]]:
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")

    try:
        frame = pd.read_excel(excel_path, sheet_name=0)
    except ImportError as exc:
        raise RuntimeError(
            f"No se pudo leer {excel_path.name}. Para .xls hace falta xlrd; "
            "ejecuta este script con el Python del sistema que ya tiene xlrd instalado."
        ) from exc

    column_mapping = resolve_excel_column_mapping(custom_column_mapping, client_column)
    excel_columns, _missing_columns = resolve_excel_columns(frame, column_mapping, set())
    sector_column = excel_columns.get("sector")
    refcat_column = excel_columns.get("refcat")
    parcela_column = excel_columns.get("parcela_label")
    missing_columns = []
    if sector_column is None:
        missing_columns.append(column_display_name(column_mapping, excel_columns, "sector"))
    if refcat_column is None:
        missing_columns.append(column_display_name(column_mapping, excel_columns, "refcat"))
    if missing_columns:
        raise ValueError(f"Faltan columnas en el Excel para revisar balsas: {', '.join(missing_columns)}")

    rows: list[ExcelParcelRefcat] = []
    warnings: list[str] = []
    for index, row in frame.iterrows():
        row_number = int(index) + 2
        raw_refcat = normalize_refcat(row.get(refcat_column))
        refcat = parent_refcat_from_poligono(raw_refcat)
        if not refcat:
            warnings.append(f"Fila {row_number}: columna refcat vacia; no se comprueba ge_parcelas.")
            continue
        sector = parse_excel_sector(row.get(sector_column))
        expected_database = sector_database(sector) if sector is not None else None
        if expected_database is None:
            warnings.append(
                f"Fila {row_number}: sector {normalize_text(row.get(sector_column)) or '<vacio>'} "
                f"sin balsa configurada para refcat {refcat}."
            )
        label = normalize_text(row.get(parcela_column)) if parcela_column else ""
        rows.append(
            ExcelParcelRefcat(
                row_number=row_number,
                refcat=refcat,
                expected_database=expected_database,
                sector=sector,
                label=label,
            )
        )
    return rows, warnings


def fetch_parcela_refcat_locations(
    env: dict[str, Any],
    refcats: set[str],
    progress_callback: Callable[[str], None] | None = None,
) -> dict[str, list[ParcelRefcatLocation]]:
    if not refcats:
        return {}

    locations: dict[str, list[ParcelRefcatLocation]] = defaultdict(list)
    for database in DATABASE_SECTORS:
        if progress_callback:
            progress_callback(f"Leyendo ge_parcelas completa en {database}...")
        connection = None
        temp_pem = None
        read_count = 0
        matched_count = 0
        try:
            connection, temp_pem = connect_mysql(env, database)
            with connection.cursor(pymysql.cursors.SSDictCursor) as cursor:
                cursor.execute("SELECT refCat, sector, poligono, parcela FROM ge_parcelas")
                while True:
                    rows = cursor.fetchmany(MYSQL_FETCH_BATCH_SIZE)
                    if not rows:
                        break
                    read_count += len(rows)
                    for row in rows:
                        refcat = parent_refcat_from_poligono(row.get("refCat"))
                        if not refcat or refcat not in refcats:
                            continue
                        matched_count += 1
                        locations[refcat].append(
                            ParcelRefcatLocation(
                                database=database,
                                refcat=refcat,
                                sector=normalize_int(row.get("sector")),
                                poligono=normalize_int(row.get("poligono")),
                                parcela=normalize_int(row.get("parcela")),
                            )
                        )
            if progress_callback:
                progress_callback(
                    f"{database}: {read_count} parcelas leidas, {matched_count} coinciden con el Excel."
                )
        finally:
            close_connection(connection, temp_pem)
    return dict(locations)


def _short_row_list(row_numbers: Iterable[int], limit: int = 20) -> str:
    rows = sorted(set(row_numbers))
    text = ", ".join(str(row) for row in rows[:limit])
    if len(rows) > limit:
        text += f", ... (+{len(rows) - limit})"
    return text


def _format_location(location: ParcelRefcatLocation) -> str:
    details = []
    if location.sector is not None:
        details.append(f"sector={location.sector}")
    if location.poligono is not None:
        details.append(f"poligono={location.poligono}")
    if location.parcela is not None:
        details.append(f"parcela={location.parcela}")
    suffix = f" ({', '.join(details)})" if details else ""
    return f"{location.database}{suffix}"


def short_database_name(database: str | None) -> str:
    if not database:
        return "?"
    return database.replace("hidrasmart_is_", "")


def format_refcat_route(
    refcat: str,
    actual_databases: set[str],
    expected_databases: set[str],
    status: str | None = None,
) -> str:
    actual = ", ".join(short_database_name(database) for database in sorted(actual_databases)) or "?"
    expected = ", ".join(short_database_name(database) for database in sorted(expected_databases)) or "?"
    suffix = f" ({status})" if status else ""
    return f"{refcat} {actual} -> {expected}{suffix}"


def refcat_route_sort_key(
    refcat: str,
    rows_by_refcat: dict[str, list[ExcelParcelRefcat]],
    locations_by_refcat: dict[str, list[ParcelRefcatLocation]],
) -> tuple[str, str, str]:
    actual_databases = {location.database for location in locations_by_refcat.get(refcat, [])}
    expected_databases = {row.expected_database for row in rows_by_refcat.get(refcat, []) if row.expected_database}
    actual = ",".join(short_database_name(database) for database in sorted(actual_databases)) or "?"
    expected = ",".join(short_database_name(database) for database in sorted(expected_databases)) or "?"
    return actual, expected, refcat


def sql_column_list(columns: list[str]) -> str:
    return ", ".join(q_ident(column) for column in columns)


def sql_select_columns(alias: str, columns: list[str]) -> str:
    return ", ".join(f"{alias}.{q_ident(column)}" for column in columns)


def refcat_poligono_parent_condition(alias: str, refcat: str) -> str:
    column = f"{alias}.`refcatPoligono`"
    regex = f"^{normalize_refcat(refcat)}[A-Z]?$"
    return f"({column} = {sql_literal(refcat)} OR {column} REGEXP {sql_literal(regex)})"


def build_wrong_balsa_move_sql(
    rows_by_refcat: dict[str, list[ExcelParcelRefcat]],
    locations_by_refcat: dict[str, list[ParcelRefcatLocation]],
    wrong_refcats: list[str],
) -> list[str]:
    lines: list[str] = [
        "SENTENCIAS PARA MOVER PARCELAS A SU BALSA CORRECTA",
        "-- Revisar antes de ejecutar. Inserta en destino y borra del origen solo si ya existe en destino.",
    ]
    if not wrong_refcats:
        lines.append("-- No hay parcelas en balsa incorrecta.")
        return lines

    parcela_columns = sql_column_list(GE_PARCELAS_COLUMNS)
    parcela_select = sql_select_columns("src_p", GE_PARCELAS_COLUMNS)
    poligono_columns = sql_column_list(GE_POLIGONOS_CULTIVO_COLUMNS)
    poligono_select = sql_select_columns("src_pc", GE_POLIGONOS_CULTIVO_COLUMNS)

    lines.extend([FK_CHECKS_OFF_SQL, "START TRANSACTION;", ""])

    sorted_wrong_refcats = sorted(
        wrong_refcats,
        key=lambda refcat: refcat_route_sort_key(refcat, rows_by_refcat, locations_by_refcat),
    )

    for refcat in sorted_wrong_refcats:
        rows = rows_by_refcat[refcat]
        expected_databases = sorted({row.expected_database for row in rows if row.expected_database})
        actual_databases = sorted({location.database for location in locations_by_refcat.get(refcat, [])})

        if len(expected_databases) != 1 or len(actual_databases) != 1:
            lines.extend(
                [
                    f"-- {refcat}: revisar manualmente; destino={expected_databases or ['sin destino']} "
                    f"origen={actual_databases or ['sin origen']}",
                    "",
                ]
            )
            continue

        source_database = actual_databases[0]
        target_database = expected_databases[0]
        source_parcelas = q_table(source_database, GE_PARCELAS_TABLE)
        target_parcelas = q_table(target_database, GE_PARCELAS_TABLE)
        source_poligonos = q_table(source_database, GE_POLIGONOS_CULTIVO_TABLE)
        target_poligonos = q_table(target_database, GE_POLIGONOS_CULTIVO_TABLE)
        poligono_refcat_condition = refcat_poligono_parent_condition("src_pc", refcat)

        lines.extend(
            [
                f"-- {refcat}: {source_database} -> {target_database}",
                f"INSERT INTO {target_parcelas} ({parcela_columns})",
                f"SELECT {parcela_select}",
                f"FROM {source_parcelas} src_p",
                f"WHERE src_p.`refCat` = {sql_literal(refcat)}",
                f"  AND NOT EXISTS (",
                f"      SELECT 1",
                f"      FROM {target_parcelas} dst_p",
                f"      WHERE dst_p.`refCat` = src_p.`refCat`",
                f"  );",
                "",
                f"INSERT INTO {target_poligonos} ({poligono_columns})",
                f"SELECT {poligono_select}",
                f"FROM {source_poligonos} src_pc",
                f"WHERE {poligono_refcat_condition}",
                f"  AND NOT EXISTS (",
                f"      SELECT 1",
                f"      FROM {target_poligonos} dst_pc",
                f"      WHERE dst_pc.`refcatPoligono` = src_pc.`refcatPoligono`",
                f"  );",
                "",
                f"DELETE src_pc",
                f"FROM {source_poligonos} src_pc",
                f"WHERE {poligono_refcat_condition}",
                f"  AND EXISTS (",
                f"      SELECT 1",
                f"      FROM {target_poligonos} dst_pc",
                f"      WHERE dst_pc.`refcatPoligono` = src_pc.`refcatPoligono`",
                f"  );",
                "",
                f"DELETE src_p",
                f"FROM {source_parcelas} src_p",
                f"WHERE src_p.`refCat` = {sql_literal(refcat)}",
                f"  AND EXISTS (",
                f"      SELECT 1",
                f"      FROM {target_parcelas} dst_p",
                f"      WHERE dst_p.`refCat` = src_p.`refCat`",
                f"  );",
                "",
            ]
        )

    lines.extend(["COMMIT;", FK_CHECKS_ON_SQL])
    return lines


def build_wrong_balsa_refcats_report(
    env: dict[str, Any],
    excel_path: Path,
    progress_callback: Callable[[str], None] | None = None,
    custom_column_mapping: dict[str, Any] | None = None,
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
) -> str:
    if progress_callback:
        progress_callback("Leyendo refcats del Excel para revisar balsas...")
    excel_rows, warnings = load_excel_parcel_refcats(
        excel_path,
        custom_column_mapping,
        client_column,
    )
    rows_by_refcat: dict[str, list[ExcelParcelRefcat]] = defaultdict(list)
    for row in excel_rows:
        rows_by_refcat[row.refcat].append(row)

    locations_by_refcat = fetch_parcela_refcat_locations(
        env,
        set(rows_by_refcat),
        progress_callback,
    )

    wrong_refcats: list[str] = []
    duplicated_refcats: list[str] = []
    missing_refcats: list[str] = []
    inconsistent_excel_refcats: list[str] = []
    comparison_lines: list[str] = []
    correct_count = 0

    sorted_refcats = sorted(rows_by_refcat)
    total_refcats = len(sorted_refcats)
    if progress_callback:
        progress_callback(f"Comparando {total_refcats} refcats del Excel contra ge_parcelas...")

    for index, refcat in enumerate(sorted_refcats, 1):
        rows = rows_by_refcat[refcat]
        expected_databases = {row.expected_database for row in rows if row.expected_database}
        actual_locations = locations_by_refcat.get(refcat, [])
        actual_databases = {location.database for location in actual_locations}
        status_parts: list[str] = []

        if len(expected_databases) > 1:
            inconsistent_excel_refcats.append(refcat)
            status_parts.append("SECTOR EXCEL INCONSISTENTE")
        if not actual_locations:
            missing_refcats.append(refcat)
            status_parts.append("NO ENCONTRADO")
        else:
            if len(actual_databases) > 1:
                duplicated_refcats.append(refcat)
                status_parts.append("DUPLICADO EN VARIAS BALSAS")
            if expected_databases and not (actual_databases & expected_databases):
                wrong_refcats.append(refcat)
                status_parts.append("BALSA INCORRECTA")
            elif expected_databases and actual_databases & expected_databases:
                correct_count += 1
                if not status_parts:
                    status_parts.append("OK")
            elif not expected_databases:
                status_parts.append("SIN BALSA ESPERADA EN EXCEL")

        comparison_line = (
            f"{index}/{total_refcats} - "
            f"{format_refcat_route(refcat, actual_databases, expected_databases, ' + '.join(status_parts) or 'SIN ESTADO')}"
        )
        comparison_lines.append(comparison_line)
        if progress_callback:
            progress_callback(comparison_line)

    lines = [
        "REFCATS EN BALSA INCORRECTA",
        f"Excel: {excel_path}",
        f"Bases consultadas: {', '.join(DATABASE_SECTORS)}",
        "",
        "COMPARACION REFCAT A REFCAT",
        *comparison_lines,
    ]

    def append_refcat_section(title: str, refcats: list[str]) -> None:
        if not refcats:
            return
        lines.extend(["", title])
        sorted_refcats = sorted(
            refcats,
            key=lambda refcat: refcat_route_sort_key(refcat, rows_by_refcat, locations_by_refcat),
        )
        for refcat in sorted_refcats:
            rows = rows_by_refcat[refcat]
            expected_databases = {row.expected_database for row in rows if row.expected_database}
            locations = locations_by_refcat.get(refcat, [])
            actual_databases = {location.database for location in locations}
            lines.append(f"  - {format_refcat_route(refcat, actual_databases, expected_databases)}")

    append_refcat_section("BALSA INCORRECTA", wrong_refcats)
    append_refcat_section("DUPLICADOS EN VARIAS BALSAS", duplicated_refcats)
    append_refcat_section("NO ENCONTRADOS EN GE_PARCELAS", missing_refcats)
    append_refcat_section("SECTOR EXCEL INCONSISTENTE", inconsistent_excel_refcats)

    if not wrong_refcats and not duplicated_refcats and not missing_refcats and not inconsistent_excel_refcats:
        lines.extend(["", "Sin incidencias de balsa en ge_parcelas."])

    if warnings:
        lines.extend(["", "AVISOS EXCEL"])
        for warning in warnings[:100]:
            lines.append(f"  - {warning}")
        if len(warnings) > 100:
            lines.append(f"  - ... y {len(warnings) - 100} avisos mas")

    lines.extend(
        [
            "",
            "RESUMEN",
            f"Refcats unicos del Excel: {len(rows_by_refcat)}",
            f"Correctos en ge_parcelas: {correct_count}",
            f"Balsa incorrecta: {len(wrong_refcats)}",
            f"Duplicados en varias balsas: {len(duplicated_refcats)}",
            f"No encontrados en ge_parcelas: {len(missing_refcats)}",
            f"Sector Excel inconsistente: {len(inconsistent_excel_refcats)}",
        ]
    )

    lines.extend(
        [
            "",
            *build_wrong_balsa_move_sql(rows_by_refcat, locations_by_refcat, wrong_refcats),
        ]
    )

    return "\n".join(lines).strip() + "\n"


def resolve_refcat_poligono(
    source: ExcelUseRow,
    poligono_refcats: set[str],
) -> tuple[str | None, str | None]:
    excel_label = build_excel_poligono_label(source)
    if source.refcat_poligono in poligono_refcats:
        return source.refcat_poligono, None
    return None, f"no existe refcat coincidente en ge_poligonoscultivo.refcatPoligono: {excel_label}"


def parent_refcat_from_excel_row(row: ExcelUseRow) -> str:
    parent_refcat = parent_refcat_from_poligono(row.refcat_poligono)
    if parent_refcat:
        return parent_refcat
    return build_excel_parent_refcat_values(row.poligono, row.parcela)


def catastro_refcat_from_excel_row(row: ExcelUseRow) -> str:
    parent_refcat = parent_refcat_from_poligono(row.refcat_poligono)
    subparcela = normalize_refcat(row.refcat_poligono)[14:] if len(normalize_refcat(row.refcat_poligono)) > 14 else ""
    if not parent_refcat:
        parent_refcat = build_excel_parent_refcat_values(row.poligono, row.parcela)
    return build_catastro_refcat(parent_refcat, subparcela or row.subparcela or None)


def report_refcat_from_excel_row(row: ExcelUseRow) -> str:
    refcat = normalize_refcat(row.refcat_poligono)
    if refcat:
        return refcat
    parent_refcat = build_excel_parent_refcat_values(row.poligono, row.parcela)
    return build_refcat_poligono(parent_refcat, row.subparcela) if parent_refcat else build_excel_poligono_label(row)


def missing_refcat_rows_by_target(not_found_rows: list[ExcelUseRow]) -> dict[str, list[ExcelUseRow]]:
    rows_by_refcat: dict[str, list[ExcelUseRow]] = defaultdict(list)
    for row in not_found_rows:
        refcat = report_refcat_from_excel_row(row)
        if refcat:
            rows_by_refcat[refcat].append(row)
    return dict(rows_by_refcat)


def fetch_missing_poligono_insert_candidates(
    env: dict[str, Any],
    not_found_rows: list[ExcelUseRow],
    progress_callback: Callable[[str], None] | None = None,
) -> list[MissingPoligonoCultivoInsert]:
    rows_by_target = missing_refcat_rows_by_target(not_found_rows)
    if not rows_by_target:
        return []

    parent_by_target = {
        target_refcat: parent_refcat_from_poligono(target_refcat)
        for target_refcat in rows_by_target
    }
    targets_by_parent: dict[str, list[str]] = defaultdict(list)
    for target_refcat, parent_refcat in parent_by_target.items():
        if parent_refcat:
            targets_by_parent[parent_refcat].append(target_refcat)
    parent_refcats = set(targets_by_parent)
    if not parent_refcats:
        return []

    parent_locations: dict[str, list[str]] = defaultdict(list)
    for database in DATABASE_SECTORS:
        if progress_callback:
            progress_callback(f"Comprobando parcelas padre sin poligono de cultivo en {database}...")
        connection = None
        temp_pem = None
        try:
            connection, temp_pem = connect_mysql(env, database)
            with connection.cursor(pymysql.cursors.SSDictCursor) as cursor:
                parent_list = sorted(parent_refcats)
                for start in range(0, len(parent_list), 800):
                    chunk = parent_list[start : start + 800]
                    placeholders = ", ".join(["%s"] * len(chunk))
                    cursor.execute(
                        f"""
                        SELECT
                            p.refCat,
                            COUNT(DISTINCT p.idParcela) AS parcelas,
                            COUNT(DISTINCT pc.refcatPoligono) AS poligonos
                        FROM {GE_PARCELAS_TABLE} p
                        LEFT JOIN {GE_POLIGONOS_CULTIVO_TABLE} pc
                          ON LEFT(pc.refcatPoligono, 14) = p.refCat
                        WHERE p.refCat IN ({placeholders})
                        GROUP BY p.refCat
                        HAVING parcelas = 1 AND poligonos = 0
                        """,
                        chunk,
                    )
                    for db_row in cursor.fetchall():
                        parent_refcat = parent_refcat_from_poligono(db_row.get("refCat"))
                        if parent_refcat:
                            parent_locations[parent_refcat].append(database)
        finally:
            close_connection(connection, temp_pem)

    candidates: list[MissingPoligonoCultivoInsert] = []
    for parent_refcat, databases in sorted(parent_locations.items()):
        if len(databases) != 1:
            continue
        database = databases[0]
        for target_refcat in sorted(targets_by_parent[parent_refcat]):
            row_numbers = tuple(sorted({row.row_number for row in rows_by_target[target_refcat]}))
            candidates.append(
                MissingPoligonoCultivoInsert(
                    database=database,
                    parent_refcat=parent_refcat,
                    target_refcat=target_refcat,
                    row_numbers=row_numbers,
                )
            )
    return candidates


def write_missing_refcats_report(
    not_found_rows: list[ExcelUseRow],
    output_dir: Path,
    missing_poligono_candidates: list[MissingPoligonoCultivoInsert] | None = None,
) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / MISSING_REFCATS_FILE_NAME

    rows_by_refcat = missing_refcat_rows_by_target(not_found_rows)
    candidates = missing_poligono_candidates or []
    candidate_by_refcat = {candidate.target_refcat: candidate for candidate in candidates}

    lines = [
        "REFCATS FALTANTES EN TODAS LAS BASES",
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "",
        f"Refcats unicos: {len(rows_by_refcat)}",
        f"Filas Excel afectadas: {len(not_found_rows)}",
        "",
    ]

    if not rows_by_refcat:
        lines.append("No hay refcats faltantes.")
    else:
        lines.append("LISTA")
        lines.extend(sorted(rows_by_refcat))
        lines.extend(["", "DETALLE"])
        for refcat in sorted(rows_by_refcat):
            rows = rows_by_refcat[refcat]
            lines.append(f"{refcat} ({len(rows)} filas)")
            for row in rows:
                details = [
                    f"fila={row.row_number}",
                    f"sector={row.sector}",
                    f"cliente={row.id_cliente}",
                ]
                if row.id_nodo:
                    details.append(f"contador={row.id_nodo}")
                if row.parcela_label:
                    details.append(f"parcela={row.parcela_label}")
                lines.append("  - " + " | ".join(details))
        lines.extend(["", "PARCELAS PADRE EXISTENTES SIN POLIGONO DE CULTIVO"])
        if not candidates:
            lines.append("No se han encontrado casos 1 ge_parcela / 0 ge_poligonoscultivo.")
        else:
            for candidate in sorted(candidates, key=lambda item: (item.database, item.parent_refcat, item.target_refcat)):
                rows_text = ", ".join(str(row_number) for row_number in candidate.row_numbers)
                lines.append(
                    f"{candidate.database}: padre={candidate.parent_refcat} -> "
                    f"poligono={candidate.target_refcat} | filas Excel: {rows_text}"
                )
        if rows_by_refcat:
            lines.extend(["", "REFCATS SIN INSERT AUTOMATICO DE POLIGONO"])
            pending = [refcat for refcat in sorted(rows_by_refcat) if refcat not in candidate_by_refcat]
            if pending:
                lines.extend(pending)
            else:
                lines.append("Todos los refcats faltantes tienen INSERT automatico propuesto.")
    output_path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return output_path


def build_missing_poligonos_insert_sql(candidates: list[MissingPoligonoCultivoInsert]) -> str:
    lines = [
        "-- INSERTS PARA CREAR ge_poligonoscultivo DESDE ge_parcelas",
        "-- Generado: " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "-- Solo se incluyen casos con 1 ge_parcela y 0 ge_poligonoscultivo para el padre.",
        "",
    ]
    if not candidates:
        lines.append("-- No hay poligonos de cultivo faltantes para generar.")
        return "\n".join(lines).rstrip() + "\n"

    lines.extend([FK_CHECKS_OFF_SQL, ""])

    columns = sql_column_list(GE_POLIGONOS_CULTIVO_COLUMNS)
    candidates_by_database: dict[str, list[MissingPoligonoCultivoInsert]] = defaultdict(list)
    for candidate in candidates:
        candidates_by_database[candidate.database].append(candidate)
    for database in sorted(candidates_by_database):
        database_candidates = sorted(
            candidates_by_database[database],
            key=lambda item: (item.parent_refcat, item.target_refcat),
        )
        lines.extend([f"-- {database}", "START TRANSACTION;", ""])
        table = q_table(database, GE_POLIGONOS_CULTIVO_TABLE)
        parcela_table = q_table(database, GE_PARCELAS_TABLE)
        for candidate in database_candidates:
            lines.extend(
                [
                    f"-- Padre {candidate.parent_refcat}; filas Excel: "
                    f"{', '.join(str(row_number) for row_number in candidate.row_numbers)}",
                    f"INSERT INTO {table} ({columns})",
                    "SELECT",
                    f"    {sql_literal(candidate.target_refcat)} AS refcatPoligono,",
                    "    COALESCE(p.`fechaAlta`, NOW()) AS fechaAlta,",
                    "    p.`geometrygood` AS geometrygood,",
                    "    p.`dimension` AS dimension,",
                    "    p.`poligono` AS poligonoCat,",
                    "    NULL AS cultivoAprovechamiento,",
                    "    NULL AS variedad,",
                    "    p.`dimension` AS superficieCatastral,",
                    "    p.`dimension` AS superficieRegadio,",
                    "    NULL AS tipoSuelo,",
                    "    NULL AS comentarios,",
                    "    NULL AS gruposGestion,",
                    "    NULL AS hidrante,",
                    "    NULL AS linea",
                    f"FROM {parcela_table} p",
                    f"WHERE p.`refCat` = {sql_literal(candidate.parent_refcat)}",
                    "  AND NOT EXISTS (",
                    f"      SELECT 1 FROM {table} pc",
                    f"      WHERE pc.`refcatPoligono` = {sql_literal(candidate.target_refcat)}",
                    "  )",
                    "LIMIT 1;",
                    "",
                ]
            )
        lines.extend(["COMMIT;", ""])
    lines.extend([FK_CHECKS_ON_SQL, ""])
    return "\n".join(lines).rstrip() + "\n"


def write_missing_poligonos_insert_sql(candidates: list[MissingPoligonoCultivoInsert], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / MISSING_POLIGONOS_SQL_FILE_NAME
    output_path.write_text(build_missing_poligonos_insert_sql(candidates), encoding="utf-8")
    return output_path


def database_has_row_refcat(row: ExcelUseRow, refcats_by_database: dict[str, set[str]], database: str) -> bool:
    if not row.refcat_poligono:
        return False
    return row.refcat_poligono in refcats_by_database.get(database, set())


def database_has_row_parent_refcat(row: ExcelUseRow, refcats_by_database: dict[str, set[str]], database: str) -> bool:
    parent_refcat = parent_refcat_from_excel_row(row)
    if not parent_refcat:
        return False
    return parent_refcat in {
        parent_refcat_from_poligono(refcat)
        for refcat in refcats_by_database.get(database, set())
    }


def fetch_existing_declarations(
    env: dict[str, Any],
    database: str,
    id_campana: int,
    keys: set[tuple[str, int, str]],
) -> dict[tuple[int, str, int, str], int]:
    if not keys:
        return {}
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        result: dict[tuple[int, str, int, str], int] = {}
        with connection.cursor() as cursor:
            for start in range(0, len(keys), 500):
                chunk = sorted(keys)[start : start + 500]
                conditions = " OR ".join(
                    ["(refcatPoligono = %s AND idCliente = %s AND COALESCE(LOWER(TRIM(idNodo)), '') = %s)"]
                    * len(chunk)
                )
                params: list[Any] = [id_campana]
                for refcat, id_cliente, id_nodo_key in chunk:
                    params.extend([refcat, id_cliente, id_nodo_key])
                cursor.execute(
                    f"""
                    SELECT idDeclaracion, idCampana, refcatPoligono, idCliente, idNodo
                    FROM {DECLARACIONES_TABLE}
                    WHERE idCampana = %s AND ({conditions})
                    """,
                    params,
                )
                for row in cursor.fetchall():
                    result[
                        (
                            int(row["idCampana"]),
                            normalize_refcat(row["refcatPoligono"]),
                            int(row["idCliente"]),
                            normalize_counter_key(row.get("idNodo")),
                        )
                    ] = int(row["idDeclaracion"])
        return result
    finally:
        close_connection(connection, temp_pem)


def fetch_next_declaration_id(env: dict[str, Any], database: str) -> int:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        with connection.cursor() as cursor:
            cursor.execute(f"SELECT COALESCE(MAX(idDeclaracion), 0) AS max_id FROM {DECLARACIONES_TABLE}")
            row = cursor.fetchone() or {}
            return int(row.get("max_id") or 0) + 1
    finally:
        close_connection(connection, temp_pem)


def fetch_existing_dec_numbers(env: dict[str, Any], database: str) -> set[int]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        with connection.cursor() as cursor:
            cursor.execute(
                f"SELECT numRegistro FROM {DECLARACIONES_TABLE} WHERE numRegistro LIKE 'DEC-%%'"
            )
            numbers: set[int] = set()
            for row in cursor.fetchall():
                value = row.get("numRegistro") or ""
                match = re.fullmatch(r"DEC-(\d+)", str(value).strip())
                if match:
                    numbers.add(int(match.group(1)))
            return numbers
    finally:
        close_connection(connection, temp_pem)


def next_available_dec_number(next_dec: int, used_numbers: set[int]) -> int:
    while next_dec in used_numbers:
        next_dec += 1
    return next_dec


def provisional_declaration_block_key(row: ResolvedUseRow) -> tuple[int, str, str]:
    return (
        row.id_cliente,
        normalize_counter_key(row.source.id_nodo),
        normalize_counter_key(row.source.nombre_linea),
    )


def assign_num_registros(
    resolved_rows: list[ResolvedUseRow],
    existing_dec_numbers: set[int],
) -> int:
    used_numbers = set(existing_dec_numbers)
    for row in resolved_rows:
        if row.source.num_registro:
            match = re.fullmatch(r"DEC-(\d+)", row.source.num_registro.strip())
            if match:
                used_numbers.add(int(match.group(1)))

    next_dec = max(existing_dec_numbers, default=0) + 1
    last_empty_key: tuple[int, str, str] | None = None
    last_empty_num_registro: str | None = None
    assigned_provisional = 0

    for row in resolved_rows:
        if row.source.num_registro:
            row.num_registro = row.source.num_registro
            last_empty_key = None
            last_empty_num_registro = None
            continue

        current_key = provisional_declaration_block_key(row)
        if current_key == last_empty_key and last_empty_num_registro:
            row.num_registro = last_empty_num_registro
            continue

        next_dec = next_available_dec_number(next_dec, used_numbers)
        used_numbers.add(next_dec)
        row.num_registro = f"DEC-{next_dec}"
        last_empty_key = current_key
        last_empty_num_registro = row.num_registro
        assigned_provisional += 1
        next_dec += 1

    return assigned_provisional


def suffixed_num_registro(base: str, index: int) -> str:
    numeric_suffix = f"{base}-{index}"
    if len(numeric_suffix) <= 10:
        return numeric_suffix
    if 1 <= index <= 26:
        alpha_suffix = f"{base}-{chr(64 + index)}"
        if len(alpha_suffix) <= 10:
            return alpha_suffix
        compact_alpha_suffix = f"{base}{chr(64 + index)}"
        if len(compact_alpha_suffix) <= 10:
            return compact_alpha_suffix
    compact_numeric_suffix = f"{base}{index}"
    if len(compact_numeric_suffix) <= 10:
        return compact_numeric_suffix
    return numeric_suffix


def apply_ambiguous_num_registro_suffixes(
    declarations: list[DeclarationImport],
    warnings: list[str],
) -> int:
    declarations_by_dec_refcat: dict[tuple[str, str], list[DeclarationImport]] = defaultdict(list)
    for declaration in declarations:
        num_registro = normalize_text(declaration.num_registro)
        if num_registro:
            declarations_by_dec_refcat[(num_registro, declaration.refcat_poligono)].append(declaration)

    suffixed_count = 0
    for (num_registro, refcat_poligono), group in sorted(declarations_by_dec_refcat.items()):
        if len(group) <= 1:
            continue
        client_ids = {declaration.id_cliente for declaration in group}
        if len(client_ids) <= 1:
            continue

        sorted_group = sorted(
            group,
            key=lambda declaration: (
                declaration.id_cliente,
                normalize_counter_key(declaration.id_nodo),
                declaration.id_declaracion,
            ),
        )
        assigned: list[str] = []
        for index, declaration in enumerate(sorted_group, 1):
            declaration.num_registro = suffixed_num_registro(num_registro, index)
            assigned.append(declaration.num_registro)
            suffixed_count += 1
        warnings.append(
            f"{num_registro} refcat {refcat_poligono}: {len(sorted_group)} declaraciones "
            "con distinto cliente; se generan numRegistro con sufijo: "
            + ", ".join(assigned)
        )

    return suffixed_count


def _wait_for_catastro_slot() -> None:
    global _last_catastro_request_time
    now = time.monotonic()
    elapsed = now - _last_catastro_request_time
    if elapsed < CATASTRO_RATE_LIMIT_DELAY:
        time.sleep(CATASTRO_RATE_LIMIT_DELAY - elapsed)
    _last_catastro_request_time = time.monotonic()


def _build_catastro_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        return ssl.create_default_context()


def _fetch_catastro_bytes(url: str, timeout: float) -> tuple[bytes | None, str | None]:
    _wait_for_catastro_slot()
    try:
        request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Declaraciones/1.0"})
        ssl_context = _build_catastro_ssl_context()
        with urllib.request.urlopen(request, timeout=timeout, context=ssl_context) as response:
            return response.read(), None
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return None, str(exc)


def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _first_child(element: ET.Element | None, tag: str) -> ET.Element | None:
    if element is None:
        return None
    for child in element:
        if _local_name(child.tag) == tag:
            return child
    return None


def _text_path(element: ET.Element | None, path: str) -> str:
    if element is None:
        return ""
    current: ET.Element | None = element
    for part in path.split("/"):
        if current is None:
            return ""
        current = _first_child(current, part)
    if current is None or current.text is None:
        return ""
    return current.text.strip()


def _clean_text(value: str) -> str:
    return " ".join(value.split()).strip()


def _format_subparcela_catastro(value: str) -> str:
    text = _clean_text(value).upper()
    if not text or text == "0":
        return "000A"
    text = text.lstrip("0")
    if not text:
        return "000A"
    if len(text) == 1 and text.isalpha():
        return f"000{text}"
    if text.isdigit():
        return text.zfill(4)
    if len(text) < 4:
        return text.rjust(4, "0")
    return text


def normalize_refcat_for_catastro(refcat: str) -> str:
    cleaned = normalize_refcat(refcat)
    if len(cleaned) <= 14:
        return cleaned
    if len(cleaned) in {18, 20}:
        return cleaned
    parent_refcat = cleaned[:14]
    subparcela = cleaned[14:]
    if parent_refcat and subparcela:
        return f"{parent_refcat}{_format_subparcela_catastro(subparcela)}"
    return cleaned


def build_catastro_refcat(parent_refcat: str, subparcela: str | None) -> str:
    parent_refcat = parent_refcat_from_poligono(parent_refcat)
    if not parent_refcat:
        return ""
    if not subparcela:
        return parent_refcat
    return f"{parent_refcat}{_format_subparcela_catastro(subparcela)}"


def catastro_query_refcat(refcat: str) -> str:
    cleaned = normalize_refcat_for_catastro(refcat)
    if len(cleaned) == 18:
        return cleaned[:14]
    return cleaned


def _parse_cultivo_from_dnprc(xml_text: str, requested_refcat: str) -> tuple[str | None, str | None]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return None, f"xml invalido: {exc}"

    errors = [
        _clean_text(_text_path(err, "des"))
        for err in root.iter()
        if _local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return None, "; ".join(errors)

    requested_refcat = normalize_refcat_for_catastro(requested_refcat)
    parent_refcat = requested_refcat[:14]
    target_refcat = requested_refcat if len(requested_refcat) == 18 else ""
    dcc_values: list[str] = []

    for bico in root.iter():
        if _local_name(bico.tag) != "bico":
            continue
        for spr in bico.iter():
            if _local_name(spr.tag) != "spr":
                continue
            sub = _format_subparcela_catastro(_text_path(spr, "cspr"))
            k_long = normalize_refcat(f"{parent_refcat}{sub}")
            k_short = normalize_refcat(f"{parent_refcat}{sub.lstrip('0') or '0'}")
            if target_refcat and target_refcat not in {k_long, k_short}:
                continue
            dspr = _first_child(spr, "dspr")
            if dspr is None:
                continue
            cultivo = _clean_text(_text_path(dspr, "dcc")).upper()
            if cultivo:
                dcc_values.append(cultivo)

    if not dcc_values:
        if target_refcat:
            return None, f"sin datos de cultivo en DNPRC para {target_refcat}"
        return None, "sin datos de cultivo en DNPRC"

    return dcc_values[0], None


def _fetch_dnprc_xml(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': catastro_query_refcat(refcat)})}"
    body, http_error = _fetch_catastro_bytes(url, timeout)
    if body is None:
        return None, http_error
    return body.decode("utf-8", errors="replace"), None


def _parent_refcat_to_dnppp_codes(parent_refcat: str) -> tuple[str, str, str, str] | None:
    ref = normalize_refcat(parent_refcat)
    if len(ref) < 14:
        return None
    cod_provincia = ref[0:2]
    cod_municipio = ref[2:5]
    poligono = ref[6:9]
    parcela = ref[9:14]
    if not (cod_provincia + cod_municipio + poligono + parcela).isdigit():
        return None
    return cod_provincia, cod_municipio, poligono, parcela


def _refcat_from_catastro_rc(rc: ET.Element | None, include_control: bool = True) -> str:
    if rc is None:
        return ""
    pc1 = _clean_text(_text_path(rc, "pc1"))
    pc2 = _clean_text(_text_path(rc, "pc2"))
    if not include_control:
        return normalize_refcat(f"{pc1}{pc2}")
    car = _clean_text(_text_path(rc, "car"))
    cc1 = _clean_text(_text_path(rc, "cc1"))
    cc2 = _clean_text(_text_path(rc, "cc2"))
    return normalize_refcat(f"{pc1}{pc2}{car}{cc1}{cc2}")


def _fetch_dnppp_candidate_refcats(parent_refcat: str, timeout: float = 12.0) -> tuple[list[str], str | None]:
    codes = _parent_refcat_to_dnppp_codes(parent_refcat)
    if codes is None:
        return [], "no se pudieron derivar codigos provincia/municipio/poligono/parcela desde refcat"

    cod_provincia, cod_municipio, poligono, parcela = codes
    params = {
        "CodigoProvincia": cod_provincia,
        "CodigoMunicipio": cod_municipio,
        "CodigoMunicipioINE": "",
        "Poligono": poligono,
        "Parcela": parcela,
    }
    url = f"{CATASTRO_DNPPP_CODIGOS_URL}?{urllib.parse.urlencode(params)}"
    body, http_error = _fetch_catastro_bytes(url, timeout)
    if body is None:
        return [], f"error HTTP en DNPPP_Codigos: {http_error}"
    xml_text = body.decode("utf-8", errors="replace")

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [], f"xml invalido DNPPP_Codigos: {exc}"

    errors = [
        _clean_text(_text_path(err, "des"))
        for err in root.iter()
        if _local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return [], "; ".join(errors)

    refs: list[str] = []
    for rcdnp in root.iter():
        if _local_name(rcdnp.tag) != "rcdnp":
            continue
        ref14 = _refcat_from_catastro_rc(_first_child(rcdnp, "rc"), include_control=False)
        if ref14:
            refs.append(ref14)

    for bico in root.iter():
        if _local_name(bico.tag) != "bico":
            continue
        idbi = _first_child(_first_child(bico, "bi"), "idbi")
        ref20 = _refcat_from_catastro_rc(_first_child(idbi, "rc"), include_control=True)
        if ref20:
            refs.append(ref20)

    refs = list(dict.fromkeys(refs))
    if not refs:
        return [], "DNPPP_Codigos sin referencias candidatas"
    return refs, None


def fetch_cultivo_from_catastro(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    requested_refcat = normalize_refcat_for_catastro(refcat)
    parent_refcat = requested_refcat[:14]

    xml_text, primary_http_error = _fetch_dnprc_xml(requested_refcat, timeout=timeout)
    if xml_text is not None:
        cultivo, parse_error = _parse_cultivo_from_dnprc(xml_text, requested_refcat)
        if cultivo:
            return cultivo, None
        primary_error = parse_error or "DNPRC sin datos de cultivo"
    else:
        primary_error = primary_http_error or "DNPRC sin respuesta"

    candidate_refs, dnppp_error = _fetch_dnppp_candidate_refcats(parent_refcat, timeout=timeout)
    if not candidate_refs:
        return None, f"{primary_error} | fallback DNPPP_Codigos: {dnppp_error or 'sin candidatos'}"

    for candidate_ref in candidate_refs:
        xml_candidate, http_error = _fetch_dnprc_xml(candidate_ref, timeout=timeout)
        if xml_candidate is None:
            continue
        cultivo, _parse_error = _parse_cultivo_from_dnprc(xml_candidate, requested_refcat)
        if cultivo:
            return cultivo, None

    return None, f"{primary_error} | fallback DNPPP_Codigos sin cultivo ({len(candidate_refs)} candidatos)"


def is_improductivo_cultivo(cultivo: str | None) -> bool:
    if not cultivo:
        return False
    return cultivo.lower().strip() in CATASTRO_IMPRODUCTIVO_VALUES


def append_refcats_to_ignore_file(ignore_path: Path, refcats: set[str]) -> int:
    if not refcats:
        return 0

    existing: set[str] = set()
    needs_newline = False
    if ignore_path.is_file():
        content = ignore_path.read_text(encoding="utf-8")
        for line in content.splitlines():
            value = line.split("#", 1)[0].strip()
            if value:
                existing.add(internal_refcat_from_catastro_refcat(value))
        if content and not content.endswith("\n"):
            needs_newline = True

    normalized_refcats = {internal_refcat_from_catastro_refcat(refcat) for refcat in refcats}
    new_refcats = {refcat for refcat in normalized_refcats if refcat and refcat not in existing}
    if not new_refcats:
        return 0

    ignore_path.parent.mkdir(parents=True, exist_ok=True)
    with ignore_path.open("a", encoding="utf-8") as handle:
        if needs_newline:
            handle.write("\n")
        for refcat in sorted(new_refcats):
            handle.write(f"{refcat}\n")
            handle.flush()

    return len(new_refcats)


def check_and_mark_improductivos(
    parent_refcats: set[str],
    ignore_path: Path | None,
) -> tuple[set[str], list[str]]:
    if not parent_refcats or ignore_path is None:
        return set(), []

    improductivos: set[str] = set()
    warnings: list[str] = []

    for parent_refcat in sorted(parent_refcats):
        cultivo, error = fetch_cultivo_from_catastro(parent_refcat)
        if error:
            warnings.append(f"Catastro {parent_refcat}: {error}")
            continue
        if is_improductivo_cultivo(cultivo):
            improductivos.add(parent_refcat)

    if improductivos:
        added = append_refcats_to_ignore_file(ignore_path, improductivos)
        if added:
            warnings.append(f"Añadidos {added} refcats improductivos a {ignore_path.name}")

    return improductivos, warnings


def route_rows_by_database(
    rows: list[ExcelUseRow],
    databases: list[str],
    refcats_by_database: dict[str, set[str]],
    report_other_database_rows: bool = True,
) -> tuple[dict[str, list[ExcelUseRow]], list[ExcelUseRow], list[str]]:
    rows_by_database: dict[str, list[ExcelUseRow]] = defaultdict(list)
    not_found_rows: list[ExcelUseRow] = []
    warnings: list[str] = []
    selected_databases = set(databases)
    other_databases = [database for database in DATABASE_SECTORS if database not in selected_databases]
    skipped_other_database_rows = 0
    parent_refcats_by_database = {
        database: {parent_refcat_from_poligono(refcat) for refcat in refcats}
        for database, refcats in refcats_by_database.items()
    }

    for row in rows:
        if not row.refcat_poligono:
            not_found_rows.append(row)
            candidate_refcat = report_refcat_from_excel_row(row)
            detail = f" Refcat candidato: {candidate_refcat}." if candidate_refcat else ""
            warnings.append(
                f"Fila {row.row_number}: columna refcat vacia en Excel; "
                f"no se compara con ge_poligonoscultivo.refcatPoligono.{detail}"
            )
            continue

        matching_databases = [
            database
            for database in databases
            if parent_refcat_from_excel_row(row) in parent_refcats_by_database.get(database, set())
        ]

        if not matching_databases:
            matching_other_databases = [
                database
                for database in other_databases
                if parent_refcat_from_excel_row(row) in parent_refcats_by_database.get(database, set())
            ]
            if matching_other_databases:
                skipped_other_database_rows += 1
                if report_other_database_rows:
                    warnings.append(
                        f"Fila {row.row_number}: saltada porque {build_excel_poligono_label(row)} "
                        f"esta en otra base no seleccionada: {', '.join(matching_other_databases)}."
                    )
                continue

            not_found_rows.append(row)
            warnings.append(
                f"Fila {row.row_number}: parcela padre no encontrada en ge_poligonoscultivo de ninguna base "
                f"para {parent_refcat_from_excel_row(row) or build_excel_poligono_label(row)}."
            )
            continue

        excel_database = sector_database(row.sector)
        if excel_database in matching_databases:
            chosen_database = excel_database
        elif len(matching_databases) == 1:
            chosen_database = matching_databases[0]
        else:
            warnings.append(
                f"Fila {row.row_number}: refcat encontrado en varias bases seleccionadas "
                f"para {build_excel_poligono_label(row)}: {', '.join(matching_databases)}. "
                f"Sector Excel apunta a {excel_database or 'sin balsa'}."
            )
            continue

        rows_by_database[chosen_database].append(row)

    if skipped_other_database_rows:
        warnings.append(f"Filas saltadas por estar en otra base no seleccionada: {skipped_other_database_rows}.")

    return dict(rows_by_database), not_found_rows, warnings


def route_rows_by_database_progressive(
    env: dict[str, Any],
    rows: list[ExcelUseRow],
    databases: list[str],
    report_other_database_rows: bool = True,
    progress_callback: Callable[[str], None] | None = None,
) -> tuple[dict[str, list[ExcelUseRow]], list[ExcelUseRow], list[str]]:
    rows_by_database: dict[str, list[ExcelUseRow]] = defaultdict(list)
    not_found_rows: list[ExcelUseRow] = []
    warnings: list[str] = []
    candidate_databases: dict[int, list[str]] = defaultdict(list)
    pending_indices: list[int] = []

    for index, row in enumerate(rows):
        if not row.refcat_poligono:
            not_found_rows.append(row)
            candidate_refcat = report_refcat_from_excel_row(row)
            detail = f" Refcat candidato: {candidate_refcat}." if candidate_refcat else ""
            warnings.append(
                f"Fila {row.row_number}: columna refcat vacia en Excel; "
                f"no se compara con ge_poligonoscultivo.refcatPoligono.{detail}"
            )
            continue
        pending_indices.append(index)

    for database in databases:
        if progress_callback:
            progress_callback(f"Comprobando refcats en {database}...")
        poligono_refcats = fetch_poligono_refcats(env, database, progress_callback)
        parent_refcats = {parent_refcat_from_poligono(refcat) for refcat in poligono_refcats}
        for index in pending_indices:
            row = rows[index]
            if parent_refcat_from_excel_row(row) in parent_refcats:
                candidate_databases[index].append(database)
        del poligono_refcats

    no_selected_match_indices: list[int] = []
    for index in pending_indices:
        row = rows[index]
        matching_databases = candidate_databases.get(index, [])
        if not matching_databases:
            no_selected_match_indices.append(index)
            continue

        excel_database = sector_database(row.sector)
        if excel_database in matching_databases:
            chosen_database = excel_database
        elif len(matching_databases) == 1:
            chosen_database = matching_databases[0]
        else:
            warnings.append(
                f"Fila {row.row_number}: refcat encontrado en varias bases seleccionadas "
                f"para {build_excel_poligono_label(row)}: {', '.join(matching_databases)}. "
                f"Sector Excel apunta a {excel_database or 'sin balsa'}."
            )
            continue

        rows_by_database[chosen_database].append(row)

    selected_databases = set(databases)
    other_databases = [database for database in DATABASE_SECTORS if database not in selected_databases]
    other_matches: dict[int, list[str]] = defaultdict(list)
    if no_selected_match_indices and other_databases:
        for database in other_databases:
            if progress_callback:
                progress_callback(f"Comprobando refcats en otra base {database}...")
            poligono_refcats = fetch_poligono_refcats(env, database, progress_callback)
            parent_refcats = {parent_refcat_from_poligono(refcat) for refcat in poligono_refcats}
            for index in no_selected_match_indices:
                row = rows[index]
                if parent_refcat_from_excel_row(row) in parent_refcats:
                    other_matches[index].append(database)
            del poligono_refcats

    skipped_other_database_rows = 0
    for index in no_selected_match_indices:
        row = rows[index]
        matching_other_databases = other_matches.get(index, [])
        if matching_other_databases:
            skipped_other_database_rows += 1
            if report_other_database_rows:
                warnings.append(
                    f"Fila {row.row_number}: saltada porque {build_excel_poligono_label(row)} "
                    f"esta en otra base no seleccionada: {', '.join(matching_other_databases)}."
                )
            continue

        not_found_rows.append(row)
        warnings.append(
            f"Fila {row.row_number}: parcela padre no encontrada en ge_poligonoscultivo de ninguna base "
            f"para {parent_refcat_from_excel_row(row) or build_excel_poligono_label(row)}."
        )

    if skipped_other_database_rows:
        warnings.append(f"Filas saltadas por estar en otra base no seleccionada: {skipped_other_database_rows}.")

    return dict(rows_by_database), not_found_rows, warnings


def areas_match_practically(left: float, right: float) -> bool:
    diff = abs(left - right)
    if diff <= AREA_MATCH_ABS_TOLERANCE:
        return True
    reference = max(abs(left), abs(right), 1.0)
    return diff / reference <= AREA_MATCH_REL_TOLERANCE


def _rounded_distribution(total: float, weights: list[float]) -> list[float]:
    if not weights:
        return []
    weight_total = sum(weights)
    if weight_total <= 0:
        weights = [1.0] * len(weights)
        weight_total = float(len(weights))

    values: list[float] = []
    accumulated = 0.0
    for weight in weights[:-1]:
        value = round(total * weight / weight_total, 4)
        values.append(value)
        accumulated = round(accumulated + value, 4)
    values.append(round(total - accumulated, 4))
    return values


def expand_validated_rows_by_poligonos(
    validated_rows: list[ValidatedUseRow],
    poligonos_by_parent: dict[str, list[PoligonoCultivoTarget]],
    warnings: list[str],
) -> tuple[list[ResolvedUseRow], int]:
    rows_by_parent_client: dict[tuple[str, int], list[ValidatedUseRow]] = defaultdict(list)
    for row in validated_rows:
        rows_by_parent_client[(row.parent_refcat, row.id_cliente)].append(row)

    resolved_rows: list[ResolvedUseRow] = []
    ignored_rows = 0

    for (parent_refcat, id_cliente), group_rows in sorted(rows_by_parent_client.items()):
        poligonos = poligonos_by_parent.get(parent_refcat, [])
        if not poligonos:
            ignored_rows += len(group_rows)
            row_numbers = _short_row_list(row.source.row_number for row in group_rows)
            warnings.append(
                f"Filas {row_numbers}: parcela padre {parent_refcat} sin poligonos de cultivo en BBDD."
            )
            continue

        total_excel_area = round(sum(row.source.area for row in group_rows), 4)
        if total_excel_area <= 0:
            ignored_rows += len(group_rows)
            row_numbers = _short_row_list(row.source.row_number for row in group_rows)
            warnings.append(f"Filas {row_numbers}: area total declarada 0 para {parent_refcat}.")
            continue

        dimensions = [max(poligono.dimension, 0.0) for poligono in poligonos]
        total_poligono_area = round(sum(dimensions), 4)
        if total_poligono_area <= 0:
            dimensions = [1.0] * len(poligonos)
            total_poligono_area = float(len(poligonos))
            warnings.append(
                f"{parent_refcat}: poligonos sin dimension; reparto equivalente entre {len(poligonos)} poligonos."
            )

        target_total = total_poligono_area if areas_match_practically(total_excel_area, total_poligono_area) else total_excel_area
        child_totals = _rounded_distribution(target_total, dimensions)

        if len(poligonos) > 1:
            mode = "dimension oficial" if target_total == total_poligono_area else "area declarada Excel"
            warnings.append(
                f"{parent_refcat} cliente {id_cliente}: repartida en {len(poligonos)} poligonos "
                f"({mode}); Excel={total_excel_area:.4f}, poligonos={total_poligono_area:.4f}."
            )

        source_weights = [row.source.area for row in group_rows]
        for poligono, child_total in zip(poligonos, child_totals, strict=False):
            use_areas = _rounded_distribution(child_total, source_weights)
            for validated, use_area in zip(group_rows, use_areas, strict=False):
                if use_area <= 0:
                    continue
                resolved_rows.append(
                    ResolvedUseRow(
                        source=validated.source,
                        refcat_poligono=poligono.refcat_poligono,
                        id_cliente=validated.id_cliente,
                        id_cultivo=validated.id_cultivo,
                        id_riego=validated.id_riego,
                        area=use_area,
                    )
                )

    return resolved_rows, ignored_rows


def count_excel_declarations(source_rows: Iterable[ExcelUseRow]) -> int:
    keys = {
        (
            row.database,
            parent_refcat_from_excel_row(row) or build_excel_poligono_label(row),
            row.id_cliente,
            normalize_counter_key(row.id_nodo),
        )
        for row in source_rows
    }
    return len(keys)


def build_database_plan(
    env: dict[str, Any],
    database: str,
    source_rows: list[ExcelUseRow],
    id_campana: int,
    client_resolutions: dict[tuple[int, str], ClientResolution],
    ambiguous_client_dnis: set[str],
    cultivo_rows: list[dict[str, Any]],
    riego_lookup: dict[str, int],
    poligono_refcats: set[str] | None = None,
    only_missing_declarations: bool = False,
    skip_missing_clients: bool = False,
    progress_callback: Callable[[str], None] | None = None,
) -> DatabasePlan:
    warnings: list[str] = []
    stats = {
        "excel_rows": len(source_rows),
        "excel_declarations": count_excel_declarations(source_rows),
        "resolved_rows": 0,
        "ignored_rows": 0,
        "declarations": 0,
        "uses": 0,
        "existing_replaced": 0,
        "existing_skipped": 0,
        "new_declarations": 0,
        "client_dni_fallbacks": 0,
        "missing_client_rows_skipped": 0,
        "provisional_num_registros": 0,
        "suffixed_num_registros": 0,
        "excel_rows_with_insert": 0,
    }

    validated_rows: list[ValidatedUseRow] = []
    missing_clients: set[int] = set()
    fallback_clients: set[tuple[int, str, int]] = set()
    num_registro_conflicts: set[tuple[int, str, str, str]] = set()
    missing_riegos: set[str] = set()
    missing_cultivos: set[tuple[str, str]] = set()
    fallback_riegos: set[tuple[str, int]] = set()
    fallback_cultivos: set[tuple[str, str, int]] = set()
    default_cultivo_id = resolve_default_cultivo_id(cultivo_rows)
    default_riego_id = resolve_default_riego_id(riego_lookup)

    for source in source_rows:
        row_errors: list[str] = []
        client_resolution = client_resolutions.get((source.id_cliente, source.dni))
        if client_resolution is None:
            missing_clients.add(source.id_cliente)
            client_name = source.client_name or "sin nombre de arrendatario"
            if skip_missing_clients:
                stats["ignored_rows"] += 1
                stats["missing_client_rows_skipped"] += 1
                warnings.append(
                    f"Fila {source.row_number}: cliente {source.id_cliente} ({client_name}) no existe "
                    "en aw_clientes; declaración omitida por Saltar clientes faltantes."
                )
                continue
            warnings.append(
                f"Fila {source.row_number}: cliente {source.id_cliente} ({client_name}) no existe "
                "en aw_clientes; revisa o crea el cliente antes de ejecutar las declaraciones."
            )
            effective_client_id = source.id_cliente
        elif client_resolution.used_dni_fallback:
            fallback_clients.add((source.id_cliente, source.dni, client_resolution.resolved_id))
            stats["client_dni_fallbacks"] += 1
            effective_client_id = client_resolution.resolved_id
        else:
            effective_client_id = client_resolution.resolved_id

        parent_refcat = parent_refcat_from_excel_row(source)
        if not parent_refcat:
            row_errors.append(f"no se pudo derivar parcela padre desde refcat: {build_excel_poligono_label(source)}")

        id_riego = riego_lookup.get(normalize_riego_key(source.tipo_riego))
        if id_riego is None:
            if default_riego_id is None:
                missing_riegos.add(source.tipo_riego)
                row_errors.append(f"riego no encontrado: {source.tipo_riego!r}")
            else:
                id_riego = default_riego_id
                fallback_riegos.add((source.tipo_riego, int(default_riego_id)))

        id_cultivo = resolve_cultivo_id(cultivo_rows, source.variedad, source.cultivo)
        if id_cultivo is None:
            if default_cultivo_id is None:
                missing_cultivos.add((source.variedad, source.cultivo))
                row_errors.append(f"cultivo no encontrado: variedad={source.variedad!r}, cultivo={source.cultivo!r}")
            else:
                id_cultivo = default_cultivo_id
                fallback_cultivos.add((source.variedad, source.cultivo, int(default_cultivo_id)))

        if row_errors:
            stats["ignored_rows"] += 1
            warnings.append(f"Fila {source.row_number}: " + "; ".join(row_errors))
            continue

        validated_rows.append(
            ValidatedUseRow(
                source=source,
                parent_refcat=parent_refcat,
                id_cliente=effective_client_id,
                id_cultivo=int(id_cultivo),
                id_riego=int(id_riego),
            )
        )

    parent_refcats = {row.parent_refcat for row in validated_rows}

    if progress_callback:
        progress_callback(f"{database}: consultando ge_poligonoscultivo...")
    poligonos_by_parent = fetch_poligonos_by_parent(env, database, parent_refcats)
    resolved_rows, expanded_ignored_rows = expand_validated_rows_by_poligonos(
        validated_rows,
        poligonos_by_parent,
        warnings,
    )
    stats["ignored_rows"] += expanded_ignored_rows
    stats["resolved_rows"] = len(resolved_rows)
    if progress_callback:
        progress_callback(f"{database}: consultando declaraciones y codigos DEC existentes...")
    existing_dec_numbers = fetch_existing_dec_numbers(env, database)
    stats["provisional_num_registros"] = assign_num_registros(resolved_rows, existing_dec_numbers)

    existing_keys = {
        (row.refcat_poligono, row.id_cliente, normalize_counter_key(row.source.id_nodo))
        for row in resolved_rows
    }
    if progress_callback:
        progress_callback(f"{database}: comprobando declaraciones que se reemplazaran...")
    existing = fetch_existing_declarations(env, database, id_campana, existing_keys)
    next_id = fetch_next_declaration_id(env, database)

    declarations_by_key: dict[tuple[int, str, int, str], DeclarationImport] = {}
    skipped_existing_keys: set[tuple[int, str, int, str]] = set()
    for resolved in resolved_rows:
        source = resolved.source
        key = (
            id_campana,
            resolved.refcat_poligono,
            resolved.id_cliente,
            normalize_counter_key(source.id_nodo),
        )
        declaration = declarations_by_key.get(key)
        if declaration is None:
            existing_id = existing.get(key)
            if existing_id is not None:
                if only_missing_declarations:
                    if key not in skipped_existing_keys:
                        skipped_existing_keys.add(key)
                        stats["existing_skipped"] += 1
                    continue
                id_declaracion = existing_id
                stats["existing_replaced"] += 1
            else:
                id_declaracion = next_id
                next_id += 1
                stats["new_declarations"] += 1
            declaration = DeclarationImport(
                id_declaracion=id_declaracion,
                refcat_poligono=resolved.refcat_poligono,
                id_campana=id_campana,
                id_cliente=resolved.id_cliente,
                estado=source.estado,
                id_nodo=source.id_nodo,
                num_registro=resolved.num_registro,
            )
            declarations_by_key[key] = declaration

        declaration.area_declarada = round(declaration.area_declarada + resolved.area, 4)
        if declaration.id_nodo is None:
            declaration.id_nodo = source.id_nodo
        if declaration.estado != source.estado:
            declaration.estado = DEFAULT_ESTADO_PRESENTADO
        if declaration.num_registro != resolved.num_registro:
            num_registro_conflicts.add(
                (
                    declaration.id_declaracion,
                    resolved.refcat_poligono,
                    declaration.num_registro or "",
                    resolved.num_registro,
                )
            )
        declaration.source_rows.append(source.row_number)
        declaration.usos.append(resolved)

    if progress_callback:
        progress_callback(f"{database}: construyendo declaraciones e INSERT de usos...")
    declarations = sorted(declarations_by_key.values(), key=lambda item: item.id_declaracion)
    stats["suffixed_num_registros"] = apply_ambiguous_num_registro_suffixes(declarations, warnings)
    existing_ids_to_replace = sorted(
        declaration.id_declaracion
        for declaration in declarations
        if declaration.id_declaracion in set(existing.values())
    )
    stats["declarations"] = len(declarations)
    stats["uses"] = sum(len(declaration.usos) for declaration in declarations)
    stats["excel_rows_with_insert"] = len(
        {
            use.source.row_number
            for declaration in declarations
            for use in declaration.usos
        }
    )

    if only_missing_declarations and stats["existing_skipped"]:
        warnings.append(
            "Declaraciones existentes omitidas por modo declaraciones faltantes: "
            f"{stats['existing_skipped']}."
        )
    if stats["missing_client_rows_skipped"]:
        warnings.append(
            "Filas omitidas por Saltar clientes faltantes: "
            f"{stats['missing_client_rows_skipped']}."
        )

    if missing_clients:
        warnings.append("Clientes no encontrados: " + ", ".join(str(item) for item in sorted(missing_clients)[:50]))
    if fallback_clients:
        sample = ", ".join(
            f"{requested} -> {resolved} (DNI/NIF {dni})"
            for requested, dni, resolved in sorted(fallback_clients)[:50]
        )
        warnings.append("Clientes resueltos por DNI/NIF: " + sample)
    if num_registro_conflicts:
        sample = ", ".join(
            f"idDeclaracion {id_declaracion} {refcat}: {kept} / {ignored}"
            for id_declaracion, refcat, kept, ignored in sorted(num_registro_conflicts)[:20]
        )
        warnings.append("Declaraciones con codigos de plan distintos en sus usos; se conserva el primero: " + sample)
    if missing_riegos:
        warnings.append("Tipos de riego no encontrados: " + ", ".join(sorted(missing_riegos)))
    if fallback_riegos:
        sample = ", ".join(
            f"{tipo_riego} -> idRiego {id_riego}"
            for tipo_riego, id_riego in sorted(fallback_riegos)[:50]
        )
        warnings.append("Tipos de riego sin coincidencia directa, importados con riego por defecto: " + sample)
    if missing_cultivos:
        sample = ", ".join(f"{variedad}/{cultivo}" for variedad, cultivo in sorted(missing_cultivos)[:50])
        warnings.append("Cultivos no encontrados o ambiguos: " + sample)
    if fallback_cultivos:
        sample = ", ".join(
            f"{variedad}/{cultivo} -> idCultivo {id_cultivo}"
            for variedad, cultivo, id_cultivo in sorted(fallback_cultivos)[:50]
        )
        warnings.append("Cultivos sin coincidencia directa, importados con cultivo por defecto: " + sample)

    return DatabasePlan(
        database=database,
        id_campana=id_campana,
        declarations=declarations,
        existing_ids_to_replace=existing_ids_to_replace,
        warnings=warnings,
        stats=stats,
    )


def build_plan_sql(plan: DatabasePlan, include_warnings: bool = True) -> str:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        f"-- Generado: {now}",
        f"-- Base de datos: {plan.database}",
        f"-- Campana: {plan.id_campana}",
        f"-- Declaraciones Excel: {plan.stats.get('excel_declarations', 0)}",
        f"-- Declaraciones generadas: {len(plan.declarations)}",
        f"-- Declaraciones existentes omitidas: {plan.stats.get('existing_skipped', 0)}",
        f"-- Usos: {sum(len(declaration.usos) for declaration in plan.declarations)}",
        f"-- Codigos DEC con sufijo: {plan.stats.get('suffixed_num_registros', 0)}",
    ]

    if not plan.declarations and not plan.existing_ids_to_replace:
        lines.append("-- No hay declaraciones para insertar.")
        if include_warnings and plan.warnings:
            lines.append("-- Avisos:")
            lines.extend(f"-- {warning}" for warning in plan.warnings)
        return "\n".join(lines)

    lines.extend([FK_CHECKS_OFF_SQL, "START TRANSACTION;", ""])

    if plan.existing_ids_to_replace:
        ids = ", ".join(str(item) for item in plan.existing_ids_to_replace)
        lines.extend(
            [
                "-- Reemplazo exacto de declaraciones existentes para la misma campana/refcat/cliente.",
                f"DELETE FROM {q_table(plan.database, USOS_TABLE)} WHERE idDeclaracion IN ({ids});",
                f"DELETE FROM {q_table(plan.database, DECLARACIONES_TABLE)} WHERE idDeclaracion IN ({ids});",
                "",
            ]
        )

    declaration_columns = [
        "idDeclaracion",
        "refcatPoligono",
        "idCampana",
        "idCliente",
        "estado",
        "areaDeclarada",
        "idNodo",
        "observaciones",
        "numRegistro",
    ]
    declaration_rows: list[list[Any]] = []
    for declaration in plan.declarations:
        declaration_rows.append(
            [
                declaration.id_declaracion,
                declaration.refcat_poligono,
                declaration.id_campana,
                declaration.id_cliente,
                declaration.estado,
                declaration.area_declarada,
                declaration.id_nodo,
                None,
                declaration.num_registro,
            ]
        )

    declaration_sql = sql_values_insert(
        q_table(plan.database, DECLARACIONES_TABLE),
        declaration_columns,
        declaration_rows,
    )
    if declaration_sql:
        lines.extend([declaration_sql, ""])

    use_columns = ["idDeclaracion", "idCultivo", "idRiego", "area"]
    use_rows: list[list[Any]] = []
    for declaration in plan.declarations:
        for use in declaration.usos:
            use_rows.append([declaration.id_declaracion, use.id_cultivo, use.id_riego, use.area])
    use_sql = sql_values_insert(q_table(plan.database, USOS_TABLE), use_columns, use_rows)
    if use_sql:
        lines.extend([use_sql, ""])

    lines.extend(["COMMIT;", FK_CHECKS_ON_SQL, ""])
    if include_warnings and plan.warnings:
        lines.append("-- Avisos:")
        lines.extend(f"-- {warning}" for warning in plan.warnings)
    return "\n".join(lines)


def build_arrendamientos_from_plans(
    plans: list[DatabasePlan],
    fecha_inicio: date,
    fecha_fin: date,
) -> tuple[list[ArrendamientoImport], list[str]]:
    warnings: list[str] = []
    grouped: dict[tuple[str, str], ArrendamientoImport] = {}
    metadata_by_key: dict[tuple[str, str], dict[str, set[Any]]] = defaultdict(
        lambda: {
            "propietarios": set(),
            "arrendatarios": set(),
            "nodos": set(),
            "declaraciones": set(),
        }
    )

    for plan in plans:
        for declaration in plan.declarations:
            id_arrendamiento = normalize_text(declaration.num_registro)
            if not id_arrendamiento:
                warnings.append(
                    f"idDeclaracion {declaration.id_declaracion}: sin numRegistro; no se genera arrendamiento."
                )
                continue
            if len(id_arrendamiento) > 10:
                warnings.append(
                    f"idArrendamiento {id_arrendamiento} supera varchar(10); revisar antes de ejecutar."
                )

            lease_uses = [
                use
                for use in declaration.usos
                if use.source.id_propietario is not None and use.source.id_propietario != use.id_cliente
            ]
            if not lease_uses:
                continue

            first_use = lease_uses[0]
            first_source = first_use.source
            id_nodo = declaration.id_nodo or first_source.id_nodo or ""
            if id_nodo and len(id_nodo) > 11:
                warnings.append(
                    f"idArrendamiento {id_arrendamiento}: idNodo {id_nodo!r} supera varchar(11)."
                )
            lease_key = (id_arrendamiento, declaration.refcat_poligono)
            arrendamiento = grouped.get(lease_key)
            if arrendamiento is None:
                arrendamiento = ArrendamientoImport(
                    id_arrendamiento=id_arrendamiento,
                    refcat_poligono=declaration.refcat_poligono,
                    id_propietario=int(first_source.id_propietario),
                    id_arrendatario=int(first_use.id_cliente),
                    fecha_inicio=fecha_inicio,
                    fecha_fin=fecha_fin,
                    area=0.0,
                    id_nodo=id_nodo,
                )
                grouped[lease_key] = arrendamiento

            metadata = metadata_by_key[lease_key]
            for use in lease_uses:
                metadata["propietarios"].add(use.source.id_propietario)
                metadata["arrendatarios"].add(use.id_cliente)
                metadata["nodos"].add(normalize_counter_key(use.source.id_nodo))
                metadata["declaraciones"].add(declaration.id_declaracion)
                arrendamiento.area = round(arrendamiento.area + use.area, 4)
                arrendamiento.source_rows.append(use.source.row_number)

            arrendamiento.source_declarations.append(declaration.id_declaracion)
            arrendamiento.source_refcats.append(declaration.refcat_poligono)

    for (id_arrendamiento, refcat_poligono), metadata in sorted(metadata_by_key.items()):
        if len(metadata["propietarios"]) > 1:
            warnings.append(
                f"idArrendamiento {id_arrendamiento} refcat {refcat_poligono}: "
                "varios propietarios en declaraciones asociadas: "
                + ", ".join(str(item) for item in sorted(metadata["propietarios"]))
            )
        if len(metadata["arrendatarios"]) > 1:
            warnings.append(
                f"idArrendamiento {id_arrendamiento} refcat {refcat_poligono}: "
                "varios arrendatarios en declaraciones asociadas: "
                + ", ".join(str(item) for item in sorted(metadata["arrendatarios"]))
            )
        if len(metadata["nodos"]) > 1:
            warnings.append(
                f"idArrendamiento {id_arrendamiento} refcat {refcat_poligono}: "
                "varios nodos/contadores en declaraciones asociadas."
            )

    return sorted(grouped.values(), key=lambda item: (item.id_arrendamiento, item.refcat_poligono)), warnings


def build_arrendamientos_sql(arrendamientos: list[ArrendamientoImport]) -> str:
    columns = [
        "idArrendamiento",
        "refcatPoligono",
        "idPropietario",
        "idArrendatario",
        "fechaInicio",
        "fechaFin",
        "area",
        "idNodo",
    ]
    rows: list[list[Any]] = []
    for arrendamiento in arrendamientos:
        rows.append(
            [
                arrendamiento.id_arrendamiento,
                arrendamiento.refcat_poligono,
                arrendamiento.id_propietario,
                arrendamiento.id_arrendatario,
                arrendamiento.fecha_inicio,
                arrendamiento.fecha_fin,
                arrendamiento.area,
                arrendamiento.id_nodo,
            ]
        )
    return sql_values_insert(q_table(CENTRAL_DB, ARRENDAMIENTOS_TABLE), columns, rows)


def build_arrendamientos_text(plans: list[DatabasePlan], fecha_inicio: date, fecha_fin: date) -> str:
    arrendamientos, warnings = build_arrendamientos_from_plans(plans, fecha_inicio, fecha_fin)
    total_area = round(sum(item.area for item in arrendamientos), 4)
    lines = [
        "-- INSERTs generados para hidrasmart_is.aw_arrendamientos",
        f"-- Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"-- Fechas: {fecha_inicio.isoformat()} a {fecha_fin.isoformat()}",
        "-- idArrendamiento = numRegistro DEC-* de aw_declaracionescultivos.",
        "-- Agrupacion: un registro por idArrendamiento/numRegistro + refcatPoligono.",
        "-- Area: suma de los usos de declaraciones arrendadas asociadas al mismo DEC-* y poligono.",
        f"-- Arrendamientos: {len(arrendamientos)}",
        f"-- Area total: {total_area:.4f}",
        "",
    ]
    if warnings:
        lines.append("-- Avisos:")
        lines.extend(f"-- - {warning}" for warning in warnings)
        lines.append("")
    sql = build_arrendamientos_sql(arrendamientos)
    if sql:
        lines.extend([FK_CHECKS_OFF_SQL, "START TRANSACTION;", sql, "COMMIT;", FK_CHECKS_ON_SQL])
    else:
        lines.append("-- No hay arrendamientos para insertar.")
    return "\n".join(lines).strip() + "\n"


def write_arrendamientos_output(text: str, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / ARRENDAMIENTOS_SQL_FILE_NAME
    output_path.write_text(text, encoding="utf-8")
    return output_path


def write_plan_outputs(plan: DatabasePlan, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"importar_declaraciones_{plan.database}.sql"
    output_path.write_text(build_plan_sql(plan), encoding="utf-8")
    return output_path


def iter_chunks(items: list[Any], size: int) -> Iterable[list[Any]]:
    for start in range(0, len(items), size):
        yield items[start : start + size]


def execute_plan(
    env: dict[str, Any],
    plan: DatabasePlan,
    progress_callback: Callable[[str], None] | None = None,
) -> None:
    connection = None
    temp_pem = None
    fk_checks_disabled = False
    try:
        connection, temp_pem = connect_mysql(env, plan.database, autocommit=False)
        with connection.cursor() as cursor:
            cursor.execute(FK_CHECKS_OFF_SQL)
            fk_checks_disabled = True
            if plan.existing_ids_to_replace:
                for ids_chunk in iter_chunks(plan.existing_ids_to_replace, MYSQL_EXECUTE_BATCH_SIZE):
                    placeholders = ", ".join(["%s"] * len(ids_chunk))
                    cursor.execute(
                        f"DELETE FROM {USOS_TABLE} WHERE idDeclaracion IN ({placeholders})",
                        ids_chunk,
                    )
                    cursor.execute(
                        f"DELETE FROM {DECLARACIONES_TABLE} WHERE idDeclaracion IN ({placeholders})",
                        ids_chunk,
                    )
                    if progress_callback:
                        progress_callback(f"{plan.database}: reemplazadas {len(ids_chunk)} declaraciones existentes...")

            declaration_sql = f"""
            INSERT INTO {DECLARACIONES_TABLE}
                (idDeclaracion, refcatPoligono, idCampana, idCliente, estado,
                 areaDeclarada, idNodo, observaciones, numRegistro)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """
            inserted_declarations = 0
            total_declarations = len(plan.declarations)
            for declaration_chunk in iter_chunks(plan.declarations, MYSQL_EXECUTE_BATCH_SIZE):
                declaration_rows = [
                    (
                        declaration.id_declaracion,
                        declaration.refcat_poligono,
                        declaration.id_campana,
                        declaration.id_cliente,
                        declaration.estado,
                        declaration.area_declarada,
                        declaration.id_nodo,
                        None,
                        declaration.num_registro,
                    )
                    for declaration in declaration_chunk
                ]
                cursor.executemany(declaration_sql, declaration_rows)
                inserted_declarations += len(declaration_rows)
                if progress_callback:
                    progress_callback(
                        f"{plan.database}: insertadas {inserted_declarations}/{total_declarations} declaraciones..."
                    )

            use_sql = f"""
            INSERT INTO {USOS_TABLE} (idDeclaracion, idCultivo, idRiego, area)
            VALUES (%s, %s, %s, %s)
            """
            total_uses = sum(len(declaration.usos) for declaration in plan.declarations)
            inserted_uses = 0
            use_chunk: list[tuple[int, int, int, float]] = []
            for declaration in plan.declarations:
                for use in declaration.usos:
                    use_chunk.append((declaration.id_declaracion, use.id_cultivo, use.id_riego, use.area))
                    if len(use_chunk) >= MYSQL_EXECUTE_BATCH_SIZE:
                        cursor.executemany(use_sql, use_chunk)
                        inserted_uses += len(use_chunk)
                        use_chunk.clear()
                        if progress_callback:
                            progress_callback(f"{plan.database}: insertados {inserted_uses}/{total_uses} usos...")
            if use_chunk:
                cursor.executemany(use_sql, use_chunk)
                inserted_uses += len(use_chunk)
                if progress_callback:
                    progress_callback(f"{plan.database}: insertados {inserted_uses}/{total_uses} usos...")
        connection.commit()
        with connection.cursor() as cursor:
            cursor.execute(FK_CHECKS_ON_SQL)
            fk_checks_disabled = False
        if progress_callback:
            progress_callback(f"{plan.database}: commit completado.")
    except Exception:
        if connection is not None:
            connection.rollback()
            if fk_checks_disabled:
                try:
                    with connection.cursor() as cursor:
                        cursor.execute(FK_CHECKS_ON_SQL)
                except Exception:
                    pass
        raise
    finally:
        close_connection(connection, temp_pem)


def build_all_plans(
    env: dict[str, Any],
    excel_path: Path,
    databases: list[str],
    id_campana: int | None,
    estado_presentado: str,
    estado_no_presentado: str,
    ignored_refcats: set[str],
    client_column: str | None = DEFAULT_CLIENT_COLUMN,
    custom_column_mapping: dict[str, Any] | None = None,
    report_other_database_rows: bool = True,
    require_existing_counters: bool = False,
    only_missing_declarations: bool = False,
    skip_missing_clients: bool = False,
    progress_callback: Callable[[str], None] | None = None,
) -> tuple[list[DatabasePlan], list[ExcelUseRow], list[str]]:
    if progress_callback:
        progress_callback("Leyendo Excel...")
    excel_rows, excel_warnings = load_excel_rows(
        excel_path,
        estado_presentado,
        estado_no_presentado,
        ignored_refcats,
        client_column,
        custom_column_mapping,
    )
    if require_existing_counters:
        excel_warnings.append(
            "La opcion Solo contadores existentes esta desactivada: "
            "se importan todos los contadores/hidrantes definidos en el Excel."
        )
    if progress_callback:
        progress_callback("Buscando campana activa...")
    campaign = fetch_active_campaign(env, id_campana)
    rows_by_database, not_found_rows, route_warnings = route_rows_by_database_progressive(
        env,
        excel_rows,
        databases,
        report_other_database_rows,
        progress_callback,
    )
    excel_warnings.extend(route_warnings)

    all_rows = [row for rows in rows_by_database.values() for row in rows]
    if progress_callback:
        progress_callback("Cargando clientes, cultivos y riegos...")
    client_resolutions, ambiguous_client_dnis = fetch_client_resolutions(env, all_rows)
    cultivo_rows = fetch_cultivo_lookup(env)
    riego_lookup = fetch_riego_lookup(env)

    plans: list[DatabasePlan] = []
    for database in databases:
        if progress_callback:
            progress_callback(f"Preparando plan de {database}...")
        rows = rows_by_database.get(database, [])
        if not rows:
            plans.append(
                DatabasePlan(
                    database=database,
                    id_campana=campaign,
                    declarations=[],
                    existing_ids_to_replace=[],
                    warnings=[f"No hay filas del Excel para {database}."],
                    stats={
                        "excel_rows": 0,
                        "excel_declarations": 0,
                        "resolved_rows": 0,
                        "ignored_rows": 0,
                        "declarations": 0,
                        "uses": 0,
                        "existing_replaced": 0,
                        "existing_skipped": 0,
                        "new_declarations": 0,
                        "client_dni_fallbacks": 0,
                        "missing_client_rows_skipped": 0,
                        "provisional_num_registros": 0,
                        "suffixed_num_registros": 0,
                        "excel_rows_with_insert": 0,
                    },
                )
            )
            continue
        plans.append(
            build_database_plan(
                env,
                database,
                rows,
                campaign,
                client_resolutions,
                ambiguous_client_dnis,
                cultivo_rows,
                riego_lookup,
                only_missing_declarations=only_missing_declarations,
                skip_missing_clients=skip_missing_clients,
                progress_callback=progress_callback,
            )
        )
    return plans, not_found_rows, excel_warnings


def print_summary(plans: list[DatabasePlan], excel_warnings: list[str], output_paths: list[Path], executed: bool) -> None:
    if excel_warnings:
        print(f"Avisos globales Excel: {len(excel_warnings)}")
        for warning in excel_warnings:
            print(f"  - {warning}")

    total_excel_declarations = sum(plan.stats.get("excel_declarations", 0) for plan in plans)
    total_generated_declarations = sum(plan.stats.get("declarations", 0) for plan in plans)
    total_excel_rows_with_insert = sum(plan.stats.get("excel_rows_with_insert", 0) for plan in plans)
    print(
        f"Total declaraciones: Excel={total_excel_declarations}, "
        f"generadas={total_generated_declarations}, "
        f"registros_excel_con_insert={total_excel_rows_with_insert}"
    )

    for plan in plans:
        print(
            f"{plan.database}: filas={plan.stats.get('excel_rows', 0)}, "
            f"declaraciones_excel={plan.stats.get('excel_declarations', 0)}, "
            f"resueltas={plan.stats.get('resolved_rows', 0)}, "
            f"ignoradas={plan.stats.get('ignored_rows', 0)}, "
            f"registros_excel_con_insert={plan.stats.get('excel_rows_with_insert', 0)}, "
            f"declaraciones_generadas={plan.stats.get('declarations', 0)}, "
            f"usos={plan.stats.get('uses', 0)}, "
            f"reemplazos={plan.stats.get('existing_replaced', 0)}, "
            f"existentes_omitidas={plan.stats.get('existing_skipped', 0)}, "
            f"nuevas={plan.stats.get('new_declarations', 0)}, "
            f"clientes_por_dni={plan.stats.get('client_dni_fallbacks', 0)}, "
            f"clientes_faltantes_omitidos={plan.stats.get('missing_client_rows_skipped', 0)}, "
            f"codigos_provisionales={plan.stats.get('provisional_num_registros', 0)}, "
            f"codigos_con_sufijo={plan.stats.get('suffixed_num_registros', 0)}, "
            f"avisos={len(plan.warnings)}"
        )
        for warning in plan.warnings:
            print(f"  - {warning}")

    for path in output_paths:
        print(f"SQL generado: {path}")
    if executed:
        print("Importacion ejecutada correctamente.")
    else:
        print("No se ha ejecutado en BBDD. Revisa el SQL o usa --execute.")


def build_summary_lines(plans: list[DatabasePlan], excel_warnings: list[str]) -> list[str]:
    lines: list[str] = []
    total_excel_declarations = sum(plan.stats.get("excel_declarations", 0) for plan in plans)
    total_generated_declarations = sum(plan.stats.get("declarations", 0) for plan in plans)
    total_excel_rows_with_insert = sum(plan.stats.get("excel_rows_with_insert", 0) for plan in plans)
    lines.append(
        f"Total declaraciones: Excel={total_excel_declarations}, "
        f"generadas={total_generated_declarations}, "
        f"registros_excel_con_insert={total_excel_rows_with_insert}"
    )
    lines.append("")

    if excel_warnings:
        lines.append(f"Avisos globales Excel: {len(excel_warnings)}")
        for warning in excel_warnings:
            lines.append(f"  - {warning}")
        lines.append("")

    for plan in plans:
        lines.append(
            f"{plan.database}: filas={plan.stats.get('excel_rows', 0)}, "
            f"declaraciones_excel={plan.stats.get('excel_declarations', 0)}, "
            f"resueltas={plan.stats.get('resolved_rows', 0)}, "
            f"ignoradas={plan.stats.get('ignored_rows', 0)}, "
            f"registros_excel_con_insert={plan.stats.get('excel_rows_with_insert', 0)}, "
            f"declaraciones_generadas={plan.stats.get('declarations', 0)}, "
            f"usos={plan.stats.get('uses', 0)}, "
            f"reemplazos={plan.stats.get('existing_replaced', 0)}, "
            f"existentes_omitidas={plan.stats.get('existing_skipped', 0)}, "
            f"nuevas={plan.stats.get('new_declarations', 0)}, "
            f"clientes_por_dni={plan.stats.get('client_dni_fallbacks', 0)}, "
            f"clientes_faltantes_omitidos={plan.stats.get('missing_client_rows_skipped', 0)}, "
            f"codigos_provisionales={plan.stats.get('provisional_num_registros', 0)}, "
            f"codigos_con_sufijo={plan.stats.get('suffixed_num_registros', 0)}, "
            f"avisos={len(plan.warnings)}"
        )
        for warning in plan.warnings:
            lines.append(f"  - {warning}")
        lines.append("")
    return lines


def build_gui_summary_text(plans: list[DatabasePlan], excel_warnings: list[str]) -> str:
    total_excel_rows = sum(plan.stats.get("excel_rows", 0) for plan in plans)
    total_excel_declarations = sum(plan.stats.get("excel_declarations", 0) for plan in plans)
    total_resolved_rows = sum(plan.stats.get("resolved_rows", 0) for plan in plans)
    total_ignored_rows = sum(plan.stats.get("ignored_rows", 0) for plan in plans)
    total_excel_rows_with_insert = sum(plan.stats.get("excel_rows_with_insert", 0) for plan in plans)
    total_declarations = sum(plan.stats.get("declarations", 0) for plan in plans)
    total_uses = sum(plan.stats.get("uses", 0) for plan in plans)
    total_replacements = sum(plan.stats.get("existing_replaced", 0) for plan in plans)
    total_existing_skipped = sum(plan.stats.get("existing_skipped", 0) for plan in plans)
    total_new = sum(plan.stats.get("new_declarations", 0) for plan in plans)
    total_client_dni_fallbacks = sum(plan.stats.get("client_dni_fallbacks", 0) for plan in plans)
    total_missing_client_rows_skipped = sum(
        plan.stats.get("missing_client_rows_skipped", 0) for plan in plans
    )
    total_provisional_num_registros = sum(plan.stats.get("provisional_num_registros", 0) for plan in plans)
    total_suffixed_num_registros = sum(plan.stats.get("suffixed_num_registros", 0) for plan in plans)
    total_warnings = len(excel_warnings) + sum(len(plan.warnings) for plan in plans)

    lines = [
        "RESUMEN DE GENERACION",
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "",
        f"Filas Excel procesadas: {total_excel_rows}",
        f"Declaraciones Excel: {total_excel_declarations}",
        f"Declaraciones generadas: {total_declarations}",
        f"Registros Excel con INSERT: {total_excel_rows_with_insert}",
        f"Filas resueltas: {total_resolved_rows}",
        f"Filas ignoradas: {total_ignored_rows}",
        f"Usos: {total_uses}",
        f"Reemplazos: {total_replacements}",
        f"Existentes omitidas: {total_existing_skipped}",
        f"Nuevas: {total_new}",
        f"Clientes por DNI/NIF: {total_client_dni_fallbacks}",
        f"Filas omitidas por clientes faltantes: {total_missing_client_rows_skipped}",
        f"Codigos provisionales: {total_provisional_num_registros}",
        f"Codigos con sufijo: {total_suffixed_num_registros}",
        f"Avisos: {total_warnings}",
        "",
    ]

    for plan in plans:
        lines.append(
            f"{plan.database}: filas={plan.stats.get('excel_rows', 0)}, "
            f"declaraciones_excel={plan.stats.get('excel_declarations', 0)}, "
            f"resueltas={plan.stats.get('resolved_rows', 0)}, "
            f"ignoradas={plan.stats.get('ignored_rows', 0)}, "
            f"registros_excel_con_insert={plan.stats.get('excel_rows_with_insert', 0)}, "
            f"declaraciones_generadas={plan.stats.get('declarations', 0)}, "
            f"usos={plan.stats.get('uses', 0)}, "
            f"reemplazos={plan.stats.get('existing_replaced', 0)}, "
            f"existentes_omitidas={plan.stats.get('existing_skipped', 0)}, "
            f"nuevas={plan.stats.get('new_declarations', 0)}, "
            f"clientes_por_dni={plan.stats.get('client_dni_fallbacks', 0)}, "
            f"clientes_faltantes_omitidos={plan.stats.get('missing_client_rows_skipped', 0)}, "
            f"codigos_provisionales={plan.stats.get('provisional_num_registros', 0)}, "
            f"codigos_con_sufijo={plan.stats.get('suffixed_num_registros', 0)}, "
            f"avisos={len(plan.warnings)}"
        )
    return "\n".join(lines).strip() + "\n"


def build_gui_warnings_text(plans: list[DatabasePlan], excel_warnings: list[str]) -> str:
    lines: list[str] = ["AVISOS", ""]
    has_warnings = False

    if excel_warnings:
        has_warnings = True
        lines.append(f"Avisos globales Excel: {len(excel_warnings)}")
        lines.extend(f"  - {warning}" for warning in excel_warnings)
        lines.append("")

    for plan in plans:
        if not plan.warnings:
            continue
        has_warnings = True
        lines.append(f"{plan.database}: {len(plan.warnings)} avisos")
        lines.extend(f"  - {warning}" for warning in plan.warnings)
        lines.append("")

    if not has_warnings:
        lines.append("Sin avisos.")
    return "\n".join(lines).strip() + "\n"


def warning_describes_missing_declaration(warning: str) -> bool:
    normalized = normalize_text(warning).casefold()
    if "cliente" in normalized and "se insertara" in normalized:
        return False
    markers = (
        "ignorada",
        "ignorado",
        "omitida",
        "omitidas",
        "no se genera",
        "no encontrada",
        "no encontrado",
        "sin poligonos",
        "area total declarada 0",
        "no se pudo derivar",
        "riego no encontrado",
        "cultivo no encontrado",
    )
    return any(marker in normalized for marker in markers)


def warning_row_numbers(warning: str) -> set[int]:
    rows = {int(match) for match in re.findall(r"\bFila\s+(\d+)", warning, flags=re.IGNORECASE)}
    for match in re.findall(r"\bFilas\s+([0-9][0-9,\s]*)", warning, flags=re.IGNORECASE):
        rows.update(int(item) for item in re.findall(r"\d+", match))
    return rows


def build_gui_missing_declarations_text(
    plans: list[DatabasePlan],
    not_found_rows: list[ExcelUseRow],
    excel_warnings: list[str],
) -> str:
    generated_rows = {
        use.source.row_number
        for plan in plans
        for declaration in plan.declarations
        for use in declaration.usos
    }
    issues_by_row: dict[int, list[str]] = defaultdict(list)
    row_details: dict[int, str] = {}
    general_issues: list[str] = []

    for row in not_found_rows:
        refcat = report_refcat_from_excel_row(row)
        details = [
            f"refcat={refcat}",
            f"sector={row.sector}",
            f"cliente={row.id_cliente}",
        ]
        if row.id_nodo:
            details.append(f"contador={row.id_nodo}")
        if row.parcela_label:
            details.append(f"parcela={row.parcela_label}")
        row_details[row.row_number] = " | ".join(details)
        issues_by_row[row.row_number].append(
            "Parcela padre no encontrada en ge_poligonoscultivo de ninguna base seleccionada/consultada."
        )

    warning_sources: list[tuple[str, str]] = [("Excel", warning) for warning in excel_warnings]
    for plan in plans:
        warning_sources.extend((plan.database, warning) for warning in plan.warnings)

    for source, warning in warning_sources:
        if not warning_describes_missing_declaration(warning):
            continue
        rows = warning_row_numbers(warning)
        text = f"{source}: {warning}"
        if rows:
            for row_number in rows:
                issues_by_row[row_number].append(text)
        else:
            general_issues.append(text)

    missing_rows = sorted(row for row in issues_by_row if row not in generated_rows or row in {item.row_number for item in not_found_rows})
    total_ignored_rows = sum(plan.stats.get("ignored_rows", 0) for plan in plans)

    lines = [
        "DECLARACIONES FALTANTES",
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "",
        f"Registros Excel con INSERT: {len(generated_rows)}",
        f"Filas con motivo de falta: {len(missing_rows)}",
        f"Filas ignoradas en planes: {total_ignored_rows}",
        f"Refcats sin destino: {len(missing_refcat_rows_by_target(not_found_rows))}",
        "",
    ]

    if missing_rows:
        lines.append("DETALLE POR FILA")
        for row_number in missing_rows:
            suffix = f" | {row_details[row_number]}" if row_number in row_details else ""
            lines.append(f"Fila {row_number}{suffix}")
            for issue in dict.fromkeys(issues_by_row[row_number]):
                lines.append(f"  - {issue}")
        lines.append("")

    if general_issues:
        lines.append("MOTIVOS GENERALES SIN FILA CONCRETA")
        for issue in dict.fromkeys(general_issues):
            lines.append(f"  - {issue}")
        lines.append("")

    if not missing_rows and not general_issues:
        lines.append("No hay declaraciones faltantes detectadas.")

    return "\n".join(lines).strip() + "\n"


def append_gui_warnings_section(warnings_text: str, section_text: str) -> str:
    base = warnings_text.strip()
    if base == "AVISOS\n\nSin avisos.":
        base = "AVISOS"
    return base + "\n\n" + section_text.strip() + "\n"


def build_gui_missing_clients_text(plans: list[DatabasePlan]) -> str:
    lines: list[str] = ["CLIENTES FALTANTES", ""]
    missing_clients_by_database = collect_missing_clients_by_database(plans)

    for plan in plans:
        clients = missing_clients_by_database.get(plan.database, {})
        if not clients:
            continue
        total_rows = sum(len(item["rows"]) for item in clients.values())
        lines.append(f"{plan.database}: {len(clients)} clientes faltantes ({total_rows} filas)")
        for client_id, item in sorted(clients.items()):
            rows = sorted(item["rows"])
            rows_text = ", ".join(str(row) for row in rows[:20])
            if len(rows) > 20:
                rows_text += f", ... (+{len(rows) - 20})"
            names_text = " | ".join(sorted(item["names"]))
            if not names_text:
                names_text = " | ".join(sorted(item["reasons"])) or "sin nombre de arrendatario"
            lines.append(f"  - cliente {client_id}: {len(rows)} filas ({rows_text}) - {names_text}")
        lines.append("")

    if not missing_clients_by_database:
        lines.append("Sin clientes faltantes.")
    return "\n".join(lines).strip() + "\n"


def collect_missing_clients_by_database(plans: list[DatabasePlan]) -> dict[str, dict[int, dict[str, Any]]]:
    missing_clients_by_database: dict[str, dict[int, dict[str, Any]]] = {}
    for plan in plans:
        clients: dict[int, dict[str, Any]] = {}
        for warning in plan.warnings:
            if (
                "cliente " not in warning
                or "no existe" not in warning
                or "ambiguo" in warning
                or "repetid" in warning
            ):
                continue
            match = re.search(
                r"Fila\s+(\d+):\s+cliente\s+(\d+)(?:\s+\((.*?)\))?\s+no existe(?:\s+y\s+(.+))?",
                warning,
            )
            if not match:
                continue
            row_number = int(match.group(1))
            client_id = int(match.group(2))
            client_name = (match.group(3) or "").strip()
            fallback_reason = (match.group(4) or "").strip()
            item = clients.setdefault(client_id, {"rows": [], "names": set(), "reasons": set()})
            item["rows"].append(row_number)
            if client_name:
                item["names"].add(client_name)
            elif fallback_reason:
                item["reasons"].add(fallback_reason)
        if clients:
            missing_clients_by_database[plan.database] = clients
    return missing_clients_by_database


def build_missing_clients_statement_warning(plans: list[DatabasePlan]) -> str:
    missing_clients_by_database = collect_missing_clients_by_database(plans)
    if not missing_clients_by_database:
        return ""

    omitted_rows = sum(plan.stats.get("missing_client_rows_skipped", 0) for plan in plans)
    if omitted_rows:
        lines = [
            "-- AVISO: se omitieron declaraciones asignadas a clientes que no existen en hidrasmart_is.aw_clientes.",
            "-- La opción Saltar clientes faltantes está activa; esas filas no generan INSERT.",
        ]
    else:
        lines = [
            "-- AVISO: hay clientes usados por las declaraciones que no existen en hidrasmart_is.aw_clientes.",
            "-- Revisa o crea esos clientes antes de ejecutar para evitar declaraciones con idCliente inexistente.",
        ]
    for database, clients in missing_clients_by_database.items():
        ids = ", ".join(str(client_id) for client_id in sorted(clients))
        total_rows = sum(len(item["rows"]) for item in clients.values())
        lines.append(f"-- {database}: {len(clients)} clientes faltantes ({total_rows} filas): {ids}")
    lines.append("")
    return "\n".join(lines)


def write_missing_clients_report(plans: list[DatabasePlan], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / MISSING_CLIENTS_FILE_NAME
    output_path.write_text(build_gui_missing_clients_text(plans), encoding="utf-8")
    return output_path


def build_gui_statements_text(plans: list[DatabasePlan]) -> str:
    lines: list[str] = []
    missing_clients_warning = build_missing_clients_statement_warning(plans)
    if missing_clients_warning:
        lines.append(missing_clients_warning)
    for plan in plans:
        lines.extend(
            [
                "-- ============================================================",
                f"-- {plan.database}",
                "-- ============================================================",
                build_plan_sql(plan, include_warnings=False),
                "",
            ]
        )
    return "\n".join(lines).strip() + "\n"


def build_combined_sql_text(plans: list[DatabasePlan], excel_warnings: list[str]) -> str:
    lines = [
        "-- RESUMEN DE GENERACION",
        "-- " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    ]
    summary = build_summary_lines(plans, excel_warnings)
    if summary:
        lines.extend("-- " + line if line else "--" for line in summary)
    lines.append("")

    for plan in plans:
        lines.extend(
            [
                "",
                "-- ============================================================",
                f"-- {plan.database}",
                "-- ============================================================",
                build_plan_sql(plan),
            ]
        )
    return "\n".join(lines).strip() + "\n"


class DeclaracionesImportApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Importar declaraciones de cultivo")
        self.root.geometry("1280x820")
        self.current_env: dict[str, Any] | None = None
        self.current_plans: list[DatabasePlan] = []
        self.current_excel_warnings: list[str] = []
        self.current_not_found_rows: list[ExcelUseRow] = []
        self.current_missing_poligono_candidates: list[MissingPoligonoCultivoInsert] = []
        self.current_arrendamientos_sql: str = ""
        self.output_texts: dict[str, scrolledtext.ScrolledText] = {}
        self.output_frames: dict[str, ttk.Frame] = {}
        self.wrong_balsa_queue: queue.Queue[tuple[str, Any]] | None = None
        self.worker_running = False

        self.excel_var = tk.StringVar(value=str(default_excel_path()))
        self.env_var = tk.StringVar(value=str(resolve_env_file_safe()))
        self.ignore_file_var = tk.StringVar(value=str(default_ignore_path()))
        self.client_column_var = tk.StringVar(value=DEFAULT_CLIENT_COLUMN)
        self.column_mapping_vars: dict[str, tk.StringVar] = {
            key: tk.StringVar(value="")
            for key in DEFAULT_EXCEL_COLUMN_MAPPING
        }
        self.column_mapping_combos: dict[str, ttk.Combobox] = {}
        self.excel_column_values: tuple[str, ...] = ()
        self.settings_window: tk.Toplevel | None = None
        self.column_mapping_window: tk.Toplevel | None = None
        self.campana_var = tk.StringVar(value="")
        self.estado_presentado_var = tk.StringVar(value=DEFAULT_ESTADO_PRESENTADO)
        self.estado_no_presentado_var = tk.StringVar(value=DEFAULT_ESTADO_NO_PRESENTADO)
        self.report_other_database_rows_var = tk.BooleanVar(value=True)
        self.only_existing_counters_var = tk.BooleanVar(value=False)
        self.only_missing_declarations_var = tk.BooleanVar(value=False)
        self.skip_missing_clients_var = tk.BooleanVar(value=False)
        self.output_dir_var = tk.StringVar(value=str(default_output_dir()))
        self.status_var = tk.StringVar(value="Listo.")
        self.inserted_excel_rows_var = tk.StringVar(value="Registros Excel con INSERT: -")
        self.search_var = tk.StringVar(value="")
        self.search_status_var = tk.StringVar(value="")
        self.search_matches: list[tuple[scrolledtext.ScrolledText, str, str]] = []
        self.search_match_index = -1
        self.database_vars = {
            database: tk.BooleanVar(value=True)
            for database in DATABASE_SECTORS
        }

        self._build_ui()
        self.refresh_excel_columns(show_errors=False)

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        actions = ttk.Frame(self.root, padding=(10, 10, 10, 6))
        actions.grid(row=0, column=0, sticky="ew")
        ttk.Button(actions, text="Ajustes", command=self.open_settings_modal).grid(
            row=0, column=0, padx=(0, 8)
        )
        ttk.Button(actions, text="Generar INSERT", command=self.generate_sql).grid(row=0, column=1, padx=(0, 8))
        ttk.Button(actions, text="Guardar SQL", command=self.save_sql).grid(row=0, column=2, padx=(0, 8))
        ttk.Button(actions, text="Ejecutar en BBDD", command=self.execute_current_plan).grid(row=0, column=3, padx=(0, 8))
        ttk.Button(
            actions,
            text="Detectar balsas incorrectas",
            command=self.detect_wrong_balsas,
        ).grid(row=0, column=4, padx=(0, 8))
        ttk.Button(actions, text="Limpiar", command=self.clear_text).grid(row=0, column=5, padx=(0, 8))
        ttk.Label(actions, textvariable=self.inserted_excel_rows_var).grid(row=0, column=6, sticky="w", padx=(12, 0))
        ttk.Label(actions, textvariable=self.status_var).grid(row=0, column=7, sticky="w", padx=(12, 0))
        actions.columnconfigure(7, weight=1)

        text_frame = ttk.Frame(self.root, padding=(10, 0, 10, 10))
        text_frame.grid(row=1, column=0, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(1, weight=1)
        search_frame = ttk.Frame(text_frame)
        search_frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        search_frame.columnconfigure(1, weight=1)
        ttk.Label(search_frame, text="Buscar").grid(row=0, column=0, sticky="w", padx=(0, 6))
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        search_entry.grid(row=0, column=1, sticky="ew")
        search_entry.bind("<Return>", lambda _event: self.search_next())
        search_entry.bind("<Shift-Return>", lambda _event: self.search_previous())
        self.search_var.trace_add("write", lambda *_args: self.refresh_search_highlights())
        ttk.Button(search_frame, text="Anterior", command=self.search_previous).grid(row=0, column=2, padx=(8, 0))
        ttk.Button(search_frame, text="Siguiente", command=self.search_next).grid(row=0, column=3, padx=(6, 0))
        ttk.Button(search_frame, text="Limpiar", command=self.clear_search).grid(row=0, column=4, padx=(6, 0))
        ttk.Label(search_frame, textvariable=self.search_status_var).grid(row=0, column=5, sticky="w", padx=(10, 0))
        self.output_notebook = ttk.Notebook(text_frame)
        self.output_notebook.grid(row=1, column=0, sticky="nsew")
        self.output_notebook.bind("<<NotebookTabChanged>>", lambda _event: self.refresh_search_highlights())
        self.summary_text = self._add_output_tab("Resumen")
        self.warnings_text = self._add_output_tab("Avisos")
        self.missing_declarations_text = self._add_output_tab("Declaraciones faltantes")
        self.missing_clients_text = self._add_output_tab("Clientes faltantes")
        self.arrendamientos_text = self._add_output_tab("Arrendamientos")
        self.wrong_balsa_text = self._add_output_tab("Balsas incorrectas")
        self.sql_text = self._add_output_tab("Sentencias")

    def open_settings_modal(self) -> None:
        if self.settings_window is not None and self.settings_window.winfo_exists():
            self.settings_window.lift()
            self.settings_window.focus_force()
            return

        parent = self.root.winfo_toplevel()
        window = tk.Toplevel(parent)
        self.settings_window = window
        window.title("Ajustes - Importar declaraciones")
        window.transient(parent)
        window.grab_set()
        window.resizable(True, True)
        window.columnconfigure(0, weight=1)
        window.rowconfigure(0, weight=1)

        content = ttk.Frame(window, padding=12)
        content.grid(row=0, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)

        paths = ttk.LabelFrame(content, text="Archivos y salida", padding=8)
        paths.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        paths.columnconfigure(1, weight=1)
        self._build_settings_path_row(paths, 0, "Excel", self.excel_var, self.choose_excel)
        self._build_settings_path_row(paths, 1, ".env", self.env_var, self.choose_env)
        self._build_settings_path_row(paths, 2, "Ignorar", self.ignore_file_var, self.choose_ignore_file)
        self._build_settings_path_row(paths, 3, "Carpeta de salida", self.output_dir_var, self.choose_output_dir)

        options = ttk.LabelFrame(content, text="Opciones de importación", padding=8)
        options.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        for index, database in enumerate(DATABASE_SECTORS):
            label = database.replace("hidrasmart_is_", "")
            ttk.Checkbutton(options, text=label, variable=self.database_vars[database]).grid(
                row=0, column=index, sticky="w", padx=(0, 14)
            )
        ttk.Label(options, text="Campaña").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=(8, 0))
        ttk.Entry(options, textvariable=self.campana_var, width=10).grid(row=1, column=1, sticky="w", pady=(8, 0))
        ttk.Label(options, text="SI").grid(row=1, column=2, sticky="w", padx=(16, 6), pady=(8, 0))
        ttk.Entry(options, textvariable=self.estado_presentado_var, width=16).grid(row=1, column=3, sticky="w", pady=(8, 0))
        ttk.Label(options, text="NO").grid(row=1, column=4, sticky="w", padx=(16, 6), pady=(8, 0))
        ttk.Entry(options, textvariable=self.estado_no_presentado_var, width=16).grid(row=1, column=5, sticky="w", pady=(8, 0))
        ttk.Label(options, text="Columna usuario").grid(row=1, column=6, sticky="w", padx=(16, 6), pady=(8, 0))
        ttk.Entry(options, textvariable=self.client_column_var, width=28).grid(row=1, column=7, sticky="ew", pady=(8, 0))
        options.columnconfigure(7, weight=1)
        ttk.Checkbutton(
            options,
            text="incluir parcelas de otras bases de datos",
            variable=self.report_other_database_rows_var,
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Checkbutton(
            options,
            text="Solo contadores existentes (desactivado)",
            variable=self.only_existing_counters_var,
            state="disabled",
        ).grid(row=2, column=4, columnspan=4, sticky="w", padx=(16, 0), pady=(8, 0))
        ttk.Checkbutton(
            options,
            text="declaraciones faltantes",
            variable=self.only_missing_declarations_var,
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 0))
        ttk.Checkbutton(
            options,
            text="Saltar clientes faltantes",
            variable=self.skip_missing_clients_var,
        ).grid(row=3, column=4, columnspan=4, sticky="w", padx=(16, 0), pady=(6, 0))

        buttons = ttk.Frame(content)
        buttons.grid(row=2, column=0, sticky="ew")
        buttons.columnconfigure(0, weight=1)
        ttk.Button(buttons, text="Mapeo", command=self.open_column_mapping_modal).grid(row=0, column=1, sticky="e", padx=(0, 8))
        ttk.Button(buttons, text="Cerrar", command=self.close_settings_modal).grid(row=0, column=2, sticky="e")

        window.protocol("WM_DELETE_WINDOW", self.close_settings_modal)
        window.bind("<Escape>", lambda _event: self.close_settings_modal())
        window.update_idletasks()
        parent_x = parent.winfo_rootx()
        parent_y = parent.winfo_rooty()
        window.geometry(f"1060x470+{parent_x + 60}+{parent_y + 45}")
        window.focus_force()

    def _build_settings_path_row(
        self,
        parent: ttk.LabelFrame,
        row: int,
        label: str,
        variable: tk.StringVar,
        command: Callable[[], None],
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=3)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", pady=3)
        ttk.Button(parent, text="Buscar", command=command).grid(row=row, column=2, padx=(8, 0), pady=3)

    def close_settings_modal(self) -> None:
        mapping_window = self.column_mapping_window
        self.column_mapping_window = None
        self.column_mapping_combos = {}
        if mapping_window is not None and mapping_window.winfo_exists():
            try:
                mapping_window.grab_release()
            except tk.TclError:
                pass
            mapping_window.destroy()

        window = self.settings_window
        self.settings_window = None
        if window is not None and window.winfo_exists():
            try:
                window.grab_release()
            except tk.TclError:
                pass
            window.destroy()

    def open_column_mapping_modal(self) -> None:
        if self.column_mapping_window is not None and self.column_mapping_window.winfo_exists():
            self.column_mapping_window.lift()
            self.column_mapping_window.focus_force()
            return

        parent = self.settings_window if self.settings_window is not None else self.root.winfo_toplevel()
        window = tk.Toplevel(parent)
        self.column_mapping_window = window
        window.title("Mapeo columnas")
        window.transient(parent)
        window.grab_set()
        window.resizable(True, False)
        window.columnconfigure(0, weight=1)

        frame = ttk.Frame(window, padding=10)
        frame.grid(row=0, column=0, sticky="nsew")
        self.column_mapping_combos = {}
        self._build_column_mapping_ui(frame)
        self.refresh_excel_columns(show_errors=False)

        buttons = ttk.Frame(window, padding=(10, 0, 10, 10))
        buttons.grid(row=1, column=0, sticky="ew")
        buttons.columnconfigure(0, weight=1)
        ttk.Button(buttons, text="Cerrar", command=self.close_column_mapping_modal).grid(row=0, column=1, sticky="e")

        window.protocol("WM_DELETE_WINDOW", self.close_column_mapping_modal)
        window.bind("<Escape>", lambda _event: self.close_column_mapping_modal())
        window.update_idletasks()
        parent_x = parent.winfo_rootx()
        parent_y = parent.winfo_rooty()
        window.geometry(f"1060x430+{parent_x + 80}+{parent_y + 80}")
        window.focus_force()

    def close_column_mapping_modal(self) -> None:
        window = self.column_mapping_window
        self.column_mapping_window = None
        self.column_mapping_combos = {}
        if window is not None and window.winfo_exists():
            try:
                window.grab_release()
            except tk.TclError:
                pass
            window.destroy()
        if self.settings_window is not None and self.settings_window.winfo_exists():
            self.settings_window.grab_set()
            self.settings_window.focus_force()

    def _build_column_mapping_ui(self, parent: ttk.Frame) -> None:
        for column in range(6):
            parent.columnconfigure(column, weight=1 if column % 2 == 1 else 0)

        items = list(DEFAULT_EXCEL_COLUMN_MAPPING)
        rows_per_block = math.ceil(len(items) / 3)
        for index, key in enumerate(items):
            block = index // rows_per_block
            row = index % rows_per_block
            label_column = block * 2
            combo_column = label_column + 1
            label = EXCEL_COLUMN_MAPPING_LABELS.get(key, key)
            ttk.Label(parent, text=label).grid(
                row=row,
                column=label_column,
                sticky="w",
                padx=(8 if label_column else 6, 4),
                pady=2,
            )
            combo = ttk.Combobox(
                parent,
                textvariable=self.column_mapping_vars[key],
                state="readonly",
                width=24,
            )
            combo.grid(row=row, column=combo_column, sticky="ew", padx=(0, 8), pady=2)
            self.column_mapping_combos[key] = combo

        ttk.Button(parent, text="Recargar columnas", command=self.refresh_excel_columns).grid(
            row=rows_per_block,
            column=0,
            columnspan=2,
            sticky="w",
            padx=6,
            pady=(6, 0),
        )

    def refresh_excel_columns(self, show_errors: bool = True) -> None:
        try:
            excel_path = Path(self.excel_var.get()).expanduser().resolve()
            columns = read_excel_columns(excel_path)
        except Exception as exc:
            self.excel_column_values = ()
            for combo in self.column_mapping_combos.values():
                combo.configure(values=("",))
            if show_errors:
                messagebox.showerror("Error leyendo Excel", str(exc))
            return

        self.excel_column_values = tuple(columns)
        combo_values = ("", *self.excel_column_values)
        frame = pd.DataFrame(columns=columns)
        default_mapping = resolve_excel_column_mapping(None, None)
        default_columns, _missing = resolve_excel_columns(frame, default_mapping, set())
        for key, var in self.column_mapping_vars.items():
            current = self.column_mapping_vars[key].get().strip()
            combo = self.column_mapping_combos.get(key)
            if combo is not None:
                combo.configure(values=combo_values)
            if current and current in self.excel_column_values:
                continue
            var.set(default_columns.get(key) or "")

        self.status_var.set(f"Columnas Excel cargadas: {len(self.excel_column_values)}.")

    def selected_column_mapping(self) -> dict[str, str]:
        mapping: dict[str, str] = {}
        for key, var in self.column_mapping_vars.items():
            mapping[key] = var.get().strip()
        return mapping

    def _add_output_tab(self, title: str) -> scrolledtext.ScrolledText:
        frame = ttk.Frame(self.output_notebook)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        text = scrolledtext.ScrolledText(frame, wrap=tk.NONE, undo=True)
        text.grid(row=0, column=0, sticky="nsew")
        text.configure(font=("Menlo", 12))
        self.output_notebook.add(frame, text=title)
        self.output_texts[title] = text
        self.output_frames[title] = frame
        return text

    def select_output_tab(self, title: str) -> None:
        frame = self.output_frames.get(title)
        if frame is not None:
            self.output_notebook.select(frame)

    def _clear_output_texts(self) -> None:
        for text in self.output_texts.values():
            text.delete("1.0", tk.END)
        self.refresh_search_highlights()

    def _set_output_text(self, text_widget: scrolledtext.ScrolledText, value: str) -> None:
        text_widget.delete("1.0", tk.END)
        text_widget.insert(tk.END, value)
        text_widget.see("1.0")
        self.refresh_search_highlights()

    def _append_warnings_text(self, value: str) -> None:
        self.warnings_text.insert(tk.END, value)
        self.warnings_text.see(tk.END)
        self.refresh_search_highlights()

    def _append_wrong_balsa_text(self, value: str) -> None:
        self.wrong_balsa_text.insert(tk.END, value)
        self.wrong_balsa_text.see(tk.END)
        if self.search_var.get():
            self.refresh_search_highlights()

    def append_wrong_balsa_progress_from_thread(self, message: str) -> None:
        self.root.after(0, lambda message=message: self._append_wrong_balsa_text(f"{message}\n"))

    def active_output_text(self) -> scrolledtext.ScrolledText | None:
        try:
            selected = self.output_notebook.select()
        except tk.TclError:
            return None
        for title, text in self.output_texts.items():
            frame = self.output_frames.get(title)
            if frame is not None and str(frame) == selected:
                return text
        return None

    def clear_search_tags(self) -> None:
        for text in self.output_texts.values():
            text.tag_remove("search_match", "1.0", tk.END)
            text.tag_remove("search_current", "1.0", tk.END)

    def refresh_search_highlights(self) -> None:
        self.clear_search_tags()
        self.search_matches = []
        self.search_match_index = -1
        query = self.search_var.get()
        text = self.active_output_text()
        if not query or text is None:
            self.search_status_var.set("")
            return

        text.tag_configure("search_match", background="#d7ebff")
        text.tag_configure("search_current", background="#9dccff")
        start = "1.0"
        while True:
            index = text.search(query, start, stopindex=tk.END, nocase=True)
            if not index:
                break
            end = f"{index}+{len(query)}c"
            text.tag_add("search_match", index, end)
            self.search_matches.append((text, index, end))
            start = end

        if not self.search_matches:
            self.search_status_var.set("0 resultados")
            return
        self.search_match_index = 0
        self.show_search_match()

    def show_search_match(self) -> None:
        if not self.search_matches:
            return
        for text in self.output_texts.values():
            text.tag_remove("search_current", "1.0", tk.END)
        text, start, end = self.search_matches[self.search_match_index]
        text.tag_add("search_current", start, end)
        text.tag_raise("search_current", "search_match")
        text.mark_set(tk.INSERT, start)
        text.see(start)
        self.search_status_var.set(f"{self.search_match_index + 1}/{len(self.search_matches)}")

    def search_next(self) -> None:
        if not self.search_matches:
            self.refresh_search_highlights()
            return
        self.search_match_index = (self.search_match_index + 1) % len(self.search_matches)
        self.show_search_match()

    def search_previous(self) -> None:
        if not self.search_matches:
            self.refresh_search_highlights()
            return
        self.search_match_index = (self.search_match_index - 1) % len(self.search_matches)
        self.show_search_match()

    def clear_search(self) -> None:
        self.search_var.set("")
        self.clear_search_tags()
        self.search_matches = []
        self.search_match_index = -1
        self.search_status_var.set("")

    def choose_excel(self) -> None:
        current = Path(self.excel_var.get()).expanduser()
        path = filedialog.askopenfilename(
            title="Seleccionar Excel",
            initialdir=str(current.parent if current.parent.exists() else script_dir()),
            filetypes=[("Excel", "*.xls *.xlsx *.xlsm"), ("Todos", "*.*")],
        )
        if path:
            self.excel_var.set(path)
            self.refresh_excel_columns()

    def choose_env(self) -> None:
        current = Path(self.env_var.get()).expanduser()
        path = filedialog.askopenfilename(
            title="Seleccionar .env",
            initialdir=str(current.parent if current.parent.exists() else project_root()),
            filetypes=[("Env", "*.env*"), ("Todos", "*.*")],
        )
        if path:
            self.env_var.set(path)

    def choose_ignore_file(self) -> None:
        current = Path(self.ignore_file_var.get()).expanduser()
        path = filedialog.askopenfilename(
            title="Seleccionar TXT de poligonos a ignorar",
            initialdir=str(current.parent if current.parent.exists() else script_dir()),
            filetypes=[("Texto", "*.txt"), ("Todos", "*.*")],
        )
        if path:
            self.ignore_file_var.set(path)

    def choose_output_dir(self) -> None:
        current = Path(self.output_dir_var.get()).expanduser()
        path = filedialog.askdirectory(
            title="Seleccionar carpeta de salida",
            initialdir=str(current if current.is_dir() else current.parent),
        )
        if path:
            self.output_dir_var.set(path)

    def selected_databases(self) -> list[str]:
        databases = [database for database, var in self.database_vars.items() if var.get()]
        if not databases:
            raise ValueError("Selecciona al menos una base de datos.")
        return databases

    def selected_campana(self) -> int | None:
        value = self.campana_var.get().strip()
        if not value:
            return None
        try:
            return int(value)
        except ValueError as exc:
            raise ValueError("La campaña debe ser un numero entero.") from exc

    def set_worker_running(self, running: bool, message: str) -> None:
        self.worker_running = running
        self.status_var.set(message)
        self.root.config(cursor="watch" if running else "")

    def set_worker_status_from_thread(self, message: str) -> None:
        self.root.after(0, lambda message=message: self.status_var.set(message))

    def append_generation_progress_from_thread(self, message: str) -> None:
        """Muestra el progreso de Generar INSERT dentro de la pestaña Resumen."""
        self.root.after(0, lambda message=message: self._append_generation_progress(message))

    def _append_generation_progress(self, message: str) -> None:
        self.status_var.set(message)
        self.summary_text.insert(tk.END, f"{message}\n")
        self.summary_text.see(tk.END)

    def detect_wrong_balsas(self) -> None:
        if self.worker_running:
            return
        try:
            excel_path = Path(self.excel_var.get()).expanduser().resolve()
            env_path = Path(self.env_var.get()).expanduser().resolve()
            client_column = self.client_column_var.get().strip() or DEFAULT_CLIENT_COLUMN
            custom_column_mapping = self.selected_column_mapping()
        except Exception as exc:
            messagebox.showerror("Datos incompletos", str(exc))
            return

        self.set_worker_running(True, "Detectando balsas incorrectas...")
        self.wrong_balsa_queue = queue.Queue()
        self.wrong_balsa_text.delete("1.0", tk.END)
        self.wrong_balsa_text.insert(
            tk.END,
            "Detectando refcats de ge_parcelas en balsa incorrecta. Esto puede tardar unos segundos...\n",
        )
        self.select_output_tab("Balsas incorrectas")

        work_queue = self.wrong_balsa_queue

        def worker() -> None:
            try:
                work_queue.put(("progress", "Cargando configuracion .env..."))
                env = load_env(env_path)
                work_queue.put(("progress", "Configuracion cargada. Iniciando comprobacion..."))

                def progress(message: str) -> None:
                    work_queue.put(("progress", message))

                report_text = build_wrong_balsa_refcats_report(
                    env,
                    excel_path,
                    progress,
                    custom_column_mapping,
                    client_column,
                )
                work_queue.put(("done", report_text))
            except Exception as exc:
                work_queue.put(("error", exc))

        threading.Thread(target=worker, daemon=True).start()
        self._poll_wrong_balsa_queue(work_queue)

    def _poll_wrong_balsa_queue(self, work_queue: queue.Queue[tuple[str, Any]]) -> None:
        if self.wrong_balsa_queue is not work_queue:
            return

        processed = 0
        while processed < 200:
            try:
                event, payload = work_queue.get_nowait()
            except queue.Empty:
                break
            processed += 1

            if event == "progress":
                message = str(payload)
                self.status_var.set(message)
                self._append_wrong_balsa_text(f"{message}\n")
                continue

            self.wrong_balsa_queue = None
            if event == "done":
                self._wrong_balsas_done(str(payload))
            elif event == "error":
                self._wrong_balsas_error(payload if isinstance(payload, Exception) else RuntimeError(str(payload)))
            return

        self.root.after(50, lambda: self._poll_wrong_balsa_queue(work_queue))

    def _wrong_balsas_error(self, exc: Exception) -> None:
        self._append_wrong_balsa_text(f"\nERROR detectando balsas incorrectas:\n{exc}\n")
        self.select_output_tab("Balsas incorrectas")
        self.set_worker_running(False, "Error detectando balsas incorrectas.")
        messagebox.showerror("Error", str(exc))

    def _wrong_balsas_done(self, report_text: str) -> None:
        self._set_output_text(self.wrong_balsa_text, report_text)
        self.select_output_tab("Balsas incorrectas")
        issue_count = 0
        match = re.search(r"^Balsa incorrecta:\s+(\d+)", report_text, re.MULTILINE)
        if match:
            issue_count = int(match.group(1))
        self.set_worker_running(False, f"Deteccion completada. Balsa incorrecta: {issue_count}.")

    def generate_sql(self) -> None:
        if self.worker_running:
            return
        try:
            excel_path = Path(self.excel_var.get()).expanduser().resolve()
            env_path = Path(self.env_var.get()).expanduser().resolve()
            ignore_path = Path(self.ignore_file_var.get()).expanduser().resolve()
            output_dir = Path(self.output_dir_var.get()).expanduser().resolve()
            databases = self.selected_databases()
            campana = self.selected_campana()
            estado_presentado = self.estado_presentado_var.get().strip() or DEFAULT_ESTADO_PRESENTADO
            estado_no_presentado = self.estado_no_presentado_var.get().strip() or DEFAULT_ESTADO_NO_PRESENTADO
            client_column = self.client_column_var.get().strip() or DEFAULT_CLIENT_COLUMN
            custom_column_mapping = self.selected_column_mapping()
            report_other_database_rows = bool(self.report_other_database_rows_var.get())
            only_existing_counters = bool(self.only_existing_counters_var.get())
            only_missing_declarations = bool(self.only_missing_declarations_var.get())
            skip_missing_clients = bool(self.skip_missing_clients_var.get())
            needs_temporary_refcat = not excel_has_refcat_column(excel_path)
        except Exception as exc:
            messagebox.showerror("Datos incompletos", str(exc))
            return

        if needs_temporary_refcat:
            should_create_refcat = messagebox.askokcancel(
                "Columna REFCAT no encontrada",
                (
                    f"El Excel {excel_path.name!r} no contiene la columna REFCAT.\n\n"
                    "Al pulsar Aceptar se creará una copia temporal con la columna REFCAT "
                    "rellenada desde las bases seleccionadas. Esa copia se usará solo para "
                    "generar las sentencias; el Excel original no se modificará.\n\n"
                    "Cancelar detiene todo el proceso."
                ),
                parent=self.root.winfo_toplevel(),
            )
            if not should_create_refcat:
                self.status_var.set("Generación cancelada: falta la columna REFCAT.")
                return
            custom_column_mapping = dict(custom_column_mapping)
            custom_column_mapping["refcat"] = "refcat"

        self.set_worker_running(True, "Generando SQL...")
        self.inserted_excel_rows_var.set("Registros Excel con INSERT: calculando...")
        self._clear_output_texts()
        self.summary_text.insert(
            tk.END,
            "SEGUIMIENTO DE GENERACIÓN\n"
            "Generando SQL. Esto puede tardar unos segundos...\n\n",
        )
        self.output_notebook.select(0)

        progress_messages: list[str] = []

        def report_progress(message: str) -> None:
            progress_messages.append(message)
            self.append_generation_progress_from_thread(message)

        def worker() -> None:
            try:
                report_progress("Cargando configuración .env...")
                env = load_env(env_path)
                report_progress("Configuración cargada. Leyendo lista de refcats ignorados...")
                ignored_refcats = load_ignored_refcats(ignore_path)
                with tempfile.TemporaryDirectory(prefix="hidrasmart_refcat_") as temporary_directory:
                    source_excel_path = excel_path
                    if needs_temporary_refcat:
                        report_progress(
                            "El Excel no contiene REFCAT: generando una copia temporal con REFCAT..."
                        )
                        source_excel_path = create_temporary_refcat_excel(
                            excel_path,
                            env_path,
                            databases,
                            Path(temporary_directory),
                            report_progress,
                        )
                    report_progress("Consultando bases de datos y preparando planes...")
                    plans, not_found_rows, excel_warnings = build_all_plans(
                        env,
                        source_excel_path,
                        databases,
                        campana,
                        estado_presentado,
                        estado_no_presentado,
                        ignored_refcats,
                        client_column,
                        custom_column_mapping,
                        report_other_database_rows,
                        only_existing_counters,
                        only_missing_declarations,
                        skip_missing_clients,
                        report_progress,
                    )
                if needs_temporary_refcat:
                    excel_warnings.insert(
                        0,
                        "Se utilizó una copia temporal con la columna REFCAT; el Excel original no se modificó.",
                    )
                report_progress("Generando resumen y sentencias INSERT de declaraciones...")
                summary_text = build_gui_summary_text(plans, excel_warnings)
                warnings_text = build_gui_warnings_text(plans, excel_warnings)
                missing_declarations_text = build_gui_missing_declarations_text(
                    plans,
                    not_found_rows,
                    excel_warnings,
                )
                missing_clients_text = build_gui_missing_clients_text(plans)
                sql_text = build_gui_statements_text(plans)
                report_progress("Consultando fechas de campaña para los INSERT de arrendamientos...")
                fecha_inicio, fecha_fin = fetch_campaign_dates(env, plans[0].id_campana)
                report_progress("Generando INSERT de arrendamientos...")
                arrendamientos_sql_text = build_arrendamientos_text(plans, fecha_inicio, fecha_fin)
                report_progress("Escribiendo informes auxiliares de clientes y arrendamientos...")
                missing_clients_path = write_missing_clients_report(plans, output_dir)
                arrendamientos_sql_path = write_arrendamientos_output(arrendamientos_sql_text, output_dir)
                report_progress("Consultando bases para detectar poligonos de cultivo faltantes...")
                missing_poligono_candidates = fetch_missing_poligono_insert_candidates(
                    env,
                    not_found_rows,
                    report_progress,
                )
                report_progress("Generando informes e INSERT de poligonos faltantes...")
                missing_refcats_path = write_missing_refcats_report(
                    not_found_rows,
                    output_dir,
                    missing_poligono_candidates,
                )
                missing_poligonos_sql_path = write_missing_poligonos_insert_sql(
                    missing_poligono_candidates,
                    output_dir,
                )
                report_progress("Generación completada. Mostrando las sentencias INSERT...")
                self.root.after(
                    0,
                    lambda: self._generation_done(
                        env,
                        plans,
                        not_found_rows,
                        excel_warnings,
                        summary_text,
                        warnings_text,
                        missing_declarations_text,
                        missing_clients_text,
                        arrendamientos_sql_text,
                        sql_text,
                        output_dir,
                        missing_poligono_candidates,
                        missing_clients_path,
                        arrendamientos_sql_path,
                        missing_refcats_path,
                        missing_poligonos_sql_path,
                        progress_messages,
                    ),
                )
            except Exception as exc:
                self.root.after(0, lambda exc=exc: self._worker_error(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _generation_done(
        self,
        env: dict[str, Any],
        plans: list[DatabasePlan],
        not_found_rows: list[ExcelUseRow],
        excel_warnings: list[str],
        summary_text: str,
        warnings_text: str,
        missing_declarations_text: str,
        missing_clients_text: str,
        arrendamientos_sql_text: str,
        sql_text: str,
        output_dir: Path,
        missing_poligono_candidates: list[MissingPoligonoCultivoInsert],
        missing_clients_path: Path,
        arrendamientos_sql_path: Path,
        missing_refcats_path: Path,
        missing_poligonos_sql_path: Path,
        progress_messages: list[str],
    ) -> None:
        self.current_env = env
        self.current_plans = plans
        self.current_excel_warnings = excel_warnings
        self.current_not_found_rows = not_found_rows
        self.current_missing_poligono_candidates = missing_poligono_candidates
        self.current_arrendamientos_sql = arrendamientos_sql_text
        progress_text = "\n".join(
            ["SEGUIMIENTO DE GENERACIÓN", *progress_messages, ""]
        )
        self._set_output_text(self.summary_text, f"{progress_text}\n{summary_text}")
        self._set_output_text(self.warnings_text, warnings_text)
        self._set_output_text(self.missing_declarations_text, missing_declarations_text)
        self._set_output_text(self.missing_clients_text, missing_clients_text)
        self._set_output_text(self.arrendamientos_text, arrendamientos_sql_text)
        self.sql_text.delete("1.0", tk.END)
        self.output_notebook.select(0)
        self.status_var.set("Mostrando SQL generado...")

        def done() -> None:
            self._generation_insert_done(
                plans,
                not_found_rows,
                excel_warnings,
                output_dir,
                missing_clients_path,
                arrendamientos_sql_path,
                missing_refcats_path,
                missing_poligonos_sql_path,
            )

        self._insert_sql_text_progressively(sql_text, done)

    def _insert_sql_text_progressively(self, sql_text: str, done_callback: Callable[[], None]) -> None:
        total = len(sql_text)

        def insert_chunk(start: int = 0) -> None:
            end = min(start + GUI_SQL_INSERT_CHUNK_SIZE, total)
            if start < end:
                self.sql_text.insert(tk.END, sql_text[start:end])
                self.status_var.set(f"Mostrando SQL generado... {end}/{total} caracteres")
            if end >= total:
                self.sql_text.see("1.0")
                self.refresh_search_highlights()
                done_callback()
                return
            self.root.after(1, lambda: insert_chunk(end))

        insert_chunk()

    def _generation_insert_done(
        self,
        plans: list[DatabasePlan],
        not_found_rows: list[ExcelUseRow],
        excel_warnings: list[str],
        output_dir: Path,
        missing_clients_path: Path,
        arrendamientos_sql_path: Path,
        missing_refcats_path: Path,
        missing_poligonos_sql_path: Path,
    ) -> None:
        total_declarations = sum(len(plan.declarations) for plan in plans)
        total_excel_rows_with_insert = sum(plan.stats.get("excel_rows_with_insert", 0) for plan in plans)
        total_warnings = len(excel_warnings) + sum(len(plan.warnings) for plan in plans)
        self.inserted_excel_rows_var.set(f"Registros Excel con INSERT: {total_excel_rows_with_insert}")
        self.set_worker_running(False, f"Generado. Declaraciones: {total_declarations}. Avisos: {total_warnings}.")

        self.output_dir_var.set(str(output_dir))
        self._append_warnings_text(
            f"\nClientes faltantes en aw_clientes escritos en: {missing_clients_path}\n"
            f"\nINSERTS para hidrasmart_is.aw_arrendamientos escritos en: {arrendamientos_sql_path}\n"
            f"\nRefcats faltantes en todas las bases escritos en: {missing_refcats_path}\n"
            f"INSERTS para ge_poligonoscultivo faltantes escritos en: {missing_poligonos_sql_path}\n"
        )

    def _worker_error(self, exc: Exception) -> None:
        self.inserted_excel_rows_var.set("Registros Excel con INSERT: -")
        self.set_worker_running(False, "Error.")
        messagebox.showerror("Error", str(exc))

    def clear_text(self) -> None:
        if self.worker_running:
            return
        self._clear_output_texts()
        self.inserted_excel_rows_var.set("Registros Excel con INSERT: -")
        self.current_not_found_rows = []
        self.current_missing_poligono_candidates = []
        self.current_arrendamientos_sql = ""
        self.status_var.set("Listo.")

    def save_sql(self) -> None:
        if not self.current_plans:
            messagebox.showinfo("Sin SQL", "Primero genera los INSERT.")
            return
        directory = filedialog.askdirectory(
            title="Guardar SQL en carpeta",
            initialdir=str(Path(self.output_dir_var.get()).expanduser()),
        )
        if not directory:
            return
        output_dir = Path(directory).expanduser().resolve()
        paths = [write_plan_outputs(plan, output_dir) for plan in self.current_plans]
        missing_clients_path = write_missing_clients_report(self.current_plans, output_dir)
        missing_refcats_path = write_missing_refcats_report(
            self.current_not_found_rows,
            output_dir,
            self.current_missing_poligono_candidates,
        )
        missing_poligonos_sql_path = write_missing_poligonos_insert_sql(
            self.current_missing_poligono_candidates,
            output_dir,
        )
        arrendamientos_path = write_arrendamientos_output(self.current_arrendamientos_sql, output_dir)
        self.output_dir_var.set(str(output_dir))
        self.status_var.set(f"SQL guardado en {output_dir}.")
        messagebox.showinfo(
            "SQL guardado",
            "\n".join(
                str(path)
                for path in [
                    *paths,
                    missing_clients_path,
                    arrendamientos_path,
                    missing_refcats_path,
                    missing_poligonos_sql_path,
                ]
            ),
        )

    def execute_current_plan(self) -> None:
        if self.worker_running:
            return
        if not self.current_env or not self.current_plans:
            messagebox.showinfo("Sin plan", "Primero genera los INSERT.")
            return
        total_declarations = sum(len(plan.declarations) for plan in self.current_plans)
        total_warnings = len(self.current_excel_warnings) + sum(len(plan.warnings) for plan in self.current_plans)
        if not messagebox.askyesno(
            "Confirmar ejecucion",
            (
                f"Se ejecutaran {total_declarations} declaraciones en BBDD.\n"
                f"Avisos detectados: {total_warnings}.\n\n"
                "¿Continuar?"
            ),
        ):
            return

        env = self.current_env
        plans = list(self.current_plans)
        self.set_worker_running(True, "Ejecutando en BBDD...")

        def worker() -> None:
            try:
                executable_plans = [plan for plan in plans if plan.declarations]
                total_plans = len(executable_plans)
                for index, plan in enumerate(executable_plans, 1):
                    self.set_worker_status_from_thread(
                        f"Ejecutando {plan.database} ({index}/{total_plans})..."
                    )
                    if plan.declarations:
                        execute_plan(env, plan, self.set_worker_status_from_thread)
                self.root.after(0, lambda: self.set_worker_running(False, "Importacion ejecutada correctamente."))
                self.root.after(0, lambda: messagebox.showinfo("Finalizado", "Importacion ejecutada correctamente."))
            except Exception as exc:
                self.root.after(0, lambda exc=exc: self._worker_error(exc))

        threading.Thread(target=worker, daemon=True).start()


def resolve_env_file_safe() -> Path:
    try:
        return resolve_env_file(None)
    except Exception:
        return project_root() / "Sincronizar Tabla" / ".env prod"


def launch_gui() -> int:
    root = tk.Tk()
    DeclaracionesImportApp(root)
    root.mainloop()
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Genera o ejecuta INSERT de declaraciones de cultivo desde usuariosParcelasUsos."
    )
    parser.add_argument("--excel", default=str(default_excel_path()), help="Ruta del Excel usuariosParcelasUsos.")
    parser.add_argument("--env", default=None, help="Ruta del .env con credenciales MySQL.")
    parser.add_argument(
        "--ignore-file",
        default=str(default_ignore_path()),
        help="TXT con un poligono/refcat a ignorar por linea.",
    )
    parser.add_argument(
        "--databases",
        default="all",
        help="Bases a procesar: all, b1,b2,b3,b4,b5 o hidrasmart_is_b1,...",
    )
    parser.add_argument("--campana", type=int, default=None, help="idCampana. Si se omite se usa la campana activa.")
    parser.add_argument("--output-dir", default=str(default_output_dir()), help="Directorio para SQL generado.")
    parser.add_argument("--execute", action="store_true", help="Ejecuta el plan en MySQL tras generar SQL.")
    parser.add_argument("--estado-presentado", default=DEFAULT_ESTADO_PRESENTADO)
    parser.add_argument("--estado-no-presentado", default=DEFAULT_ESTADO_NO_PRESENTADO)
    parser.add_argument(
        "--columna-usuario",
        default=None,
        help="Columna del Excel que contiene el idCliente para asignar declaraciones.",
    )
    parser.add_argument(
        "--mapeo-columnas",
        default=None,
        help=(
            "JSON o ruta a JSON con mapeo de columnas. Claves: "
            "sector, poligono, parcela, subparcela, refcat, id_propietario, "
            "id_cliente, propietario, client_name, dni, cultivo, variedad, "
            "tipo_riego, tipo_uso, superficie_uso, presentado, contador, "
            "hidrante, linea, num_registro, parcela_label."
        ),
    )
    parser.add_argument(
        "--ocultar-parcelas-otras-bases",
        action="store_true",
        help="No imprime los avisos fila a fila de parcelas encontradas en otras bases no seleccionadas.",
    )
    parser.add_argument(
        "--solo-contadores-existentes",
        action="store_true",
        help=(
            "Compatibilidad: ya no filtra filas. El importador siempre incluye "
            "todos los contadores/hidrantes definidos en el Excel."
        ),
    )
    parser.add_argument(
        "--declaraciones-faltantes",
        action="store_true",
        help="Genera solamente INSERTs para declaraciones del Excel que no existen todavia en BBDD.",
    )
    parser.add_argument(
        "--stop-on-warnings",
        action="store_true",
        help="No ejecuta si hay avisos/inconsistencias. Recomendado con --execute.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    excel_path = Path(args.excel).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    databases = parse_databases(args.databases)
    env = load_env(resolve_env_file(args.env))
    ignore_path = Path(args.ignore_file).expanduser().resolve()
    ignored_refcats = load_ignored_refcats(ignore_path)
    custom_column_mapping = parse_column_mapping_spec(args.mapeo_columnas)

    plans, not_found_rows, excel_warnings = build_all_plans(
        env,
        excel_path,
        databases,
        args.campana,
        args.estado_presentado,
        args.estado_no_presentado,
        ignored_refcats,
        args.columna_usuario,
        custom_column_mapping,
        not args.ocultar_parcelas_otras_bases,
        args.solo_contadores_existentes,
        args.declaraciones_faltantes,
    )
    output_paths = [write_plan_outputs(plan, output_dir) for plan in plans]
    fecha_inicio, fecha_fin = fetch_campaign_dates(env, plans[0].id_campana)
    arrendamientos_sql_text = build_arrendamientos_text(plans, fecha_inicio, fecha_fin)
    missing_clients_path = write_missing_clients_report(plans, output_dir)
    arrendamientos_sql_path = write_arrendamientos_output(arrendamientos_sql_text, output_dir)

    missing_poligono_candidates = fetch_missing_poligono_insert_candidates(
        env,
        not_found_rows,
        lambda message: print(f"  {message}", flush=True),
    )
    missing_refcats_path = write_missing_refcats_report(
        not_found_rows,
        output_dir,
        missing_poligono_candidates,
    )
    missing_poligonos_sql_path = write_missing_poligonos_insert_sql(
        missing_poligono_candidates,
        output_dir,
    )
    print(f"Clientes faltantes en aw_clientes: {missing_clients_path}")
    print(f"INSERTS para hidrasmart_is.aw_arrendamientos: {arrendamientos_sql_path}")
    print(f"Refcats faltantes en todas las bases: {missing_refcats_path}")
    print(f"INSERTS para ge_poligonoscultivo faltantes: {missing_poligonos_sql_path}")

    has_warnings = bool(excel_warnings) or any(plan.warnings for plan in plans)
    if args.execute and args.stop_on_warnings and has_warnings:
        print_summary(plans, excel_warnings, output_paths, executed=False)
        raise SystemExit("Hay avisos/inconsistencias. No se ejecuta por --stop-on-warnings.")

    if args.execute:
        executable_plans = [plan for plan in plans if plan.declarations]
        total_plans = len(executable_plans)
        for index, plan in enumerate(executable_plans, 1):
            print(f"Ejecutando {plan.database} ({index}/{total_plans})...")
            execute_plan(env, plan, lambda message: print(f"  {message}", flush=True))

    print_summary(plans, excel_warnings, output_paths, executed=bool(args.execute))
    return 0


if __name__ == "__main__":
    if len(sys.argv) == 1:
        raise SystemExit(launch_gui())
    if len(sys.argv) == 2 and sys.argv[1] == "--gui":
        raise SystemExit(launch_gui())
    raise SystemExit(main())
