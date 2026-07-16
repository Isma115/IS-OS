#!/usr/bin/env python3
"""Crea una copia XLSX con la columna refcat resuelta desde HidraSmart.

El refcat no se construye con un prefijo fijo ni con la letra de subparcela.
Se toma la parcela padre real de ge_parcelas en la base correspondiente al
sector de la fila del Excel.
"""

from __future__ import annotations

import argparse
import math
import os
import re
import shutil
import ssl
import tempfile
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import unicodedata
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pymysql
import xlrd
from dotenv import dotenv_values
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.worksheet import Worksheet


DATABASE_SECTORS: dict[str, set[int]] = {
    "hidrasmart_is_b1": {1},
    "hidrasmart_is_b2": {2, 6},
    "hidrasmart_is_b3": {3},
    "hidrasmart_is_b4": {4},
    "hidrasmart_is_b5": {5},
}

TRUTHY = {"1", "true", "yes", "on", "si", "s", "x"}
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
CATASTRO_DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
CATASTRO_REFCAT_NOT_FOUND = "refcat no ha sido hallado en catastro"
REFCAT_PREFIX_ARGAMASILLA = "13019A"
REFCAT_PREFIXES_BY_MUNICIPIO: dict[str, str] = {
    "Argamasilla de Alba": REFCAT_PREFIX_ARGAMASILLA,
    "Campo de Criptana": "13028A",
    "Tomelloso": "13082A",
}
ARGAMASILLA_ONLY_SECTORS = {1, 2}

@dataclass(frozen=True)
class ExcelColumns:
    sector: int
    poligono: int
    parcela: int
    subparcela: int
    refcat: int


@dataclass
class RefcatCandidate:
    database: str
    parent_refcat: str


@dataclass(frozen=True)
class EmptyRefcatIncident:
    parcela: str
    motivo: str
    sector: int | None
    poligono: int | None
    parcela_num: int | None
    posibles_refcats: tuple[str, ...]


def script_dir() -> Path:
    return project_root() / "Importar declaraciones"


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def default_input_path() -> Path:
    candidates = [
        script_dir() / "usuariosParcelasUsos 1.xls",
        script_dir() / "usuariosParcelasUsos 1.xlsx",
        project_root() / "ficheros" / "usuariosParcelasUsos.xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if math.isnan(value):
            return ""
        if value.is_integer():
            return str(int(value)).strip()
    return str(value).strip()


def normalize_key(value: Any) -> str:
    text = normalize_text(value).lower()
    text = "".join(
        char for char in unicodedata.normalize("NFKD", text) if not unicodedata.combining(char)
    )
    return "".join(char for char in text if char.isalnum())


def normalize_refcat(value: Any) -> str:
    return "".join(ch for ch in normalize_text(value).upper() if ch.isalnum())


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
    match = re.search(r"\d+", text)
    if not match:
        return None
    try:
        number = float(match.group(0))
    except ValueError:
        return None
    if not number.is_integer():
        return None
    return int(number)


def format_parcela_cell(value: Any, number_format: str | None = None) -> str:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        fmt = normalize_text(number_format)
        if fmt and set(fmt) == {"0"}:
            try:
                return f"{int(value):0{len(fmt)}d}"
            except (OverflowError, ValueError):
                pass

    text = normalize_text(value)
    if text:
        return text
    if value is None:
        return "<vacia>"
    return text or "<vacia>"


def parse_sector(value: Any) -> int | None:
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


def build_candidate_refcats(sector: int | None, poligono: int | None, parcela: int | None) -> list[str]:
    if poligono is None or parcela is None:
        return []

    if sector in ARGAMASILLA_ONLY_SECTORS:
        prefixes = [REFCAT_PREFIX_ARGAMASILLA]
    else:
        prefixes = list(REFCAT_PREFIXES_BY_MUNICIPIO.values())

    return [f"{prefix}{poligono:03d}{parcela:05d}" for prefix in prefixes]


def xml_local_name(element: ET.Element) -> str:
    return element.tag.rsplit("}", 1)[-1]


def first_child(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    for child in element:
        if xml_local_name(child) == name:
            return child
    return None


def text_path(element: ET.Element | None, *names: str) -> str:
    current = element
    for name in names:
        current = first_child(current, name)
        if current is None:
            return ""
    return normalize_text(current.text)


def refcat_from_catastro_xml(xml_text: str) -> str:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return ""

    if normalize_int(text_path(first_child(root, "control"), "cudnp")) is None:
        return ""

    rc = first_child(first_child(first_child(first_child(root, "bico"), "bi"), "idbi"), "rc")
    pc1 = text_path(rc, "pc1")
    pc2 = text_path(rc, "pc2")
    return parent_refcat_from_poligono(f"{pc1}{pc2}")


def build_catastro_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
    except ImportError:
        return ssl._create_unverified_context()
    return ssl.create_default_context(cafile=certifi.where())


def fetch_refcat_from_catastro(refcat: str, timeout: float = 8.0) -> str:
    query = urllib.parse.urlencode({"RefCat": normalize_refcat(refcat)})
    url = f"{CATASTRO_DNPRC_URL}?{query}"
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Refcat-Resolver/1.0"})
    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_catastro_ssl_context()) as response:
            body = response.read().decode("utf-8", errors="replace")
    except Exception:
        return ""
    return refcat_from_catastro_xml(body)


def resolve_catastro_refcat(
    candidates: list[str],
    cache: dict[str, str],
) -> str:
    found: set[str] = set()
    for candidate in candidates:
        if candidate not in cache:
            cache[candidate] = fetch_refcat_from_catastro(candidate)
        if cache[candidate]:
            found.add(cache[candidate])
    return next(iter(found)) if len(found) == 1 else ""


def sector_database(sector: int | None) -> str | None:
    if sector is None:
        return None
    for database, sectors in DATABASE_SECTORS.items():
        if sector in sectors:
            return database
    return None


def parse_databases(value: str) -> list[str]:
    if normalize_key(value) in {"all", "todas", "todos"}:
        return list(DATABASE_SECTORS)

    databases: list[str] = []
    for raw_item in (item.strip() for item in value.split(",")):
        if not raw_item:
            continue
        item = raw_item.lower()
        if item.startswith("b") and item[1:].isdigit():
            item = f"hidrasmart_is_{item}"
        elif item.isdigit():
            item = f"hidrasmart_is_b{item}"
        if item not in DATABASE_SECTORS:
            allowed = ", ".join(["all", *DATABASE_SECTORS])
            raise ValueError(f"Base de datos no permitida: {raw_item!r}. Permitidas: {allowed}.")
        if item not in databases:
            databases.append(item)

    if not databases:
        raise ValueError("No se ha seleccionado ninguna base de datos.")
    return databases


def validate_identifier(identifier: str, label: str = "identificador") -> str:
    if not IDENT_RE.fullmatch(identifier):
        raise ValueError(f"{label} SQL invalido: {identifier!r}")
    return identifier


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


def connect_mysql(env: dict[str, Any], database: str) -> tuple[pymysql.connections.Connection, str | None]:
    validate_identifier(database, "Base de datos")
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


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def fetch_refcat_candidates(env: dict[str, Any], database: str) -> dict[tuple[int, int, int], list[RefcatCandidate]]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        grouped: set[tuple[int, str, int, int]] = set()
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT refCat, sector, poligono, parcela
                FROM ge_parcelas
                WHERE refCat IS NOT NULL
                  AND refCat <> ''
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

                db_sector = normalize_int(row.get("sector"))
                sectors = [db_sector] if db_sector in DATABASE_SECTORS[database] else sorted(DATABASE_SECTORS[database])
                for sector in sectors:
                    grouped.add((sector, parent_refcat, poligono, parcela))

        lookup: dict[tuple[int, int, int], list[RefcatCandidate]] = defaultdict(list)
        for sector, parent_refcat, poligono, parcela in sorted(grouped):
            lookup[(sector, poligono, parcela)].append(
                RefcatCandidate(
                    database=database,
                    parent_refcat=parent_refcat,
                )
            )
        return dict(lookup)
    finally:
        close_connection(connection, temp_pem)


def find_column(header_values: list[Any], *candidates: str) -> int:
    by_key = {normalize_key(value): index for index, value in enumerate(header_values, start=1)}
    for candidate in candidates:
        found = by_key.get(normalize_key(candidate))
        if found is not None:
            return found
    raise ValueError(
        f"No se encontro ninguna columna de {candidates}. "
        f"Columnas: {', '.join(normalize_text(value) for value in header_values)}"
    )


def find_header_row(sheet: Worksheet) -> tuple[int, list[Any]]:
    required = {"sector", "poligono", "parcela", "subparcela"}
    max_scan = min(sheet.max_row, 20)
    for row_number in range(1, max_scan + 1):
        values = [sheet.cell(row_number, column).value for column in range(1, sheet.max_column + 1)]
        keys = {normalize_key(value) for value in values}
        if all(normalize_key(column) in keys for column in required):
            return row_number, values
    raise ValueError(f"No se encontro cabecera con columnas requeridas en la hoja {sheet.title!r}.")


def ensure_refcat_column(sheet: Worksheet, header_row: int, header_values: list[Any]) -> ExcelColumns:
    sector_col = find_column(header_values, "sector")
    poligono_col = find_column(header_values, "poligono")
    parcela_col = find_column(header_values, "parcela")
    subparcela_col = find_column(header_values, "subparcela", "sub parcela", "subparce", "letra")

    try:
        refcat_col = find_column(header_values, "refcat")
    except ValueError:
        refcat_col = subparcela_col + 1
        sheet.insert_cols(refcat_col)
        if sector_col >= refcat_col:
            sector_col += 1
        if poligono_col >= refcat_col:
            poligono_col += 1
        if parcela_col >= refcat_col:
            parcela_col += 1
        if subparcela_col >= refcat_col:
            subparcela_col += 1
        source_col = subparcela_col if subparcela_col < refcat_col else refcat_col + 1
        copy_column_style(sheet, source_col, refcat_col)
        sheet.cell(header_row, refcat_col).value = "refcat"
        header_values.insert(refcat_col - 1, "refcat")

    return ExcelColumns(
        sector=sector_col,
        poligono=poligono_col,
        parcela=parcela_col,
        subparcela=subparcela_col,
        refcat=refcat_col,
    )


def copy_column_style(sheet: Worksheet, source_col: int, target_col: int) -> None:
    source_letter = sheet.cell(1, source_col).column_letter
    target_letter = sheet.cell(1, target_col).column_letter
    if source_letter in sheet.column_dimensions:
        sheet.column_dimensions[target_letter].width = sheet.column_dimensions[source_letter].width

    for row in range(1, sheet.max_row + 1):
        source_cell = sheet.cell(row, source_col)
        target_cell = sheet.cell(row, target_col)
        if source_cell.has_style:
            target_cell._style = copy(source_cell._style)
        if source_cell.number_format:
            target_cell.number_format = source_cell.number_format
        if source_cell.font:
            target_cell.font = copy(source_cell.font)
        if source_cell.fill:
            target_cell.fill = copy(source_cell.fill)
        if source_cell.border:
            target_cell.border = copy(source_cell.border)
        if source_cell.alignment:
            target_cell.alignment = copy(source_cell.alignment)
        if source_cell.protection:
            target_cell.protection = copy(source_cell.protection)


def resolve_refcat_from_candidates(
    candidates: list[RefcatCandidate],
    subparcela: str,
    location_label: str,
) -> tuple[str, str | None]:
    del subparcela
    parent_refcats = sorted({candidate.parent_refcat for candidate in candidates})
    if len(parent_refcats) == 1:
        return parent_refcats[0], None
    if len(parent_refcats) > 1:
        return "", f"coincidencia multiple de parcela padre en {location_label}: {', '.join(parent_refcats)}"
    return "", f"sin refcat padre en {location_label}"


def find_refcat_in_other_sectors(
    expected_database: str,
    expected_sector: int,
    poligono: int,
    parcela: int,
    subparcela: str,
    lookups_by_database: dict[str, dict[tuple[int, int, int], list[RefcatCandidate]]],
    selected_databases: set[str],
) -> tuple[str, str | None]:
    matches: list[tuple[str, int, str]] = []
    blocking_warnings: list[str] = []

    for database in DATABASE_SECTORS:
        if database not in selected_databases:
            continue
        for candidate_sector in sorted(DATABASE_SECTORS[database]):
            if database == expected_database and candidate_sector == expected_sector:
                continue
            candidates = lookups_by_database.get(database, {}).get((candidate_sector, poligono, parcela), [])
            if not candidates:
                continue

            refcat, warning = resolve_refcat_from_candidates(
                candidates,
                subparcela,
                f"sector {candidate_sector} de {database}",
            )
            if refcat:
                matches.append((database, candidate_sector, refcat))
            elif warning and warning.startswith("coincidencia multiple"):
                blocking_warnings.append(warning)

    unique_matches = sorted(set(matches), key=lambda item: (item[0], item[1], item[2]))
    if len(unique_matches) == 1:
        database, found_sector, refcat = unique_matches[0]
        return refcat, f"encontrado en sector {found_sector} de {database}, no en sector {expected_sector}"
    if len(unique_matches) > 1:
        details = ", ".join(f"{refcat} ({database}, sector {found_sector})" for database, found_sector, refcat in unique_matches)
        return "", f"coincidencia multiple en otros sectores: {details}"
    if blocking_warnings:
        return "", "; ".join(blocking_warnings)
    return "", None


def resolve_refcat_for_row(
    sector: int | None,
    poligono: int | None,
    parcela: int | None,
    subparcela: str,
    lookups_by_database: dict[str, dict[tuple[int, int, int], list[RefcatCandidate]]],
    selected_databases: set[str],
) -> tuple[str, str | None]:
    if sector is None:
        return "", "sector vacio o invalido"
    if poligono is None or parcela is None:
        return "", "poligono/parcela vacios o invalidos"

    expected_database = sector_database(sector)
    if expected_database is None:
        return "", f"sector {sector} sin base asociada"
    if expected_database not in selected_databases:
        return "", f"base {expected_database} no seleccionada para sector {sector}"

    primary_warning: str | None = None
    candidates = lookups_by_database.get(expected_database, {}).get((sector, poligono, parcela), [])
    if candidates:
        refcat, primary_warning = resolve_refcat_from_candidates(
            candidates,
            subparcela,
            f"sector {sector} de {expected_database}",
        )
        if refcat:
            return refcat, None
    else:
        primary_warning = f"sin parcela en sector {sector} de {expected_database}"

    fallback_refcat, fallback_warning = find_refcat_in_other_sectors(
        expected_database,
        sector,
        poligono,
        parcela,
        subparcela,
        lookups_by_database,
        selected_databases,
    )
    if fallback_refcat:
        return fallback_refcat, fallback_warning
    return "", fallback_warning or primary_warning


def update_sheet(
    sheet: Worksheet,
    lookups_by_database: dict[str, dict[tuple[int, int, int], list[RefcatCandidate]]],
    selected_databases: set[str],
    catastro_cache: dict[str, str],
) -> tuple[int, int, list[str], list[EmptyRefcatIncident]]:
    header_row, header_values = find_header_row(sheet)
    columns = ensure_refcat_column(sheet, header_row, header_values)

    filled = 0
    skipped = 0
    warnings: list[str] = []
    incidents: list[EmptyRefcatIncident] = []

    for row in range(header_row + 1, sheet.max_row + 1):
        sector = parse_sector(sheet.cell(row, columns.sector).value)
        poligono = normalize_int(sheet.cell(row, columns.poligono).value)
        parcela_cell = sheet.cell(row, columns.parcela)
        parcela = normalize_int(parcela_cell.value)
        subparcela = normalize_subparcela(sheet.cell(row, columns.subparcela).value)

        refcat, warning = resolve_refcat_for_row(
            sector,
            poligono,
            parcela,
            subparcela,
            lookups_by_database,
            selected_databases,
        )
        sheet.cell(row, columns.refcat).value = refcat or None
        if refcat:
            filled += 1
            if warning:
                warnings.append(f"{sheet.title} fila {row}: {warning}")
        else:
            skipped += 1
            candidate_refcats = build_candidate_refcats(sector, poligono, parcela)
            catastro_refcat = resolve_catastro_refcat(
                candidate_refcats,
                catastro_cache,
            )
            incidents.append(
                EmptyRefcatIncident(
                    parcela=format_parcela_cell(parcela_cell.value, parcela_cell.number_format),
                    motivo=f"posible refcat {catastro_refcat}" if catastro_refcat else CATASTRO_REFCAT_NOT_FOUND,
                    sector=sector,
                    poligono=poligono,
                    parcela_num=parcela,
                    posibles_refcats=tuple(candidate_refcats),
                )
            )
            if warning:
                warnings.append(f"{sheet.title} fila {row}: {warning}")

    return filled, skipped, warnings, incidents


def default_output_path(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_con_refcat.xlsx")


def refcat_incidents_path() -> Path:
    return project_root() / "incidencias" / "refcats_vacios.txt"


def write_empty_refcat_incidents(incidents: list[EmptyRefcatIncident]) -> Path:
    path = refcat_incidents_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = []
    for incident in incidents:
        candidates = ", ".join(incident.posibles_refcats)
        detail = f"{incident.motivo}; posibles refcats: {candidates}" if candidates else incident.motivo
        lines.append(f"({incident.parcela}: {detail})")
    path.write_text(("\n".join(lines) + "\n") if lines else "", encoding="utf-8")
    return path


def xls_color_to_rgb(workbook: xlrd.book.Book, color_index: int | None) -> str | None:
    if color_index is None or color_index in {0, 64, 65, 32767}:
        return None
    rgb = workbook.colour_map.get(color_index)
    if not rgb:
        return None
    return "".join(f"{component:02X}" for component in rgb)


def xls_pattern_to_fill(workbook: xlrd.book.Book, xf: xlrd.formatting.XF) -> PatternFill:
    pattern = xf.background
    fill_rgb = xls_color_to_rgb(workbook, pattern.pattern_colour_index)
    background_rgb = xls_color_to_rgb(workbook, pattern.background_colour_index)
    if not fill_rgb and not background_rgb:
        return PatternFill(fill_type=None)
    return PatternFill(
        fill_type="solid" if pattern.fill_pattern else None,
        fgColor=fill_rgb or "FFFFFF",
        bgColor=background_rgb or fill_rgb or "FFFFFF",
    )


def xls_font_to_openpyxl(workbook: xlrd.book.Book, xf: xlrd.formatting.XF) -> Font:
    xls_font = workbook.font_list[xf.font_index]
    color = xls_color_to_rgb(workbook, xls_font.colour_index)
    return Font(
        name=xls_font.name or "Arial",
        sz=xls_font.height / 20 if xls_font.height else None,
        bold=bool(xls_font.bold),
        italic=bool(xls_font.italic),
        underline="single" if xls_font.underlined else None,
        strike=bool(xls_font.struck_out),
        color=color,
    )


def xls_side_to_openpyxl(workbook: xlrd.book.Book, line_style: int, color_index: int) -> Side:
    style_map = {
        0: None,
        1: "thin",
        2: "medium",
        3: "dashed",
        4: "dotted",
        5: "thick",
        6: "double",
        7: "hair",
        8: "mediumDashed",
        9: "dashDot",
        10: "mediumDashDot",
        11: "dashDotDot",
        12: "mediumDashDotDot",
        13: "slantDashDot",
    }
    return Side(
        style=style_map.get(line_style),
        color=xls_color_to_rgb(workbook, color_index),
    )


def xls_border_to_openpyxl(workbook: xlrd.book.Book, xf: xlrd.formatting.XF) -> Border:
    border = xf.border
    return Border(
        left=xls_side_to_openpyxl(workbook, border.left_line_style, border.left_colour_index),
        right=xls_side_to_openpyxl(workbook, border.right_line_style, border.right_colour_index),
        top=xls_side_to_openpyxl(workbook, border.top_line_style, border.top_colour_index),
        bottom=xls_side_to_openpyxl(workbook, border.bottom_line_style, border.bottom_colour_index),
    )


def xls_alignment_to_openpyxl(xf: xlrd.formatting.XF) -> Alignment:
    alignment = xf.alignment
    horizontal_map = {
        1: "left",
        2: "center",
        3: "right",
        4: "fill",
        5: "justify",
        6: "centerContinuous",
        7: "distributed",
    }
    vertical_map = {
        0: "top",
        1: "center",
        2: "bottom",
        3: "justify",
        4: "distributed",
    }
    return Alignment(
        horizontal=horizontal_map.get(alignment.hor_align),
        vertical=vertical_map.get(alignment.vert_align),
        wrap_text=bool(alignment.text_wrapped),
        text_rotation=alignment.rotation if 0 <= alignment.rotation <= 180 else 0,
        shrink_to_fit=bool(alignment.shrink_to_fit),
        indent=alignment.indent_level,
    )


def xls_number_format(workbook: xlrd.book.Book, xf: xlrd.formatting.XF) -> str:
    fmt = workbook.format_map.get(xf.format_key)
    return fmt.format_str if fmt and fmt.format_str else "General"


def xls_cell_value(workbook: xlrd.book.Book, sheet: xlrd.sheet.Sheet, row: int, col: int) -> Any:
    cell = sheet.cell(row, col)
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate.xldate_as_datetime(cell.value, workbook.datemode)
        except (ValueError, TypeError, OverflowError):
            return cell.value
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return ""
    return cell.value


def convert_xls_to_xlsx_copy(input_path: Path, output_path: Path) -> None:
    workbook_xls = xlrd.open_workbook(str(input_path), formatting_info=True)
    workbook_xlsx = Workbook()
    default_sheet = workbook_xlsx.active
    workbook_xlsx.remove(default_sheet)

    for sheet_xls in workbook_xls.sheets():
        sheet_xlsx = workbook_xlsx.create_sheet(title=sheet_xls.name[:31])

        for col_index, colinfo in sheet_xls.colinfo_map.items():
            letter = sheet_xlsx.cell(1, col_index + 1).column_letter
            sheet_xlsx.column_dimensions[letter].width = max(colinfo.width / 256, 1)

        for row_index, rowinfo in sheet_xls.rowinfo_map.items():
            if rowinfo.height:
                sheet_xlsx.row_dimensions[row_index + 1].height = rowinfo.height / 20

        for row_index in range(sheet_xls.nrows):
            for col_index in range(sheet_xls.ncols):
                target = sheet_xlsx.cell(row_index + 1, col_index + 1)
                target.value = xls_cell_value(workbook_xls, sheet_xls, row_index, col_index)

                xf = workbook_xls.xf_list[sheet_xls.cell_xf_index(row_index, col_index)]
                target.font = xls_font_to_openpyxl(workbook_xls, xf)
                target.fill = xls_pattern_to_fill(workbook_xls, xf)
                target.border = xls_border_to_openpyxl(workbook_xls, xf)
                target.alignment = xls_alignment_to_openpyxl(xf)
                target.number_format = xls_number_format(workbook_xls, xf)
                target.protection = Protection(locked=bool(xf.protection.cell_locked))

        for row_start, row_end, col_start, col_end in sheet_xls.merged_cells:
            sheet_xlsx.merge_cells(
                start_row=row_start + 1,
                end_row=row_end,
                start_column=col_start + 1,
                end_column=col_end,
            )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook_xlsx.save(output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Genera una copia XLSX con la columna refcat desde BBDD.")
    parser.add_argument("--input", default=str(default_input_path()), help="Excel .xls/.xlsx de entrada.")
    parser.add_argument("--output", default="", help="Excel .xlsx de salida. Por defecto crea *_con_refcat.xlsx.")
    parser.add_argument(
        "--database",
        "--databases",
        default="all",
        help="Bases a procesar: all, b1,b2,b3,b4,b5 o hidrasmart_is_b1,...",
    )
    parser.add_argument("--env", default="", help="Ruta opcional al .env de conexion MySQL.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = Path(args.input).expanduser().resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"No existe el Excel de entrada: {input_path}")
    if input_path.suffix.lower() not in {".xls", ".xlsx"}:
        raise ValueError(f"El input debe ser .xls o .xlsx. Recibido: {input_path}")

    output_path = Path(args.output).expanduser().resolve() if args.output else default_output_path(input_path)
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError(f"El output debe ser .xlsx. Recibido: {output_path}")
    if output_path == input_path:
        raise ValueError("El output no puede ser el mismo archivo que el input; este script modifica una copia.")

    selected_databases = parse_databases(args.database)
    env_path = resolve_env_file(args.env or None)
    env = load_env(env_path)

    lookups_by_database: dict[str, dict[tuple[int, int, int], list[RefcatCandidate]]] = {}
    for database in selected_databases:
        lookups_by_database[database] = fetch_refcat_candidates(env, database)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if input_path.suffix.lower() == ".xls":
        convert_xls_to_xlsx_copy(input_path, output_path)
    else:
        shutil.copy2(input_path, output_path)

    workbook = load_workbook(output_path)
    total_filled = 0
    total_skipped = 0
    warnings: list[str] = []
    incidents: list[EmptyRefcatIncident] = []
    catastro_cache: dict[str, str] = {}
    for sheet in workbook.worksheets:
        filled, skipped, sheet_warnings, sheet_incidents = update_sheet(
            sheet,
            lookups_by_database,
            set(selected_databases),
            catastro_cache,
        )
        total_filled += filled
        total_skipped += skipped
        warnings.extend(sheet_warnings)
        incidents.extend(sheet_incidents)
        print(f"{sheet.title}: refcat={filled}, vacios={skipped}")

    workbook.save(output_path)
    incidents_path = write_empty_refcat_incidents(incidents)

    print(f"Excel generado: {output_path}")
    print(f"BBDD procesadas: {', '.join(selected_databases)}")
    print(f"Refcats escritos: {total_filled}. Filas sin refcat: {total_skipped}.")
    print(f"Incidencias refcat vacio: {incidents_path}")
    if warnings:
        print("Avisos:")
        for warning in warnings[:100]:
            print(f"- {warning}")
        if len(warnings) > 100:
            print(f"- ... {len(warnings) - 100} avisos mas")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
