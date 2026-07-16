#!/usr/bin/env python3
"""Genera UPDATEs de campos descriptivos de ge_parcelas desde SHP y Excel."""

from __future__ import annotations

import os
import re
import ssl
import tempfile
import threading
import tkinter as tk
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import openpyxl
import pymysql
import shapefile
from dotenv import dotenv_values


DATABASES = ("hidrasmart_is_b1", "hidrasmart_is_b2", "hidrasmart_is_b3")
DEFAULT_TABLE = "ge_parcelas"
DEFAULT_TERMINO_MUNICIPAL = "ARGAMASILLA DE ALBA"
DEFAULT_ENCODING = "latin1"
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
CATASTRO_DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)


@dataclass(frozen=True)
class ShpParcel:
    refcat: str
    poligono: str
    parcela: str
    sector: str | None


@dataclass(frozen=True)
class ExcelParaje:
    parent_refcat: str
    paraje: str
    sector: str | None


@dataclass(frozen=True)
class ParcelUpdate:
    refcat: str
    poligono: str
    parcela: str
    paraje: str
    sector: str
    termino_municipal: str = DEFAULT_TERMINO_MUNICIPAL


@dataclass(frozen=True)
class MissingParcelRow:
    refcat: str
    poligono: str | None
    parcela: str | None
    paraje: str | None
    sector: str | None
    termino_municipal: str | None


@dataclass(frozen=True)
class CatastroFields:
    refcat: str
    poligono: str
    parcela: str
    paraje: str


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def script_dir() -> Path:
    return project_root() / "SHP a BBDD"


def default_parcelas_path() -> Path:
    local_shp = script_dir() / "parcelas" / "parcelas_actualizadas.SHP"
    if local_shp.exists():
        return local_shp
    return project_root() / "ficheros" / "Parcelas_Argamasilla" / "PARCELA.SHP"


def default_excel_path() -> Path:
    return project_root() / "ficheros" / "usuariosParcelasUsos.xlsx"


def normalize_refcat(value: Any) -> str:
    return "".join(ch for ch in str(value or "").strip().upper() if ch.isalnum())


def parent_refcat(value: Any) -> str:
    refcat = normalize_refcat(value)
    return refcat[:14] if len(refcat) >= 14 else refcat


def clean_text(value: Any) -> str:
    return " ".join(str(value or "").strip().split())


def blank_db_value(value: Any) -> bool:
    return clean_text(value) == ""


def normalize_excel_header(value: Any) -> str:
    text = clean_text(value)
    normalized = unicodedata.normalize("NFKD", text)
    without_marks = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_marks.lower()).strip()


def first_header_index(headers: dict[str, int], candidates: tuple[str, ...]) -> int | None:
    for candidate in candidates:
        pos = headers.get(normalize_excel_header(candidate))
        if pos is not None:
            return pos
    return None


def normalize_sector(value: Any) -> str | None:
    text = clean_text(value).upper()
    if not text:
        return None
    if text.startswith("SECTOR "):
        digits = "".join(ch for ch in text if ch.isdigit())
        return f"SECTOR {int(digits)}" if digits else text
    try:
        numeric = float(text.replace(",", "."))
    except ValueError:
        digits = "".join(ch for ch in text if ch.isdigit())
        return f"SECTOR {int(digits)}" if digits else text
    if numeric.is_integer():
        return f"SECTOR {int(numeric)}"
    return text


def sql_string(value: Any) -> str:
    text = str(value or "").strip()
    return "'" + text.replace("\\", "\\\\").replace("'", "''") + "'"


def validate_identifier(value: str, label: str) -> str:
    if not IDENT_RE.fullmatch(value):
        raise ValueError(f"{label} invalido para SQL: {value!r}")
    return value


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def children(element: ET.Element | None, name: str) -> list[ET.Element]:
    if element is None:
        return []
    return [child for child in list(element) if local_name(child.tag) == name]


def first_child(element: ET.Element | None, name: str) -> ET.Element | None:
    found = children(element, name)
    return found[0] if found else None


def find_path(element: ET.Element | None, *path: str) -> ET.Element | None:
    current = element
    for part in path:
        current = first_child(current, part)
        if current is None:
            return None
    return current


def text_path(element: ET.Element | None, *path: str) -> str:
    found = find_path(element, *path)
    return clean_text(found.text if found is not None else "")


def find_lorus(dt: ET.Element | None) -> ET.Element | None:
    for path in (("locs", "lors", "lorus"), ("locs", "lous", "lorus")):
        lorus = find_path(dt, *path)
        if lorus is not None:
            return lorus
    if dt is None:
        return None
    for element in dt.iter():
        if local_name(element.tag) == "lorus":
            return element
    return None


def zfill_digits(value: Any, width: int) -> str:
    digits = "".join(ch for ch in str(value or "") if ch.isdigit())
    return digits.zfill(width) if digits else ""


def poligono_parcela_from_refcat(refcat: str) -> tuple[str, str]:
    refcat = parent_refcat(refcat)
    if len(refcat) >= 14 and refcat[5:6].isalpha():
        poligono = refcat[6:9]
        parcela = refcat[9:14]
        if poligono.isdigit() and parcela.isdigit():
            return poligono.zfill(3), parcela.zfill(5)
    return "", ""


def build_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
    except ImportError:
        return ssl.create_default_context()
    return ssl.create_default_context(cafile=certifi.where())


def resolve_env_file(base_dir: Path) -> Path:
    candidates = (
        base_dir / ".env",
        base_dir.parent / ".env",
        project_root() / ".env",
        Path.cwd() / ".env",
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env junto al script ni en la raiz del proyecto.")


def load_env(base_dir: Path) -> tuple[dict[str, Any], Path]:
    env_file = resolve_env_file(base_dir)
    env = dotenv_values(env_file)

    host = env.get("AZURE_MYSQL_HOST")
    user = env.get("AZURE_MYSQL_USER") or env.get("USUARIO")
    password = env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE")
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST, AZURE_MYSQL_USER y AZURE_MYSQL_PASSWORD."
        )

    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env, env_file


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_flag = str(env.get("AZURE_MYSQL_SSL", "")).strip().lower() in {"1", "true", "yes", "on"}
    if not ssl_flag:
        return None, None

    pem_value = str(env.get("PEM_CERTIFICATE_DDBB", "") or "").strip()
    if not pem_value:
        return {}, None

    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        pem_text = pem_value.replace("\\n", "\n")
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        os.close(fd)
        Path(temp_path).write_text(pem_text, encoding="utf-8")
        return {"ca": temp_path}, temp_path

    return {"ca": pem_value}, None


def connect_mysql(env: dict[str, Any], database: str) -> tuple[pymysql.connections.Connection, str | None]:
    database = validate_identifier(database, "Base de datos")
    ssl_config, temp_pem = build_ssl_config(env)
    connection = pymysql.connect(
        host=env["_MYSQL_HOST"],
        port=int(env.get("AZURE_MYSQL_PORT", 3306)),
        user=env["_MYSQL_USER"],
        password=env["_MYSQL_PASSWORD"],
        database=database,
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor,
        ssl=ssl_config,
        connect_timeout=12,
        read_timeout=30,
        write_timeout=30,
    )
    return connection, temp_pem


def cleanup_temp_pem(temp_pem: str | None) -> None:
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def fetch_ge_parcelas_refcats(env: dict[str, Any], database: str) -> list[str]:
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT refCat
                FROM ge_parcelas
                WHERE refCat IS NOT NULL AND TRIM(refCat) <> ''
                ORDER BY refCat
                """
            )
            return list(dict.fromkeys(normalize_refcat(row.get("refCat")) for row in cursor.fetchall()))
    finally:
        if conn is not None:
            conn.close()
        cleanup_temp_pem(temp_pem)


def fetch_ge_parcelas_missing_rows(env: dict[str, Any], database: str, table: str) -> list[MissingParcelRow]:
    table = validate_identifier(table, "Tabla")
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database)
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT refCat, poligono, parcela, paraje, sector, terminoMunicipal
                FROM {table}
                WHERE refCat IS NOT NULL
                  AND TRIM(refCat) <> ''
                  AND (
                    poligono IS NULL OR TRIM(poligono) = ''
                    OR parcela IS NULL OR TRIM(parcela) = ''
                    OR paraje IS NULL OR TRIM(paraje) = ''
                    OR sector IS NULL OR TRIM(sector) = ''
                    OR terminoMunicipal IS NULL OR TRIM(terminoMunicipal) = ''
                  )
                ORDER BY refCat
                """
            )
            rows: list[MissingParcelRow] = []
            seen: set[str] = set()
            for row in cursor.fetchall():
                refcat = parent_refcat(row.get("refCat"))
                if not refcat or refcat in seen:
                    continue
                seen.add(refcat)
                rows.append(
                    MissingParcelRow(
                        refcat=refcat,
                        poligono=clean_text(row.get("poligono")) or None,
                        parcela=clean_text(row.get("parcela")) or None,
                        paraje=clean_text(row.get("paraje")) or None,
                        sector=clean_text(row.get("sector")) or None,
                        termino_municipal=clean_text(row.get("terminoMunicipal")) or None,
                    )
                )
            return rows
    finally:
        if conn is not None:
            conn.close()
        cleanup_temp_pem(temp_pem)


def find_shp_file(path: Path) -> Path:
    path = path.expanduser()
    if path.is_file():
        return path
    if path.is_dir():
        candidates = sorted([*path.glob("*.SHP"), *path.glob("*.shp")])
        if len(candidates) == 1:
            return candidates[0]
        if not candidates:
            raise FileNotFoundError(f"No se encontro ningun SHP en {path}")
        raise ValueError(f"Hay varios SHP en {path}; selecciona el fichero concreto.")
    raise FileNotFoundError(f"No existe la ruta SHP: {path}")


def field_by_normalized_name(fields: list[str], *candidates: str) -> str | None:
    normalized_fields = {normalize_excel_header(field): field for field in fields}
    for candidate in candidates:
        found = normalized_fields.get(normalize_excel_header(candidate))
        if found:
            return found
    return None


def load_shp_parcels(path: Path, encoding: str) -> tuple[dict[str, ShpParcel], str]:
    shp_path = find_shp_file(path)
    parcels: dict[str, ShpParcel] = {}
    skipped = 0
    duplicates = 0

    with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
        fields = [field[0] for field in reader.fields[1:]]
        refcat_field = field_by_normalized_name(fields, "REFCAT", "refcat")
        poligono_field = field_by_normalized_name(fields, "MASA", "poligono")
        parcela_field = field_by_normalized_name(fields, "PARCELA", "parcela")
        sector_field = field_by_normalized_name(fields, "Sector", "sector")

        missing = [
            label
            for label, field in (
                ("REFCAT", refcat_field),
                ("MASA/poligono", poligono_field),
                ("PARCELA", parcela_field),
            )
            if field is None
        ]
        if missing:
            raise ValueError(f"Faltan campos en {shp_path.name}: {', '.join(missing)}")

        for shape_record in reader.iterShapeRecords():
            row = dict(zip(fields, shape_record.record))
            refcat = parent_refcat(row.get(refcat_field))
            poligono = clean_text(row.get(poligono_field))
            parcela = clean_text(row.get(parcela_field))
            sector = normalize_sector(row.get(sector_field)) if sector_field else None
            if not refcat or not poligono or not parcela:
                skipped += 1
                continue
            if refcat in parcels:
                duplicates += 1
                continue
            parcels[refcat] = ShpParcel(refcat=refcat, poligono=poligono, parcela=parcela, sector=sector)

    status = (
        f"SHP: {shp_path}. parcelas utilizables: {len(parcels)} "
        f"(ignoradas: {skipped}, duplicadas: {duplicates}, campo sector: {'si' if sector_field else 'no'})."
    )
    return parcels, status


def load_excel_parajes(path: Path) -> tuple[dict[str, ExcelParaje], str]:
    if not path.exists():
        raise FileNotFoundError(f"No existe el Excel: {path}")

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        raise ValueError(f"{path.name} no tiene cabecera")

    headers: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in headers:
            headers[normalized] = i

    refcat_idx = first_header_index(headers, ("refcat", "refcat parcela", "refcatparcela"))
    paraje_idx = first_header_index(headers, ("paraje",))
    sector_idx = first_header_index(headers, ("sector",))
    if refcat_idx is None or paraje_idx is None:
        raise ValueError(f"{path.name} debe contener columnas refcat y paraje")

    parajes: dict[str, ExcelParaje] = {}
    skipped = 0
    duplicates = 0
    conflicts = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        refcat = parent_refcat(row[refcat_idx] if refcat_idx < len(row) else None)
        paraje = clean_text(row[paraje_idx] if paraje_idx < len(row) else "").upper()
        sector = normalize_sector(row[sector_idx] if sector_idx is not None and sector_idx < len(row) else None)

        if not refcat or not paraje:
            skipped += 1
            continue

        existing = parajes.get(refcat)
        if existing is not None:
            duplicates += 1
            if existing.paraje != paraje:
                conflicts += 1
            continue

        parajes[refcat] = ExcelParaje(parent_refcat=refcat, paraje=paraje, sector=sector)

    status = (
        f"Excel: {path}. parajes por refcat padre: {len(parajes)} "
        f"(ignoradas: {skipped}, duplicadas: {duplicates}, conflictos: {conflicts})."
    )
    return parajes, status


def catastro_fields_from_dt(refcat: str, dt: ET.Element | None) -> CatastroFields | None:
    lorus = find_lorus(dt)
    cpp = first_child(lorus, "cpp")
    poligono = zfill_digits(text_path(cpp, "cpo"), 3)
    parcela = zfill_digits(text_path(cpp, "cpa"), 5)
    if not poligono or not parcela:
        poligono, parcela = poligono_parcela_from_refcat(refcat)

    paraje = clean_text(text_path(lorus, "npa")).upper()
    if not poligono or not parcela:
        return None

    return CatastroFields(refcat=parent_refcat(refcat), poligono=poligono, parcela=parcela, paraje=paraje)


def parse_catastro_fields(refcat: str, xml_text: str) -> tuple[CatastroFields | None, str | None]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return None, f"XML invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [error for error in errors if error]
    if errors:
        return None, "; ".join(errors)

    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        fields = catastro_fields_from_dt(refcat, first_child(first_child(bico, "bi"), "dt"))
        if fields is not None:
            return fields, None

    for candidate in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        fields = catastro_fields_from_dt(refcat, first_child(candidate, "dt"))
        if fields is not None:
            return fields, None

    return None, "Catastro no devolvio poligono/parcela validos"


def fetch_catastro_fields(refcat: str, timeout: float = 12.0) -> tuple[CatastroFields | None, str | None]:
    refcat = parent_refcat(refcat)
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': refcat})}"
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Campos-GeParcelas/1.0"})

    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
            xml_text = response.read().decode("utf-8", errors="replace")
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return None, f"error HTTP: {exc}"

    return parse_catastro_fields(refcat, xml_text)


def build_updates(
    db_refcats: list[str],
    shp_parcels: dict[str, ShpParcel],
    excel_parajes: dict[str, ExcelParaje],
) -> tuple[list[ParcelUpdate], list[str]]:
    updates: list[ParcelUpdate] = []
    warnings: list[str] = []
    missing_shp = 0
    missing_paraje = 0
    missing_sector = 0

    for raw_refcat in db_refcats:
        refcat = parent_refcat(raw_refcat)
        parcel = shp_parcels.get(refcat)
        excel_row = excel_parajes.get(refcat)

        if parcel is None:
            missing_shp += 1
            continue
        if excel_row is None:
            missing_paraje += 1
            continue

        sector = parcel.sector or excel_row.sector
        if not sector:
            missing_sector += 1
            continue

        updates.append(
            ParcelUpdate(
                refcat=refcat,
                poligono=parcel.poligono,
                parcela=parcel.parcela,
                paraje=excel_row.paraje,
                sector=sector,
            )
        )

    if missing_shp:
        warnings.append(f"{missing_shp} refCat de BBDD no aparecen en el SHP de parcelas.")
    if missing_paraje:
        warnings.append(f"{missing_paraje} refCat de BBDD no tienen paraje en el Excel.")
    if missing_sector:
        warnings.append(f"{missing_sector} refCat no tienen sector en SHP ni Excel.")

    updates.sort(key=lambda item: item.refcat)
    return updates, warnings


def build_catastro_update_statement(row: MissingParcelRow, fields: CatastroFields, table: str) -> str | None:
    table = validate_identifier(table, "Tabla")
    assignments: list[str] = []

    if blank_db_value(row.poligono) and fields.poligono:
        assignments.append(f"poligono = {sql_string(fields.poligono)}")
    if blank_db_value(row.parcela) and fields.parcela:
        assignments.append(f"parcela = {sql_string(fields.parcela)}")
    if blank_db_value(row.paraje) and fields.paraje:
        assignments.append(f"paraje = {sql_string(fields.paraje)}")
    if blank_db_value(row.termino_municipal):
        assignments.append(f"terminoMunicipal = {sql_string(DEFAULT_TERMINO_MUNICIPAL)}")

    if not assignments:
        return None

    return f"UPDATE {table} SET {', '.join(assignments)} WHERE refCat = {sql_string(row.refcat)};"


def build_catastro_delete_statement(row: MissingParcelRow, table: str) -> str:
    table = validate_identifier(table, "Tabla")
    return f"DELETE FROM {table} WHERE refCat = {sql_string(row.refcat)};"


def catastro_error_means_not_found(error: str | None) -> bool:
    if not error:
        return False

    normalized = unicodedata.normalize("NFKD", error.lower())
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    normalized = re.sub(r"\s+", " ", normalized)

    if normalized.startswith("error http") or normalized.startswith("xml invalido"):
        return False

    not_found_markers = (
        "no existe",
        "inexistente",
        "no se ha encontrado",
        "no se encontraron",
        "no hay ningun",
        "no hay datos",
    )
    return any(marker in normalized for marker in not_found_markers)


def build_catastro_sql(database: str, table: str, statements: list[str]) -> str:
    database = validate_identifier(database, "Base de datos")
    validate_identifier(table, "Tabla")
    lines = [
        f"USE `{database}`;",
        "START TRANSACTION;",
        "",
    ]
    lines.extend(statements)
    lines.extend(["", "COMMIT;", ""])
    return "\n".join(lines)


def build_update_statement(update: ParcelUpdate, table: str = DEFAULT_TABLE) -> str:
    table = validate_identifier(table, "Tabla")
    assignments = [
        f"poligono = {sql_string(update.poligono)}",
        f"parcela = {sql_string(update.parcela)}",
        f"paraje = {sql_string(update.paraje)}",
        f"sector = {sql_string(update.sector)}",
        f"terminoMunicipal = {sql_string(update.termino_municipal)}",
    ]
    return f"UPDATE {table} SET {', '.join(assignments)} WHERE refCat = {sql_string(update.refcat)};"


def build_sql(database: str, updates: list[ParcelUpdate], table: str = DEFAULT_TABLE) -> str:
    database = validate_identifier(database, "Base de datos")
    lines = [
        f"USE `{database}`;",
        "START TRANSACTION;",
        "",
    ]
    lines.extend(build_update_statement(update, table) for update in updates)
    lines.extend(["", "COMMIT;", ""])
    return "\n".join(lines)


class UpdatesGeParcelasWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("UPDATE ge_parcelas desde SHP y Excel")
        self.root.geometry("1180x760")
        self.root.minsize(980, 640)

        self.env, self.env_file = load_env(script_dir())
        self.shp_var = tk.StringVar(value=str(default_parcelas_path()))
        self.excel_var = tk.StringVar(value=str(default_excel_path()))
        self.encoding_var = tk.StringVar(value=DEFAULT_ENCODING)
        self.table_var = tk.StringVar(value=DEFAULT_TABLE)
        self.database_var = tk.StringVar(value=DATABASES[0])
        self.status_var = tk.StringVar(value=f".env: {self.env_file}")
        self.last_sql = ""

        self._build_ui()

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        form = ttk.Frame(self.root, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)
        form.columnconfigure(4, weight=1)

        ttk.Label(form, text="Base de datos").grid(row=0, column=0, sticky="w", pady=4)
        db_combo = ttk.Combobox(form, textvariable=self.database_var, values=DATABASES, state="readonly")
        db_combo.grid(row=0, column=1, sticky="ew", padx=(8, 12), pady=4)

        ttk.Label(form, text="Tabla").grid(row=0, column=3, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.table_var).grid(row=0, column=4, sticky="ew", padx=(8, 12), pady=4)

        self._add_path_row(form, "SHP parcelas", self.shp_var, 1, self.select_shp)
        self._add_path_row(form, "Excel parajes", self.excel_var, 2, self.select_excel)

        ttk.Label(form, text="Encoding SHP").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.encoding_var, width=14).grid(
            row=3, column=1, sticky="w", padx=(8, 12), pady=4
        )

        actions = ttk.Frame(form)
        actions.grid(row=3, column=3, columnspan=3, sticky="e", pady=4)
        ttk.Button(actions, text="Probar conexion", command=self.start_test_connection).pack(side="left")
        ttk.Button(actions, text="Generar UPDATEs", command=self.start_generate_sql).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="Nulos desde Catastro", command=self.start_generate_catastro_sql).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(actions, text="Copiar SQL", command=self.copy_sql).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="Guardar SQL...", command=self.save_sql).pack(side="left", padx=(8, 0))

        output_frame = ttk.Frame(self.root, padding=(12, 0, 12, 8))
        output_frame.grid(row=1, column=0, sticky="nsew")
        output_frame.columnconfigure(0, weight=1)
        output_frame.rowconfigure(0, weight=1)

        self.output = tk.Text(output_frame, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(output_frame, orient="vertical", command=self.output.yview)
        x_scroll = ttk.Scrollbar(output_frame, orient="horizontal", command=self.output.xview)
        self.output.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.output.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        ttk.Label(self.root, textvariable=self.status_var, anchor="w", justify="left", padding=(12, 4)).grid(
            row=2, column=0, sticky="ew"
        )

    def _add_path_row(
        self,
        parent: ttk.Frame,
        label: str,
        variable: tk.StringVar,
        row: int,
        command: Any,
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable).grid(
            row=row, column=1, columnspan=4, sticky="ew", padx=(8, 12), pady=4
        )
        ttk.Button(parent, text="Buscar...", command=command).grid(row=row, column=5, sticky="ew", pady=4)

    def select_shp(self) -> None:
        current = Path(self.shp_var.get()).expanduser()
        initial_dir = current.parent if current.is_file() else current
        selected = filedialog.askopenfilename(
            title="Selecciona SHP de parcelas",
            initialdir=str(initial_dir if initial_dir.exists() else script_dir()),
            filetypes=(("Shapefile", "*.shp *.SHP"), ("Todos", "*.*")),
        )
        if selected:
            self.shp_var.set(selected)

    def select_excel(self) -> None:
        current = Path(self.excel_var.get()).expanduser()
        selected = filedialog.askopenfilename(
            title="Selecciona usuariosParcelasUsos.xlsx",
            initialdir=str(current.parent if current.parent.exists() else project_root()),
            filetypes=(("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")),
        )
        if selected:
            self.excel_var.set(selected)

    def start_test_connection(self) -> None:
        database = self.database_var.get().strip()
        self._run_background(lambda: self.test_connection(database))

    def start_generate_sql(self) -> None:
        database = self.database_var.get().strip()
        table = self.table_var.get().strip() or DEFAULT_TABLE
        shp_path = Path(self.shp_var.get()).expanduser()
        excel_path = Path(self.excel_var.get()).expanduser()
        encoding = self.encoding_var.get().strip() or DEFAULT_ENCODING
        self._run_background(lambda: self.generate_sql(database, table, shp_path, excel_path, encoding))

    def start_generate_catastro_sql(self) -> None:
        database = self.database_var.get().strip()
        table = self.table_var.get().strip() or DEFAULT_TABLE
        self._run_background(lambda: self.generate_catastro_sql(database, table))

    def _run_background(self, target: Any) -> None:
        thread = threading.Thread(target=target, daemon=True)
        thread.start()

    def set_status(self, text: str) -> None:
        self.root.after(0, lambda: self.status_var.set(text))

    def set_output(self, text: str) -> None:
        def update() -> None:
            self.output.delete("1.0", tk.END)
            self.output.insert("1.0", text)

        self.root.after(0, update)

    def append_output(self, text: str) -> None:
        def update() -> None:
            self.output.insert(tk.END, text)
            self.output.see(tk.END)

        self.root.after(0, update)

    def test_connection(self, database: str) -> None:
        try:
            refcats = fetch_ge_parcelas_refcats(self.env, database)
        except Exception as exc:
            error = str(exc)
            self.root.after(0, lambda: messagebox.showerror("Error de conexion", error))
            self.set_status("Error al conectar con la base de datos.")
            return

        self.set_status(f"Conexion correcta: {database}. ge_parcelas con refCat: {len(refcats)}.")

    def generate_sql(self, database: str, table: str, shp_path: Path, excel_path: Path, encoding: str) -> None:
        self.set_status("Generando UPDATEs...")

        try:
            db_refcats = fetch_ge_parcelas_refcats(self.env, database)
            shp_parcels, shp_status = load_shp_parcels(shp_path, encoding)
            excel_parajes, excel_status = load_excel_parajes(excel_path)
            updates, warnings = build_updates(db_refcats, shp_parcels, excel_parajes)
            sql = build_sql(database, updates, table)
        except Exception as exc:
            error = str(exc)
            self.root.after(0, lambda: messagebox.showerror("Error", error))
            self.set_status("Error al generar UPDATEs.")
            return

        self.last_sql = sql
        self.set_output(sql)
        status_lines = [
            f".env: {self.env_file}",
            f"BBDD: {database}. refCat leidos de ge_parcelas: {len(db_refcats)}.",
            shp_status,
            excel_status,
            f"UPDATEs generados: {len(updates)}.",
            *warnings,
        ]
        self.set_status("\n".join(status_lines))

    def generate_catastro_sql(self, database: str, table: str) -> None:
        self.set_status("Consultando ge_parcelas con campos nulos...")

        try:
            rows = fetch_ge_parcelas_missing_rows(self.env, database, table)
            database = validate_identifier(database, "Base de datos")
            table = validate_identifier(table, "Tabla")
        except Exception as exc:
            error = str(exc)
            self.root.after(0, lambda: messagebox.showerror("Error de conexion", error))
            self.set_status("Error al consultar ge_parcelas con campos nulos.")
            return

        statements: list[str] = []
        update_count = 0
        delete_count = 0
        api_errors = 0
        without_updates = 0
        sector_missing = 0
        header = f"USE `{database}`;\nSTART TRANSACTION;\n\n"
        self.last_sql = header
        self.set_output(header)

        for index, row in enumerate(rows, start=1):
            if blank_db_value(row.sector):
                sector_missing += 1

            if index == 1 or index % 10 == 0:
                self.set_status(
                    f"Consultando Catastro: {index}/{len(rows)} refCat... "
                    f"UPDATEs: {update_count}. DELETEs: {delete_count}."
                )

            fields, error = fetch_catastro_fields(row.refcat)
            if fields is None:
                if catastro_error_means_not_found(error):
                    statement = build_catastro_delete_statement(row, table)
                    statements.append(statement)
                    delete_count += 1
                    self.last_sql += statement + "\n"
                    self.append_output(statement + "\n")
                    continue
                api_errors += 1
                continue

            statement = build_catastro_update_statement(row, fields, table)
            if statement is None:
                without_updates += 1
                continue

            statements.append(statement)
            update_count += 1
            self.last_sql += statement + "\n"
            self.append_output(statement + "\n")

        footer = "\nCOMMIT;\n"
        self.last_sql += footer
        self.append_output(footer)

        status_lines = [
            f".env: {self.env_file}",
            f"BBDD: {database}. Filas con algun campo nulo/vacio: {len(rows)}.",
            f"UPDATEs desde Catastro generados: {update_count}.",
            f"DELETEs por refCat inexistente en Catastro: {delete_count}.",
            f"Filas con sector nulo/vacio: {sector_missing}. Catastro no devuelve sector; no se actualiza.",
            f"Filas sin cambios aplicables: {without_updates}.",
            f"Errores temporales o respuestas no concluyentes de Catastro: {api_errors}.",
            f"terminoMunicipal nulo/vacio se fija siempre a {DEFAULT_TERMINO_MUNICIPAL}.",
        ]
        self.set_status("\n".join(status_lines))

    def current_sql(self) -> str:
        return self.output.get("1.0", tk.END).strip()

    def copy_sql(self) -> None:
        sql = self.current_sql()
        if not sql:
            messagebox.showwarning("Sin SQL", "Primero genera UPDATEs.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(sql)
        self.status_var.set("SQL copiado al portapapeles.")

    def save_sql(self) -> None:
        sql = self.current_sql()
        if not sql:
            messagebox.showwarning("Sin SQL", "Primero genera UPDATEs.")
            return

        database = self.database_var.get().strip() or "hidrasmart"
        selected = filedialog.asksaveasfilename(
            title="Guardar SQL",
            initialdir=str(script_dir() / "sql_updates_ge_parcelas"),
            initialfile=f"updates_campos_ge_parcelas_{database}.sql",
            defaultextension=".sql",
            filetypes=(("SQL", "*.sql"), ("Texto", "*.txt"), ("Todos", "*.*")),
        )
        if not selected:
            return

        output_path = Path(selected)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(sql + "\n", encoding="utf-8")
        self.status_var.set(f"SQL guardado en: {output_path}")


def main() -> int:
    root = tk.Tk()
    try:
        UpdatesGeParcelasWindow(root)
    except Exception as exc:
        messagebox.showerror("Error inicializando", str(exc))
        return 1
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
