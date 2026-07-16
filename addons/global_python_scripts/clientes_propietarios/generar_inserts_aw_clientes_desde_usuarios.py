#!/usr/bin/env python3
"""Genera INSERTs de aw_clientes desde el Excel de usuarios.

No modifica la base de datos. Solo consulta hidrasmart_is.aw_clientes para
detectar clientes ya existentes por idCliente o, como fallback, por DNI.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
import os
import re
import tempfile
import unicodedata
from typing import Any, Iterable

import pymysql
import xlrd
from dotenv import dotenv_values


CENTRAL_DB = "hidrasmart_is"
TABLE_NAME = "aw_clientes"

HEADER_ALIASES = {
    "id_cliente": ("numero de usuario", "n usuario", "n de usuario", "idcliente", "id cliente"),
    "nombre": ("nombre",),
    "apellidos": ("apellidos",),
    "direccion": ("direccion",),
    "poblacion": ("poblacion", "localidad"),
    "cp": ("cp", "codigo postal"),
    "telefono": ("telefono",),
    "segundo_telefono": ("segundo telefono", "telefono 2"),
    "movil": ("movil", "celular"),
    "email": ("email", "correo"),
    "dni": ("nif", "dni"),
    "votos": ("votos",),
    "comentarios": ("comentarios", "observaciones"),
    "sat": ("sat",),
    "id_contable": ("identificador contable", "id contable"),
    "forma_pago": ("forma de pago",),
    "cuenta_corriente": ("cuenta corriente",),
    "grupos_gestion": ("grupos gestion",),
}

STREET_TYPES = {
    "C": "CALLE",
    "C.": "CALLE",
    "C/": "CALLE",
    "CALLE": "CALLE",
    "CL": "CALLE",
    "AV": "AVENIDA",
    "AV.": "AVENIDA",
    "AVDA": "AVENIDA",
    "AVDA.": "AVENIDA",
    "AVENIDA": "AVENIDA",
    "PL": "PLAZA",
    "PZA": "PLAZA",
    "PLAZA": "PLAZA",
    "PASEO": "PASEO",
    "PS": "PASEO",
    "CAMINO": "CAMINO",
    "CMNO": "CAMINO",
    "CTRA": "CARRETERA",
    "CARRETERA": "CARRETERA",
    "TRAVESIA": "TRAVESIA",
}

INSERT_COLUMNS = [
    "idCliente",
    "nombre",
    "apellidos",
    "dni",
    "telefono",
    "segundoTelefono",
    "movil",
    "email",
    "fechaAlta",
    "fechaBaja",
    "dirCodigoPostal",
    "dirLocalidad",
    "dirNumero",
    "dirTipo",
    "dirNombre",
    "dirBloque",
    "dirEscalera",
    "dirPiso",
    "SAT",
    "idContable",
    "formaPago",
    "cuentaCorriente",
    "gruposGestion",
    "comentarios",
    "votos",
]


@dataclass(frozen=True)
class AwClienteRow:
    id_cliente: int
    nombre: str
    apellidos: str | None
    dni: str
    telefono: str | None
    segundo_telefono: str | None
    movil: str | None
    email: str | None
    dir_codigo_postal: int
    dir_localidad: str
    dir_numero: int
    dir_tipo: str
    dir_nombre: str
    dir_bloque: str | None
    dir_escalera: str | None
    dir_piso: str | None
    sat: int
    id_contable: int | None
    forma_pago: str | None
    cuenta_corriente: str | None
    grupos_gestion: str | None
    comentarios: str | None
    votos: int


def clean_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    text = text.replace("_x000D_", " ").strip()
    if not text:
        return None
    return re.sub(r"\s+", " ", text)


def normalize_header(value: Any) -> str:
    text = clean_text(value) or ""
    normalized = unicodedata.normalize("NFKD", text)
    without_marks = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_marks.lower()).strip()


def normalize_int(value: Any) -> int | None:
    text = clean_text(value)
    if text is None:
        return None
    digits = "".join(ch for ch in text if ch.isdigit())
    if not digits:
        return None
    return int(digits)


def normalize_phone(value: Any) -> str | None:
    text = clean_text(value)
    if text is None:
        return None
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        return text.split(".", 1)[0]
    return text


def normalize_dni_key(value: Any) -> str | None:
    text = clean_text(value)
    if text is None:
        return None
    key = re.sub(r"[\s.-]+", "", text).upper()
    return key or None


def split_address(address_raw: Any) -> dict[str, Any]:
    address = clean_text(address_raw) or "SIN DIRECCION"
    upper = address.upper()
    left, right = upper, ""
    if "," in upper:
        left, right = [chunk.strip() for chunk in upper.split(",", 1)]

    left_parts = left.split()
    first = re.sub(r"[^A-Z/.]", "", left_parts[0]) if left_parts else ""
    street_type = STREET_TYPES.get(first, "CALLE")
    if first in STREET_TYPES and len(left_parts) > 1:
        street_name = " ".join(left_parts[1:])
    else:
        street_name = left

    number_source = f"{right} {upper}".strip()
    number_match = re.search(r"(?:N[ºO]?\s*)?(\d{1,5})", number_source)
    street_number = int(number_match.group(1)) if number_match else 0

    block = None
    stair = None
    floor = None
    block_match = re.search(r"\b(?:BLQ|BLOQUE|PORTAL)\s*([A-Z0-9-]+)", upper)
    if block_match:
        block = block_match.group(1)
    stair_match = re.search(r"\b(?:ESC|ESCALERA)\s*([A-Z0-9-]+)", upper)
    if stair_match:
        stair = stair_match.group(1)
    floor_match = re.search(r"\b(?:PISO|BAJO|ENT|ATICO|ÁTICO|\d+º\s*[A-Z]?)\b", upper)
    if floor_match:
        floor = floor_match.group(0)

    return {
        "dir_numero": street_number,
        "dir_tipo": street_type,
        "dir_nombre": street_name[:45],
        "dir_bloque": block,
        "dir_escalera": stair,
        "dir_piso": floor,
    }


def build_cliente_row(row: dict[str, Any]) -> AwClienteRow | None:
    client_id = normalize_int(row.get("id_cliente"))
    if client_id is None or client_id <= 0:
        return None

    nombre = clean_text(row.get("nombre"))
    apellidos = clean_text(row.get("apellidos"))
    if nombre is None and apellidos is not None:
        nombre = apellidos
        apellidos = None
    address = split_address(row.get("direccion"))

    return AwClienteRow(
        id_cliente=client_id,
        nombre=nombre or "SIN_NOMBRE",
        apellidos=apellidos,
        dni=clean_text(row.get("dni")) or "SIN_DNI",
        telefono=normalize_phone(row.get("telefono")),
        segundo_telefono=normalize_phone(row.get("segundo_telefono")),
        movil=normalize_phone(row.get("movil")),
        email=clean_text(row.get("email")),
        dir_codigo_postal=normalize_int(row.get("cp")) or 0,
        dir_localidad=clean_text(row.get("poblacion")) or "SIN_LOCALIDAD",
        dir_numero=address["dir_numero"],
        dir_tipo=address["dir_tipo"],
        dir_nombre=address["dir_nombre"] or "SIN_DIRECCION",
        dir_bloque=address["dir_bloque"],
        dir_escalera=address["dir_escalera"],
        dir_piso=address["dir_piso"],
        sat=normalize_int(row.get("sat")) or 0,
        id_contable=normalize_int(row.get("id_contable")),
        forma_pago=clean_text(row.get("forma_pago")),
        cuenta_corriente=clean_text(row.get("cuenta_corriente")),
        grupos_gestion=clean_text(row.get("grupos_gestion")),
        comentarios=clean_text(row.get("comentarios")),
        votos=normalize_int(row.get("votos")) or 0,
    )


def read_excel_clientes(path: Path) -> tuple[dict[int, AwClienteRow], list[str], int]:
    workbook = xlrd.open_workbook(path)
    sheet = workbook.sheet_by_index(0)
    if sheet.nrows < 1:
        raise ValueError(f"{path} no tiene cabecera.")

    header_index: dict[str, int] = {}
    for col in range(sheet.ncols):
        header = normalize_header(sheet.cell_value(0, col))
        if header and header not in header_index:
            header_index[header] = col

    def col_for(field: str) -> int | None:
        for alias in HEADER_ALIASES[field]:
            pos = header_index.get(alias)
            if pos is not None:
                return pos
        return None

    required = {"id_cliente": col_for("id_cliente"), "dni": col_for("dni")}
    missing = [field for field, pos in required.items() if pos is None]
    if missing:
        raise ValueError("Faltan columnas obligatorias en el Excel: " + ", ".join(missing))

    field_columns = {field: col_for(field) for field in HEADER_ALIASES}
    rows: dict[int, AwClienteRow] = {}
    warnings: list[str] = []
    skipped = 0

    for row_idx in range(1, sheet.nrows):
        raw_row = {
            field: sheet.cell_value(row_idx, col) if col is not None else None
            for field, col in field_columns.items()
        }
        cliente = build_cliente_row(raw_row)
        if cliente is None:
            skipped += 1
            continue
        previous = rows.get(cliente.id_cliente)
        if previous is not None and previous != cliente:
            warnings.append(
                f"Fila {row_idx + 1}: idCliente {cliente.id_cliente} repetido; se conserva la primera aparicion."
            )
            continue
        rows[cliente.id_cliente] = cliente

    return rows, warnings, skipped


def resolve_env_file(base_dir: Path) -> Path:
    candidates = [base_dir / ".env", base_dir.parent / ".env", Path.cwd() / ".env"]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env en la raiz del repo ni en el directorio actual.")


def load_env(base_dir: Path) -> tuple[dict[str, Any], Path]:
    env_file = resolve_env_file(base_dir)
    env = dict(dotenv_values(env_file))
    host = env.get("AZURE_MYSQL_HOST")
    user = env.get("AZURE_MYSQL_USER") or env.get("USUARIO")
    password = env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE")
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD."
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


def connect_mysql(env: dict[str, Any], database: str | None = None) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "cursorclass": pymysql.cursors.DictCursor,
        "ssl": ssl_config,
        "connect_timeout": int(env.get("MYSQL_CONNECT_TIMEOUT", 10)),
        "read_timeout": int(env.get("MYSQL_READ_TIMEOUT", 60)),
        "write_timeout": int(env.get("MYSQL_WRITE_TIMEOUT", 60)),
    }
    if database:
        kwargs["database"] = database
    return pymysql.connect(**kwargs), temp_pem


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def sql_identifier(name: str) -> str:
    if not re.fullmatch(r"[A-Za-z0-9_]+", name):
        raise ValueError(f"Identificador SQL no permitido: {name}")
    return f"`{name}`"


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, int):
        return str(value)
    text = str(value).strip()
    if not text:
        return "NULL"
    return "'" + text.replace("'", "''") + "'"


def fetch_aw_clientes(connection: pymysql.connections.Connection, schema: str) -> tuple[set[int], dict[str, int]]:
    with connection.cursor() as cursor:
        cursor.execute(f"SELECT idCliente, dni FROM {sql_identifier(schema)}.{sql_identifier(TABLE_NAME)}")
        existing_ids: set[int] = set()
        existing_dnis: dict[str, int] = {}
        for row in cursor.fetchall():
            client_id = normalize_int(row.get("idCliente"))
            dni_key = normalize_dni_key(row.get("dni"))
            if client_id is not None:
                existing_ids.add(client_id)
                if dni_key:
                    existing_dnis.setdefault(dni_key, client_id)
    return existing_ids, existing_dnis


def fetch_table_columns(connection: pymysql.connections.Connection, schema: str) -> list[str]:
    with connection.cursor() as cursor:
        cursor.execute(
            """
            SELECT COLUMN_NAME
            FROM information_schema.COLUMNS
            WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
            ORDER BY ORDINAL_POSITION
            """,
            [schema, TABLE_NAME],
        )
        return [str(row["COLUMN_NAME"]) for row in cursor.fetchall()]


def validate_insert_columns(live_columns: Iterable[str]) -> list[str]:
    by_lower = {column.lower(): column for column in live_columns}
    missing = [column for column in INSERT_COLUMNS if column.lower() not in by_lower]
    if missing:
        raise ValueError(f"Faltan columnas en {CENTRAL_DB}.{TABLE_NAME}: {', '.join(missing)}")
    return [by_lower[column.lower()] for column in INSERT_COLUMNS]


def row_values(row: AwClienteRow) -> list[str]:
    return [
        sql_literal(row.id_cliente),
        sql_literal(row.nombre),
        sql_literal(row.apellidos),
        sql_literal(row.dni),
        sql_literal(row.telefono),
        sql_literal(row.segundo_telefono),
        sql_literal(row.movil),
        sql_literal(row.email),
        "CURDATE()",
        "NULL",
        sql_literal(row.dir_codigo_postal),
        sql_literal(row.dir_localidad),
        sql_literal(row.dir_numero),
        sql_literal(row.dir_tipo),
        sql_literal(row.dir_nombre),
        sql_literal(row.dir_bloque),
        sql_literal(row.dir_escalera),
        sql_literal(row.dir_piso),
        sql_literal(row.sat),
        sql_literal(row.id_contable),
        sql_literal(row.forma_pago),
        sql_literal(row.cuenta_corriente),
        sql_literal(row.grupos_gestion),
        sql_literal(row.comentarios),
        sql_literal(row.votos),
    ]


def build_insert_sql(schema: str, columns: list[str], rows: list[AwClienteRow]) -> str:
    if not rows:
        return "-- No hay clientes nuevos para insertar."
    column_sql = ", ".join(sql_identifier(column) for column in columns)
    values_sql = ",\n".join("(" + ", ".join(row_values(row)) + ")" for row in rows)
    return f"INSERT INTO {sql_identifier(schema)}.{sql_identifier(TABLE_NAME)} ({column_sql})\nVALUES\n{values_sql};"


def write_output(
    output_path: Path,
    excel_path: Path,
    env_file: Path,
    all_rows: dict[int, AwClienteRow],
    insert_rows: list[AwClienteRow],
    skipped_by_id: list[AwClienteRow],
    skipped_by_dni: list[tuple[AwClienteRow, int]],
    skipped_by_duplicate_dni: list[tuple[AwClienteRow, int]],
    warnings: list[str],
    skipped_excel_rows: int,
    insert_sql: str,
) -> None:
    lines = [
        "-- Generado por bbdd/generar_inserts_aw_clientes_desde_usuarios.py",
        f"-- Excel: {excel_path}",
        f"-- Env: {env_file}",
        f"-- Tabla destino consultada: {CENTRAL_DB}.{TABLE_NAME}",
        "-- Criterio: existe si coincide idCliente; fallback por DNI si el idCliente no existe.",
        f"-- Filas Excel utiles: {len(all_rows)}",
        f"-- Filas Excel ignoradas sin id valido: {skipped_excel_rows}",
        f"-- Ya existentes por idCliente: {len(skipped_by_id)}",
        f"-- Ya existentes por DNI fallback: {len(skipped_by_dni)}",
        f"-- Ignorados por DNI duplicado en este lote: {len(skipped_by_duplicate_dni)}",
        f"-- Clientes nuevos para INSERT: {len(insert_rows)}",
        "",
    ]
    if warnings:
        lines.append("-- Avisos Excel:")
        lines.extend(f"-- - {warning}" for warning in warnings)
        lines.append("")
    if skipped_by_dni:
        lines.append("-- Saltados por DNI fallback (id Excel -> id existente, DNI):")
        for row, existing_id in skipped_by_dni:
            lines.append(f"-- - {row.id_cliente} -> {existing_id}, DNI {row.dni}")
        lines.append("")
    if skipped_by_duplicate_dni:
        lines.append("-- Saltados por DNI duplicado dentro del lote (id Excel -> id conservado, DNI):")
        for row, kept_id in skipped_by_duplicate_dni:
            lines.append(f"-- - {row.id_cliente} -> {kept_id}, DNI {row.dni}")
        lines.append("")
    lines.append(insert_sql)
    lines.append("")
    output_path.write_text("\n".join(lines), encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Genera INSERTs para clientes ausentes en hidrasmart_is.aw_clientes desde usuarios (7).xls."
    )
    parser.add_argument("--excel", default="usuarios (7).xls", help="Ruta del Excel .xls de usuarios")
    parser.add_argument(
        "--output",
        default="bbdd/inserts_aw_clientes_usuarios_7.sql",
        help="Fichero SQL de salida",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    base_dir = Path(__file__).resolve().parents[3]
    excel_path = Path(args.excel)
    if not excel_path.is_absolute():
        excel_path = (base_dir / excel_path).resolve()
    output_path = Path(args.output)
    if not output_path.is_absolute():
        output_path = (base_dir / output_path).resolve()

    all_rows, warnings, skipped_excel_rows = read_excel_clientes(excel_path)
    env, env_file = load_env(base_dir)

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env, CENTRAL_DB)
        live_columns = fetch_table_columns(connection, CENTRAL_DB)
        insert_columns = validate_insert_columns(live_columns)
        existing_ids, existing_dnis = fetch_aw_clientes(connection, CENTRAL_DB)
    finally:
        close_connection(connection, temp_pem)

    insert_rows: list[AwClienteRow] = []
    skipped_by_id: list[AwClienteRow] = []
    skipped_by_dni: list[tuple[AwClienteRow, int]] = []
    skipped_by_duplicate_dni: list[tuple[AwClienteRow, int]] = []
    insert_dnis: dict[str, int] = {}

    for row in sorted(all_rows.values(), key=lambda item: item.id_cliente):
        if row.id_cliente in existing_ids:
            skipped_by_id.append(row)
            continue
        dni_key = normalize_dni_key(row.dni)
        existing_id = existing_dnis.get(dni_key or "")
        if existing_id is not None:
            skipped_by_dni.append((row, existing_id))
            continue
        if dni_key and dni_key != "SIN_DNI" and dni_key in insert_dnis:
            skipped_by_duplicate_dni.append((row, insert_dnis[dni_key]))
            continue
        if dni_key and dni_key != "SIN_DNI":
            insert_dnis[dni_key] = row.id_cliente
        insert_rows.append(row)

    insert_sql = build_insert_sql(CENTRAL_DB, insert_columns, insert_rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    write_output(
        output_path=output_path,
        excel_path=excel_path,
        env_file=env_file,
        all_rows=all_rows,
        insert_rows=insert_rows,
        skipped_by_id=skipped_by_id,
        skipped_by_dni=skipped_by_dni,
        skipped_by_duplicate_dni=skipped_by_duplicate_dni,
        warnings=warnings,
        skipped_excel_rows=skipped_excel_rows,
        insert_sql=insert_sql,
    )

    print(f"Excel: {excel_path}")
    print(f"Clientes utiles en Excel: {len(all_rows)}")
    print(f"Ya existentes por idCliente: {len(skipped_by_id)}")
    print(f"Ya existentes por DNI fallback: {len(skipped_by_dni)}")
    print(f"Ignorados por DNI duplicado en este lote: {len(skipped_by_duplicate_dni)}")
    print(f"Clientes nuevos para INSERT: {len(insert_rows)}")
    print(f"SQL generado: {output_path}")


if __name__ == "__main__":
    main()
