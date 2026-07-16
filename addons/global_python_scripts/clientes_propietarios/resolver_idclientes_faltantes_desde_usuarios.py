#!/usr/bin/env python3
"""Cruza idClientes faltantes con los Excel de usuarios y genera INSERTs.

Entradas por defecto:
- Importar declaraciones/idclientes_faltantes_aw_clientes.txt
- ficheros/Copia de usuarios (4).xlsx
- ficheros/usuarios (7).xls
- Importar declaraciones/usuarios (todos2).xls

El script consulta ``hidrasmart_is.aw_clientes`` con el ``.env`` del proyecto
para evitar proponer INSERTs de clientes que ya existan por idCliente o DNI.
Solo escribe INSERTs para coincidencias exactas y no ambiguas.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
import unicodedata
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import pandas as pd
import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
CLIENTS_TABLE = "aw_clientes"
TRUTHY = {"1", "true", "yes", "y", "on", "si", "sí", "s"}
DEFAULT_DATE_SQL = "CURDATE()"


@dataclass(frozen=True)
class MissingClient:
    excel_id: str
    normalized_id: str
    full_name: str
    normalized_name: str


@dataclass(frozen=True)
class UserRow:
    source: str
    row_number: int
    excel_id: str
    normalized_id: str
    apellidos: str
    nombre: str
    full_name: str
    normalized_name: str
    nif: str
    direccion: str
    provincia: str
    poblacion: str
    cp: str
    telefono: str
    segundo_telefono: str
    movil: str
    email: str
    votos: str
    comentarios: str
    sat: str
    id_contable: str
    forma_pago: str
    cuenta_corriente: str
    grupos_gestion: str


@dataclass(frozen=True)
class ResolvedClient:
    missing: MissingClient
    user: UserRow
    method: str


@dataclass(frozen=True)
class DbClient:
    id_cliente: str
    nombre: str
    apellidos: str
    dni: str


@dataclass(frozen=True)
class ExistingDniResolution:
    missing: MissingClient
    user: UserRow
    db_client: DbClient
    method: str


def script_dir() -> Path:
    return project_root() / "Importar declaraciones"


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def clean(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return re.sub(r"\s+", " ", text)


def normalize_code(value: Any) -> str:
    text = clean(value).replace(" ", "")
    if not text:
        return ""
    if re.fullmatch(r"\d+", text):
        return str(int(text))
    return text.upper()


def normalize_dni(value: Any) -> str:
    return re.sub(r"[^0-9A-Z]", "", clean(value).upper())


def normalize_text(value: Any) -> str:
    text = clean(value).upper()
    text = "".join(
        char
        for char in unicodedata.normalize("NFD", text)
        if unicodedata.category(char) != "Mn"
    )
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def to_int_or_none(value: Any) -> int | None:
    text = clean(value).replace(" ", "")
    if not text or text == "<noasignado>":
        return None
    if re.fullmatch(r"\d+", text):
        return int(text)
    return None


def sql_string(value: str) -> str:
    return "'" + value.replace("\\", "\\\\").replace("'", "''") + "'"


def sql_nullable_string(value: str, max_len: int | None = None) -> str:
    value = clean(value)
    if max_len is not None:
        value = value[:max_len]
    return sql_string(value) if value else "NULL"


def sql_required_string(value: str, max_len: int | None = None) -> str:
    value = clean(value)
    if max_len is not None:
        value = value[:max_len]
    return sql_string(value)


def sql_nullable_int(value: Any) -> str:
    parsed = to_int_or_none(value)
    return str(parsed) if parsed is not None else "NULL"


def sql_required_int(value: Any, default: int = 0) -> str:
    parsed = to_int_or_none(value)
    return str(parsed if parsed is not None else default)


def quote_ident(value: str) -> str:
    return "`" + value.replace("`", "``") + "`"


def qname(schema: str, table: str) -> str:
    return f"{quote_ident(schema)}.{quote_ident(table)}"


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip('"').strip("'")
    return env


def load_env(path: Path) -> dict[str, Any]:
    if not path.is_file():
        raise FileNotFoundError(f"No existe el .env: {path}")
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = str(env.get("AZURE_MYSQL_SSL") or "").strip().lower() in TRUTHY
    if not ssl_enabled:
        return None, None
    pem_value = str(env.get("PEM_CERTIFICATE_DDBB") or "").strip()
    if not pem_value:
        return {}, None
    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(pem_value.replace("\\n", "\n"))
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
        "connect_timeout": 10,
        "read_timeout": 120,
        "write_timeout": 30,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def fetch_existing_clients(
    env_path: Path, database: str, table: str
) -> tuple[set[str], set[str], dict[str, DbClient], int]:
    env = load_env(env_path)
    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        with connection.cursor() as cursor:
            cursor.execute(
                f"SELECT `idCliente`, `nombre`, `apellidos`, `dni` FROM {qname(database, table)}"
            )
            rows = cursor.fetchall()
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            Path(temp_pem).unlink(missing_ok=True)
    ids = {normalize_code(row["idCliente"]) for row in rows if normalize_code(row["idCliente"])}
    dnis = {normalize_dni(row.get("dni")) for row in rows if normalize_dni(row.get("dni"))}
    by_dni = {
        normalize_dni(row.get("dni")): DbClient(
            id_cliente=clean(row.get("idCliente")),
            nombre=clean(row.get("nombre")),
            apellidos=clean(row.get("apellidos")),
            dni=normalize_dni(row.get("dni")),
        )
        for row in rows
        if normalize_dni(row.get("dni"))
    }
    return ids, dnis, by_dni, len(rows)


def load_missing_clients(path: Path) -> list[MissingClient]:
    clients: list[MissingClient] = []
    for line_number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        if not line.strip():
            continue
        if ";" not in line:
            raise ValueError(f"Linea {line_number} sin separador ';' en {path}: {line!r}")
        excel_id, full_name = line.split(";", 1)
        clients.append(
            MissingClient(
                excel_id=clean(excel_id),
                normalized_id=normalize_code(excel_id),
                full_name=clean(full_name),
                normalized_name=normalize_text(full_name),
            )
        )
    return clients


def load_user_rows(paths: list[Path]) -> list[UserRow]:
    rows: list[UserRow] = []
    required = {
        "Apellidos",
        "Nombre",
        "Dirección",
        "Provincia",
        "Población",
        "CP",
        "Teléfono",
        "Segundo teléfono",
        "Móvil",
        "Email",
        "NIF",
        "Votos",
        "Comentarios",
        "SAT",
        "Número de usuario",
        "Identificador Contable",
        "Forma de pago",
        "Cuenta corriente",
        "Grupos Gestion",
    }
    for path in paths:
        if not path.is_file():
            raise FileNotFoundError(f"No existe el Excel de usuarios: {path}")
        frame = pd.read_excel(path, sheet_name="Listado usuarios", dtype=str)
        missing = required - set(frame.columns)
        if missing:
            raise ValueError(f"{path}: faltan columnas: {', '.join(sorted(missing))}")
        for index, row in frame.iterrows():
            apellidos = clean(row.get("Apellidos"))
            nombre = clean(row.get("Nombre"))
            excel_id = clean(row.get("Número de usuario"))
            full_name = clean(f"{apellidos} {nombre}")
            rows.append(
                UserRow(
                    source=str(path),
                    row_number=int(index) + 2,
                    excel_id=excel_id,
                    normalized_id=normalize_code(excel_id),
                    apellidos=apellidos,
                    nombre=nombre,
                    full_name=full_name,
                    normalized_name=normalize_text(full_name),
                    nif=normalize_dni(row.get("NIF")),
                    direccion=clean(row.get("Dirección")),
                    provincia=clean(row.get("Provincia")),
                    poblacion=clean(row.get("Población")),
                    cp=clean(row.get("CP")),
                    telefono=clean(row.get("Teléfono")),
                    segundo_telefono=clean(row.get("Segundo teléfono")),
                    movil=clean(row.get("Móvil")),
                    email=clean(row.get("Email")),
                    votos=clean(row.get("Votos")),
                    comentarios=clean(row.get("Comentarios")),
                    sat=clean(row.get("SAT")),
                    id_contable=clean(row.get("Identificador Contable")),
                    forma_pago=clean(row.get("Forma de pago")),
                    cuenta_corriente=clean(row.get("Cuenta corriente")),
                    grupos_gestion=clean(row.get("Grupos Gestion")),
                )
            )
    return rows


def group_by_key(rows: list[UserRow], attr: str) -> dict[str, list[UserRow]]:
    grouped: dict[str, list[UserRow]] = {}
    for row in rows:
        key = getattr(row, attr)
        if key:
            grouped.setdefault(key, []).append(row)
    return grouped


def row_identity(row: UserRow) -> tuple[str, str, str, str, str]:
    return row.normalized_id, row.nif, row.normalized_name, row.direccion, row.cuenta_corriente


def unique_compatible(rows: list[UserRow]) -> UserRow | None:
    identities = {row_identity(row) for row in rows}
    if len(identities) != 1:
        return None
    return rows[0]


def resolve_clients(
    missing_clients: list[MissingClient],
    user_rows: list[UserRow],
    existing_ids: set[str],
    existing_dnis: set[str],
    existing_by_dni: dict[str, DbClient],
) -> tuple[
    list[ResolvedClient],
    list[ExistingDniResolution],
    list[tuple[MissingClient, str]],
    list[tuple[MissingClient, list[UserRow], str]],
]:
    by_code = group_by_key(user_rows, "normalized_id")
    by_name = group_by_key(user_rows, "normalized_name")
    resolved: list[ResolvedClient] = []
    existing_dni_resolved: list[ExistingDniResolution] = []
    unresolved: list[tuple[MissingClient, str]] = []
    candidates: list[tuple[MissingClient, list[UserRow], str]] = []

    for client in missing_clients:
        code_rows = by_code.get(client.normalized_id, [])
        code_row = unique_compatible(code_rows)
        if code_row:
            if code_row.nif in existing_dnis:
                existing_dni_resolved.append(
                    ExistingDniResolution(
                        client,
                        code_row,
                        existing_by_dni[code_row.nif],
                        "codigo exacto + DNI ya existente",
                    )
                )
                continue
            if client.normalized_id not in existing_ids:
                resolved.append(ResolvedClient(client, code_row, "codigo exacto"))
                continue
        if code_rows:
            reason = "codigo en Excel ambiguo o id ya existente"
            candidates.append((client, code_rows, reason))
            unresolved.append((client, reason))
            continue

        name_rows = by_name.get(client.normalized_name, [])
        name_row = unique_compatible(name_rows)
        if name_row:
            if name_row.nif in existing_dnis:
                existing_dni_resolved.append(
                    ExistingDniResolution(
                        client,
                        name_row,
                        existing_by_dni[name_row.nif],
                        "nombre exacto + DNI ya existente",
                    )
                )
                continue
            if client.normalized_id not in existing_ids:
                resolved.append(ResolvedClient(client, name_row, "nombre exacto"))
                continue
        if name_rows:
            reason = "nombre exacto ambiguo o id ya existente"
            candidates.append((client, name_rows, reason))
            unresolved.append((client, reason))
            continue

        fuzzy_rows = best_fuzzy_rows(client, user_rows)
        if fuzzy_rows:
            candidates.append((client, fuzzy_rows, "candidato por similitud de nombre"))
            unresolved.append((client, "solo candidato fuzzy, no se genera INSERT"))
        else:
            unresolved.append((client, "sin coincidencia en Excel de usuarios"))

    return resolved, existing_dni_resolved, unresolved, candidates


def best_fuzzy_rows(client: MissingClient, user_rows: list[UserRow]) -> list[UserRow]:
    if not client.normalized_name or client.normalized_name == "NO ASIGNADO":
        return []
    scored: list[tuple[float, UserRow]] = []
    for row in user_rows:
        if not row.normalized_name:
            continue
        ratio = SequenceMatcher(None, client.normalized_name, row.normalized_name).ratio()
        if ratio >= 0.92:
            scored.append((ratio, row))
    scored.sort(key=lambda item: item[0], reverse=True)
    return [row for _, row in scored[:3]]


def parse_address(value: str) -> tuple[str, str, int]:
    text = clean(value).upper()
    number = 0
    name_part = text
    if "," in text:
        name_part, number_part = text.rsplit(",", 1)
        match = re.search(r"\d+", number_part)
        if match:
            number = int(match.group(0))

    replacements = [
        ("CALLE", "CALLE"),
        ("C/", "CALLE"),
        ("AVENIDA", "AVENIDA"),
        ("AVDA", "AVENIDA"),
        ("PLAZA", "PLAZA"),
        ("PZA", "PLAZA"),
        ("CAMINO", "CAMINO"),
        ("CTRA", "CARRETERA"),
        ("CARRETERA", "CARRETERA"),
        ("PASEO", "PASEO"),
        ("RONDA", "RONDA"),
        ("TRAVESIA", "TRAVESIA"),
    ]
    dir_tipo = "CALLE"
    dir_nombre = name_part.strip(" .")
    normalized = dir_nombre.replace(".", "")
    for prefix, mapped in replacements:
        plain_prefix = prefix.replace(".", "")
        if normalized == plain_prefix:
            dir_tipo = mapped
            dir_nombre = ""
            break
        if normalized.startswith(plain_prefix + " "):
            dir_tipo = mapped
            dir_nombre = normalized[len(plain_prefix) :].strip()
            break

    return dir_tipo[:45], dir_nombre[:45], number


def insert_sql(resolved: ResolvedClient, database: str, table: str) -> str:
    user = resolved.user
    dir_tipo, dir_nombre, dir_numero = parse_address(user.direccion)
    columns = [
        "idCliente",
        "nombre",
        "apellidos",
        "dni",
        "telefono",
        "segundoTelefono",
        "movil",
        "email",
        "fechaAlta",
        "dirCodigoPostal",
        "dirLocalidad",
        "dirNumero",
        "dirTipo",
        "dirNombre",
        "SAT",
        "idContable",
        "formaPago",
        "cuentaCorriente",
        "gruposGestion",
        "comentarios",
        "votos",
    ]
    values = [
        str(int(resolved.missing.normalized_id)),
        sql_required_string(user.nombre, 100),
        sql_nullable_string(user.apellidos, 100),
        sql_required_string(user.nif, 20),
        sql_nullable_string(user.telefono, 20),
        sql_nullable_string(user.segundo_telefono, 20),
        sql_nullable_string(user.movil, 20),
        sql_nullable_string(user.email, 100),
        DEFAULT_DATE_SQL,
        sql_required_int(user.cp),
        sql_required_string(user.poblacion, 45),
        str(dir_numero),
        sql_required_string(dir_tipo, 45),
        sql_required_string(dir_nombre, 45),
        sql_required_int(user.sat),
        sql_nullable_int(user.id_contable),
        sql_nullable_string(user.forma_pago or "<no asignado>", 45),
        sql_nullable_string(user.cuenta_corriente, 45),
        sql_nullable_string(user.grupos_gestion, 45),
        sql_nullable_string(user.comentarios, 1000),
        sql_required_int(user.votos),
    ]
    column_sql = ", ".join(quote_ident(column) for column in columns)
    values_sql = ", ".join(values)
    comment = (
        f"-- {resolved.missing.excel_id}; {resolved.user.full_name}; "
        f"{resolved.method}; {resolved.user.source}:{resolved.user.row_number}"
    )
    return f"{comment}\nINSERT INTO {qname(database, table)} ({column_sql})\nVALUES ({values_sql});"


def write_sql(path: Path, resolved: list[ResolvedClient], database: str, table: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    body = "\n\n".join(insert_sql(item, database, table) for item in resolved)
    if not body:
        body = (
            "-- No se han generado INSERTs seguros.\n"
            "-- Las coincidencias encontradas ya tienen DNI existente en aw_clientes\n"
            "-- o son candidatos no suficientemente fiables para insertar automaticamente.\n"
        )
    path.write_text(body + ("\n" if body else ""), encoding="utf-8")


def write_report(
    path: Path,
    missing_clients: list[MissingClient],
    user_rows: list[UserRow],
    resolved: list[ResolvedClient],
    existing_dni_resolved: list[ExistingDniResolution],
    unresolved: list[tuple[MissingClient, str]],
    candidates: list[tuple[MissingClient, list[UserRow], str]],
    db_count: int,
    sql_path: Path,
) -> None:
    lines: list[str] = []
    lines.append("REPORTE DE RESOLUCION DE CLIENTES FALTANTES")
    lines.append("=" * 52)
    lines.append(f"Clientes actuales en aw_clientes: {db_count}")
    lines.append(f"Clientes faltantes revisados: {len(missing_clients)}")
    lines.append(f"Registros leidos en Excel de usuarios: {len(user_rows)}")
    lines.append(f"INSERTs seguros generados: {len(resolved)}")
    lines.append(f"Resueltos sin INSERT por DNI ya existente: {len(existing_dni_resolved)}")
    lines.append(f"Pendientes sin INSERT automatico: {len(unresolved)}")
    lines.append(f"SQL generado: {sql_path}")
    lines.append("")
    lines.append("Coincidencias con INSERT seguro")
    lines.append("-" * 35)
    if not resolved:
        lines.append("No se ha encontrado ninguna coincidencia exacta no ambigua.")
    for item in resolved:
        lines.append(
            f"{item.missing.excel_id};{item.missing.full_name} -> "
            f"{item.user.excel_id};{item.user.apellidos};{item.user.nombre};"
            f"NIF={item.user.nif};metodo={item.method};origen={item.user.source}:{item.user.row_number}"
        )
    lines.append("")
    lines.append("Resueltos sin INSERT: DNI ya existe en aw_clientes")
    lines.append("-" * 52)
    if not existing_dni_resolved:
        lines.append("No hay clientes resueltos por DNI existente.")
    for item in existing_dni_resolved:
        lines.append(
            f"{item.missing.excel_id};{item.missing.full_name} -> "
            f"Excel usuario={item.user.excel_id};{item.user.apellidos};{item.user.nombre};"
            f"NIF={item.user.nif}; DB idCliente={item.db_client.id_cliente};"
            f"DB nombre={item.db_client.apellidos} {item.db_client.nombre};metodo={item.method};"
            f"origen={item.user.source}:{item.user.row_number}"
        )
    lines.append("")
    lines.append("Candidatos no insertados")
    lines.append("-" * 25)
    if not candidates:
        lines.append("Sin candidatos adicionales.")
    for client, rows, reason in candidates:
        lines.append(f"{client.excel_id};{client.full_name};{reason}")
        for row in rows:
            ratio = SequenceMatcher(None, client.normalized_name, row.normalized_name).ratio()
            lines.append(
                f"  - score={ratio:.3f}; usuario={row.excel_id}; "
                f"{row.apellidos};{row.nombre};NIF={row.nif};origen={row.source}:{row.row_number}"
            )
    lines.append("")
    lines.append("Pendientes")
    lines.append("-" * 10)
    for client, reason in unresolved:
        lines.append(f"{client.excel_id};{client.full_name};{reason}")
    lines.append("")
    lines.append("Estrategia recomendada para resolver el resto")
    lines.append("-" * 45)
    lines.append("1. Revisar si existen ficheros de usuarios mas recientes que incluyan los codigos 3000+.")
    lines.append("2. Para nombres de empresas, buscar por CIF/NIF en fuentes auxiliares; el nombre solo no garantiza unicidad.")
    lines.append("3. Para personas fisicas sin codigo, validar contra DNI/NIF antes de insertar para no duplicar clientes.")
    lines.append("4. Mantener INSERTs separados de cualquier actualizacion de relaciones parcela/poligono hasta confirmar los clientes.")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Resuelve clientes faltantes usando Excel de usuarios.")
    parser.add_argument("--env", type=Path, default=project_root() / ".env")
    parser.add_argument(
        "--missing",
        type=Path,
        default=script_dir() / "idclientes_faltantes_aw_clientes.txt",
        help="TXT con formato idCliente;nombre.",
    )
    parser.add_argument(
        "--usuarios",
        type=Path,
        action="append",
        default=None,
        help="Excel de usuarios. Puede repetirse.",
    )
    parser.add_argument(
        "--sql-output",
        type=Path,
        default=script_dir() / "insert_clientes_faltantes_resueltos.sql",
    )
    parser.add_argument(
        "--report-output",
        type=Path,
        default=script_dir() / "reporte_clientes_faltantes_resueltos.txt",
    )
    parser.add_argument("--database", default=CENTRAL_DB)
    parser.add_argument("--table", default=CLIENTS_TABLE)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    usuario_paths = args.usuarios or [
        project_root() / "ficheros" / "Copia de usuarios (4).xlsx",
        project_root() / "ficheros" / "usuarios (7).xls",
        script_dir() / "usuarios (todos2).xls",
    ]
    existing_ids, existing_dnis, existing_by_dni, db_count = fetch_existing_clients(
        args.env, args.database, args.table
    )
    missing_clients = load_missing_clients(args.missing)
    user_rows = load_user_rows(usuario_paths)
    resolved, existing_dni_resolved, unresolved, candidates = resolve_clients(
        missing_clients, user_rows, existing_ids, existing_dnis, existing_by_dni
    )
    write_sql(args.sql_output, resolved, args.database, args.table)
    write_report(
        args.report_output,
        missing_clients,
        user_rows,
        resolved,
        existing_dni_resolved,
        unresolved,
        candidates,
        db_count,
        args.sql_output,
    )
    print(f"Clientes faltantes revisados: {len(missing_clients)}")
    print(f"INSERTs seguros generados: {len(resolved)}")
    print(f"Resueltos sin INSERT por DNI ya existente: {len(existing_dni_resolved)}")
    print(f"Pendientes: {len(unresolved)}")
    print(f"SQL: {args.sql_output}")
    print(f"Reporte: {args.report_output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
