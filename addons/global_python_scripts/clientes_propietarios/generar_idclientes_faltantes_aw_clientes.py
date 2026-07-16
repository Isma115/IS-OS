#!/usr/bin/env python3
"""Genera un TXT de clientes del Excel que faltan en aw_clientes.

Lee los codigos de ``nº usuario`` y ``nº usuario Arrendatario`` en los Excel
indicados, los compara contra ``hidrasmart_is.aw_clientes.idCliente`` y escribe
un TXT con formato ``idCliente;nombre``. Si el codigo no existe pero el NIF de
la fila ya aparece en ``aw_clientes.dni``, se ignora.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover - fallback para entornos sin python-dotenv
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
CLIENTS_TABLE = "aw_clientes"
SHEET_NAME = "listadoSuperficiesUsos"
TRUTHY = {"1", "true", "yes", "y", "on", "si", "sí", "s"}


@dataclass(frozen=True)
class MissingClient:
    normalized_id: str
    excel_id: str
    name: str


@dataclass(frozen=True)
class ExcelResult:
    path: Path
    rows_read: int
    unique_codes: int
    missing_codes: set[str]
    ignored_by_dni: set[str]


def script_dir() -> Path:
    return project_root() / "Importar declaraciones"


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def default_excels() -> list[Path]:
    root = project_root()
    return [
        script_dir() / "2usuariosParcelasUsos 1_con_refcat.xlsx",
        root / "ficheros" / "usuariosParcelasUsos.xlsx",
    ]


def clean(value: Any) -> str:
    if value is None:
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


def excel_code_display(value: Any, number_format: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    text = clean(value).replace(" ", "")
    if re.fullmatch(r"\d+", text) and re.fullmatch(r"0+", str(number_format or "")):
        return text.zfill(len(str(number_format)))
    return clean(value)


def normalize_dni(value: Any) -> str:
    return re.sub(r"[^0-9A-Z]", "", clean(value).upper())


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


def quote_ident(value: str) -> str:
    return "`" + value.replace("`", "``") + "`"


def qname(schema: str, table: str) -> str:
    return f"{quote_ident(schema)}.{quote_ident(table)}"


def fetch_db_clients(env_path: Path, database: str, table: str) -> tuple[set[str], set[str], int]:
    env = load_env(env_path)
    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        with connection.cursor() as cursor:
            cursor.execute(f"SELECT `idCliente`, `dni` FROM {qname(database, table)}")
            rows = cursor.fetchall()
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            Path(temp_pem).unlink(missing_ok=True)

    ids = {normalize_code(row["idCliente"]) for row in rows if normalize_code(row["idCliente"])}
    dnis = {normalize_dni(row.get("dni")) for row in rows if normalize_dni(row.get("dni"))}
    return ids, dnis, len(rows)


def require_columns(headers: dict[str, int], path: Path) -> None:
    required = ["nº usuario", "propietario", "nº usuario Arrendatario", "arrendatario", "nif"]
    missing = [header for header in required if header not in headers]
    if missing:
        raise ValueError(f"{path}: faltan columnas requeridas: {', '.join(missing)}")


def read_missing_from_excel(
    path: Path,
    db_ids: set[str],
    db_dnis: set[str],
    missing_clients: dict[str, MissingClient],
    conflicts: dict[str, set[str]],
) -> ExcelResult:
    if not path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {path}")

    workbook = openpyxl.load_workbook(path, read_only=False, data_only=True)
    worksheet = workbook[SHEET_NAME]
    headers = {clean(cell.value): index + 1 for index, cell in enumerate(worksheet[1]) if clean(cell.value)}
    require_columns(headers, path)

    unique_codes: set[str] = set()
    missing_codes: set[str] = set()
    ignored_by_dni: set[str] = set()
    rows_read = 0

    for row_number in range(2, worksheet.max_row + 1):
        rows_read += 1
        row_codes: dict[str, MissingClient] = {}

        for code_column, name_column in (
            ("nº usuario", "propietario"),
            ("nº usuario Arrendatario", "arrendatario"),
        ):
            code_cell = worksheet.cell(row_number, headers[code_column])
            excel_id = excel_code_display(code_cell.value, code_cell.number_format)
            normalized_id = normalize_code(excel_id)
            if not normalized_id:
                continue
            unique_codes.add(normalized_id)
            row_codes[normalized_id] = MissingClient(
                normalized_id=normalized_id,
                excel_id=excel_id,
                name=clean(worksheet.cell(row_number, headers[name_column]).value),
            )

        if not row_codes:
            continue

        missing_in_row = set(row_codes) - db_ids
        if not missing_in_row:
            continue

        nif = normalize_dni(worksheet.cell(row_number, headers["nif"]).value)
        if set(row_codes).isdisjoint(db_ids) and nif and nif in db_dnis:
            ignored_by_dni.update(missing_in_row)
            continue

        for normalized_id in missing_in_row:
            candidate = row_codes[normalized_id]
            existing = missing_clients.get(normalized_id)
            if existing is None:
                missing_clients[normalized_id] = candidate
            elif candidate.name and candidate.name != existing.name:
                conflicts.setdefault(normalized_id, {existing.name}).add(candidate.name)
            missing_codes.add(normalized_id)

    return ExcelResult(
        path=path,
        rows_read=rows_read,
        unique_codes=len(unique_codes),
        missing_codes=missing_codes,
        ignored_by_dni=ignored_by_dni - missing_codes,
    )


def sort_key(normalized_id: str) -> tuple[int, int | str]:
    if normalized_id.isdigit():
        return 0, int(normalized_id)
    return 1, normalized_id


def write_output(path: Path, clients: dict[str, MissingClient]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        f"{client.excel_id};{client.name}"
        for client in (clients[key] for key in sorted(clients, key=sort_key))
    ]
    path.write_text("\n".join(lines) + ("\n" if lines else ""), encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Genera un TXT con idCliente;nombre para clientes de Excel que faltan en aw_clientes."
    )
    parser.add_argument(
        "--env",
        type=Path,
        default=project_root() / ".env",
        help="Ruta del .env del proyecto.",
    )
    parser.add_argument(
        "--excel",
        type=Path,
        action="append",
        help="Excel a revisar. Puede repetirse. Si se omite, usa los dos Excel por defecto.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=script_dir() / "idclientes_faltantes_aw_clientes.txt",
        help="Ruta del TXT de salida.",
    )
    parser.add_argument("--database", default=CENTRAL_DB, help="Base de datos central.")
    parser.add_argument("--table", default=CLIENTS_TABLE, help="Tabla de clientes.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    excels = args.excel or default_excels()

    db_ids, db_dnis, db_rows = fetch_db_clients(args.env, args.database, args.table)
    missing_clients: dict[str, MissingClient] = {}
    conflicts: dict[str, set[str]] = {}
    results = [
        read_missing_from_excel(path, db_ids, db_dnis, missing_clients, conflicts)
        for path in excels
    ]
    write_output(args.output, missing_clients)

    print(f"Clientes en {args.database}.{args.table}: {db_rows}")
    for result in results:
        print(f"{result.path}:")
        print(f"  filas leidas: {result.rows_read}")
        print(f"  codigos unicos Excel: {result.unique_codes}")
        print(f"  faltantes aportados: {len(result.missing_codes)}")
        print(f"  ignorados por DNI: {len(result.ignored_by_dni)}")
    print(f"Total escrito: {len(missing_clients)}")
    print(f"TXT: {args.output}")

    if conflicts:
        print("Aviso: hay codigos con varios nombres en Excel:", file=sys.stderr)
        for normalized_id, names in sorted(conflicts.items(), key=lambda item: sort_key(item[0])):
            print(f"  {normalized_id}: {' | '.join(sorted(names))}", file=sys.stderr)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
