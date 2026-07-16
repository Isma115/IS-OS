#!/usr/bin/env python3
"""Audita declaraciones donde varios clientes comparten el mismo contador.

Solo ejecuta consultas SELECT. Lee la conexion MySQL desde .env y genera un
TXT con resumen y detalle por base, campana, nodo/contador y cliente.
"""

from __future__ import annotations

import argparse
import os
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover - fallback para entornos minimos
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
DEFAULT_DATABASES = (
    "hidrasmart_is_b1",
    "hidrasmart_is_b2",
    "hidrasmart_is_b3",
    "hidrasmart_is_b4",
)
TRUTHY = {"1", "true", "yes", "on", "si", "s", "x"}


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def find_env_path(explicit_path: str | None) -> Path:
    if explicit_path:
        path = Path(explicit_path).expanduser()
        if path.is_file():
            return path.resolve()
        raise FileNotFoundError(f"No existe el .env indicado: {path}")

    candidates = (
        project_root() / ".env",
        project_root() / "Importar declaraciones" / ".env",
        project_root() / "Sincronizar Tabla" / ".env",
        project_root() / "Sincronizar Tabla" / ".env prod",
        project_root() / "Sincronizar Tabla" / ".env prueba",
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env en el proyecto.")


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
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_ENV_PATH"] = str(path)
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


def connect_mysql(env: dict[str, Any]) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": CENTRAL_DB,
        "charset": "utf8mb4",
        "autocommit": False,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": 10,
        "read_timeout": 180,
        "write_timeout": 60,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def qname(schema: str, table: str) -> str:
    safe_schema = schema.replace("`", "``")
    safe_table = table.replace("`", "``")
    return f"`{safe_schema}`.`{safe_table}`"


def format_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return str(value)


def format_record(record: dict[str, Any], keys: list[str] | tuple[str, ...]) -> str:
    return "; ".join(f"{key}={format_value(record.get(key))}" for key in keys)


def parse_databases(value: str | None) -> list[str]:
    if not value or value.strip().lower() == "all":
        return list(DEFAULT_DATABASES)
    databases: list[str] = []
    for item in value.split(","):
        name = item.strip()
        if not name:
            continue
        if name.lower().startswith("b") and name[1:].isdigit():
            name = f"hidrasmart_is_{name.lower()}"
        elif name.isdigit():
            name = f"hidrasmart_is_b{name}"
        if name not in DEFAULT_DATABASES:
            allowed = ", ".join(DEFAULT_DATABASES)
            raise ValueError(f"Base no permitida: {name}. Permitidas: {allowed}")
        databases.append(name)
    return list(dict.fromkeys(databases))


def default_output_path() -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return project_root() / f"contadores_compartidos_{stamp}.txt"


def fetch_summary(cur: pymysql.cursors.DictCursor, database: str) -> dict[str, Any]:
    dec = qname(database, "aw_declaracionescultivos")
    usos = qname(database, "aw_declaracionescultivos_usos")
    cont = qname(database, "ge_contadores")
    nodos = qname(database, "ge_nodos")
    parcelas = qname(database, "ge_parcelas")
    cur.execute(
        f"""
        SELECT
            COUNT(*) AS declaraciones,
            SUM(d.idNodo IS NOT NULL AND d.idNodo <> '') AS declaraciones_con_nodo,
            COUNT(DISTINCT NULLIF(d.idNodo, '')) AS nodos_declarados,
            COUNT(DISTINCT d.idCliente) AS clientes_declarantes,
            COUNT(DISTINCT d.idCampana) AS campanas,
            COALESCE((SELECT COUNT(*) FROM {usos}), 0) AS usos,
            COALESCE((SELECT COUNT(*) FROM {cont}), 0) AS contadores,
            COALESCE((SELECT COUNT(*) FROM {nodos}), 0) AS nodos,
            COALESCE((SELECT COUNT(*) FROM {parcelas}), 0) AS parcelas
        FROM {dec} d
        """
    )
    summary = cur.fetchone() or {}
    cur.execute(
        f"""
        SELECT COUNT(*) AS conflictos
        FROM (
            SELECT d.idCampana, d.idNodo
            FROM {dec} d
            WHERE d.idNodo IS NOT NULL AND d.idNodo <> ''
            GROUP BY d.idCampana, d.idNodo
            HAVING COUNT(DISTINCT d.idCliente) > 1
        ) x
        """
    )
    summary["conflictos"] = (cur.fetchone() or {}).get("conflictos", 0)
    return summary


def fetch_conflicts(cur: pymysql.cursors.DictCursor, database: str) -> list[dict[str, Any]]:
    dec = qname(database, "aw_declaracionescultivos")
    clientes = qname(CENTRAL_DB, "aw_clientes")
    cur.execute(
        f"""
        SELECT
            d.idCampana,
            d.idNodo,
            COUNT(DISTINCT d.idCliente) AS clientes_distintos,
            GROUP_CONCAT(
                DISTINCT TRIM(CONCAT(COALESCE(c.nombre, ''), ' ', COALESCE(c.apellidos, '')))
                ORDER BY c.idCliente SEPARATOR ' | '
            ) AS clientes
        FROM {dec} d
        LEFT JOIN {clientes} c ON c.idCliente = d.idCliente
        WHERE d.idNodo IS NOT NULL AND d.idNodo <> ''
        GROUP BY d.idCampana, d.idNodo
        HAVING COUNT(DISTINCT d.idCliente) > 1
        ORDER BY d.idCampana, clientes_distintos DESC, d.idNodo
        """
    )
    return list(cur.fetchall())


def build_report(
    cur: pymysql.cursors.DictCursor,
    databases: list[str],
    env_path: Path,
) -> str:
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines: list[str] = [
        "AUDITORIA DE CONTADORES COMPARTIDOS POR VARIOS CLIENTES",
        "=" * 72,
        f"Generado: {generated_at}",
        f"Env usado: {env_path}",
        f"Base central clientes: {CENTRAL_DB}.aw_clientes",
        f"Bases auditadas: {', '.join(databases)}",
        "Criterio: misma base + misma campana + mismo idNodo con mas de un idCliente distinto.",
        "Formato: idNodo del contador y clientes distintos que lo utilizan.",
        "",
        "RESUMEN",
        "-" * 72,
    ]

    summaries: dict[str, dict[str, Any]] = {}
    conflicts_by_database: dict[str, list[dict[str, Any]]] = {}
    for database in databases:
        summaries[database] = fetch_summary(cur, database)
        conflicts_by_database[database] = fetch_conflicts(cur, database)

    for database, summary in summaries.items():
        lines.append(
            "{db}: declaraciones={declaraciones}, con_nodo={declaraciones_con_nodo}, "
            "nodos_declarados={nodos_declarados}, clientes={clientes_declarantes}, "
            "campanas={campanas}, usos={usos}, contadores={contadores}, nodos={nodos}, "
            "parcelas={parcelas}, conflictos={conflictos}".format(db=database, **summary)
        )

    total_conflicts = sum(len(rows) for rows in conflicts_by_database.values())
    lines.extend(["", f"Total de contadores/nodos compartidos: {total_conflicts}", ""])

    for database in databases:
        conflicts = conflicts_by_database[database]
        lines.extend([f"DETALLE {database}", "-" * 72])
        if not conflicts:
            lines.extend(["Sin conflictos.", ""])
            continue

        for index, conflict in enumerate(conflicts, start=1):
            lines.append(
                f"{index}. campana={conflict['idCampana']} | "
                f"idNodo={conflict['idNodo']} | "
                f"clientes={conflict['clientes']}"
            )
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def write_report(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Genera un TXT con declaraciones donde varios clientes comparten contador/nodo."
    )
    parser.add_argument("--env", help="Ruta al .env. Por defecto busca en la raiz del proyecto.")
    parser.add_argument(
        "--databases",
        default="all",
        help="Bases a auditar: all, b1,b2,b3,b4 o hidrasmart_is_b1,...",
    )
    parser.add_argument(
        "--output",
        help="Ruta del TXT de salida. Por defecto crea contadores_compartidos_YYYYmmdd_HHMMSS.txt.",
    )
    args = parser.parse_args()

    env_path = find_env_path(args.env)
    env = load_env(env_path)
    databases = parse_databases(args.databases)
    output_path = Path(args.output).expanduser().resolve() if args.output else default_output_path()

    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env)
        with connection.cursor() as cur:
            cur.execute("SET SESSION TRANSACTION READ ONLY")
            cur.execute("START TRANSACTION READ ONLY")
            report = build_report(cur, databases, env_path)
            cur.execute("ROLLBACK")
        write_report(output_path, report)
    finally:
        close_connection(connection, temp_pem)

    print(f"TXT generado: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
