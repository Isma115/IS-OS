#!/usr/bin/env python3
"""Audita declaraciones con area declarada mayor que el poligono base.

Lee la conexion MySQL desde .env y ejecuta solo SELECT sobre:
- ge_poligonoscultivo.dimension
- aw_declaracionescultivos.areaDeclarada
- aw_declaracionescultivos_usos.area
"""

from __future__ import annotations

import argparse
import csv
import os
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
DEFAULT_DATABASES = (
    "hidrasmart_is_b1",
    "hidrasmart_is_b2",
    "hidrasmart_is_b3",
    "hidrasmart_is_b4",
    "hidrasmart_is_b5",
    "hidrasmart_is",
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


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def load_env(path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = normalize_text(env.get("AZURE_MYSQL_HOST"))
    user = normalize_text(env.get("AZURE_MYSQL_USER") or env.get("USUARIO"))
    password = normalize_text(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE"))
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


def connect_mysql(env: dict[str, Any]) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": CENTRAL_DB,
        "charset": "utf8mb4",
        "autocommit": True,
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
    return f"`{schema.replace('`', '``')}`.`{table.replace('`', '``')}`"


def parse_databases(value: str | None) -> list[str]:
    if not value or value.strip().lower() in {"all", "todas", "todos"}:
        return list(DEFAULT_DATABASES)

    databases: list[str] = []
    for raw_item in value.split(","):
        item = raw_item.strip()
        if not item:
            continue
        lowered = item.lower()
        if lowered.startswith("b") and lowered[1:].isdigit():
            item = f"hidrasmart_is_{lowered}"
        elif lowered.isdigit():
            item = f"hidrasmart_is_b{lowered}"
        if item not in DEFAULT_DATABASES:
            allowed = ", ".join(DEFAULT_DATABASES)
            raise ValueError(f"Base no permitida: {item}. Permitidas: {allowed}")
        databases.append(item)
    return list(dict.fromkeys(databases))


def table_exists(cur: pymysql.cursors.DictCursor, database: str, table: str) -> bool:
    cur.execute(
        """
        SELECT COUNT(*) AS total
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
        """,
        (database, table),
    )
    return bool((cur.fetchone() or {}).get("total"))


def column_exists(cur: pymysql.cursors.DictCursor, database: str, table: str, column: str) -> bool:
    cur.execute(
        """
        SELECT COUNT(*) AS total
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND COLUMN_NAME = %s
        """,
        (database, table, column),
    )
    return bool((cur.fetchone() or {}).get("total"))


def validate_schema(cur: pymysql.cursors.DictCursor, database: str) -> list[str]:
    errors: list[str] = []
    required_tables = (
        "ge_poligonoscultivo",
        "aw_declaracionescultivos",
        "aw_declaracionescultivos_usos",
    )
    for table in required_tables:
        if not table_exists(cur, database, table):
            errors.append(f"Falta tabla {database}.{table}")

    required_columns = (
        ("ge_poligonoscultivo", "refcatPoligono"),
        ("ge_poligonoscultivo", "dimension"),
        ("aw_declaracionescultivos", "idDeclaracion"),
        ("aw_declaracionescultivos", "refcatPoligono"),
        ("aw_declaracionescultivos", "idCampana"),
        ("aw_declaracionescultivos", "idCliente"),
        ("aw_declaracionescultivos", "areaDeclarada"),
        ("aw_declaracionescultivos_usos", "idDeclaracion"),
        ("aw_declaracionescultivos_usos", "area"),
    )
    for table, column in required_columns:
        if table_exists(cur, database, table) and not column_exists(cur, database, table, column):
            errors.append(f"Falta columna {database}.{table}.{column}")
    return errors


def fetch_declaration_overflows(
    cur: pymysql.cursors.DictCursor,
    database: str,
    tolerance: float,
) -> list[dict[str, Any]]:
    pc = qname(database, "ge_poligonoscultivo")
    dec = qname(database, "aw_declaracionescultivos")
    usos = qname(database, "aw_declaracionescultivos_usos")
    cur.execute(
        f"""
        SELECT
            %s AS database_name,
            d.idCampana,
            d.idDeclaracion,
            d.refcatPoligono,
            d.idCliente,
            pc.dimension AS area_poligono_ha,
            d.areaDeclarada AS area_declarada_ha,
            COALESCE(SUM(u.area), 0) AS area_usos_ha,
            COUNT(u.idDeclaracion) AS usos,
            ROUND(d.areaDeclarada - pc.dimension, 6) AS exceso_declaracion_ha,
            ROUND(COALESCE(SUM(u.area), 0) - pc.dimension, 6) AS exceso_usos_ha,
            ROUND(d.areaDeclarada - COALESCE(SUM(u.area), 0), 6) AS diferencia_decl_vs_usos_ha
        FROM {dec} d
        INNER JOIN {pc} pc
            ON pc.refcatPoligono = d.refcatPoligono
        LEFT JOIN {usos} u
            ON u.idDeclaracion = d.idDeclaracion
        WHERE pc.dimension IS NOT NULL
          AND d.areaDeclarada IS NOT NULL
        GROUP BY
            d.idCampana,
            d.idDeclaracion,
            d.refcatPoligono,
            d.idCliente,
            pc.dimension,
            d.areaDeclarada
        HAVING d.areaDeclarada > pc.dimension + %s
        ORDER BY exceso_declaracion_ha DESC, d.idCampana, d.refcatPoligono, d.idDeclaracion
        """,
        (database, tolerance),
    )
    return list(cur.fetchall())


def fetch_polygon_campaign_overflows(
    cur: pymysql.cursors.DictCursor,
    database: str,
    tolerance: float,
) -> list[dict[str, Any]]:
    pc = qname(database, "ge_poligonoscultivo")
    dec = qname(database, "aw_declaracionescultivos")
    usos = qname(database, "aw_declaracionescultivos_usos")
    cur.execute(
        f"""
        SELECT
            %s AS database_name,
            d.idCampana,
            d.refcatPoligono,
            pc.dimension AS area_poligono_ha,
            SUM(d.areaDeclarada) AS area_declarada_total_ha,
            COALESCE(SUM(usos_por_dec.area_usos), 0) AS area_usos_total_ha,
            COUNT(*) AS declaraciones,
            COUNT(DISTINCT d.idCliente) AS clientes,
            ROUND(SUM(d.areaDeclarada) - pc.dimension, 6) AS exceso_declaraciones_ha,
            ROUND(COALESCE(SUM(usos_por_dec.area_usos), 0) - pc.dimension, 6) AS exceso_usos_ha
        FROM {dec} d
        INNER JOIN {pc} pc
            ON pc.refcatPoligono = d.refcatPoligono
        LEFT JOIN (
            SELECT idDeclaracion, SUM(area) AS area_usos
            FROM {usos}
            GROUP BY idDeclaracion
        ) usos_por_dec
            ON usos_por_dec.idDeclaracion = d.idDeclaracion
        WHERE pc.dimension IS NOT NULL
          AND d.areaDeclarada IS NOT NULL
        GROUP BY d.idCampana, d.refcatPoligono, pc.dimension
        HAVING SUM(d.areaDeclarada) > pc.dimension + %s
        ORDER BY exceso_declaraciones_ha DESC, d.idCampana, d.refcatPoligono
        """,
        (database, tolerance),
    )
    return list(cur.fetchall())


def fetch_area_mismatches(
    cur: pymysql.cursors.DictCursor,
    database: str,
    tolerance: float,
) -> list[dict[str, Any]]:
    dec = qname(database, "aw_declaracionescultivos")
    usos = qname(database, "aw_declaracionescultivos_usos")
    cur.execute(
        f"""
        SELECT
            %s AS database_name,
            d.idCampana,
            d.idDeclaracion,
            d.refcatPoligono,
            d.idCliente,
            d.areaDeclarada AS area_declarada_ha,
            COALESCE(SUM(u.area), 0) AS area_usos_ha,
            COUNT(u.idDeclaracion) AS usos,
            ROUND(d.areaDeclarada - COALESCE(SUM(u.area), 0), 6) AS diferencia_decl_vs_usos_ha
        FROM {dec} d
        LEFT JOIN {usos} u
            ON u.idDeclaracion = d.idDeclaracion
        WHERE d.areaDeclarada IS NOT NULL
        GROUP BY
            d.idCampana,
            d.idDeclaracion,
            d.refcatPoligono,
            d.idCliente,
            d.areaDeclarada
        HAVING ABS(d.areaDeclarada - COALESCE(SUM(u.area), 0)) > %s
        ORDER BY ABS(diferencia_decl_vs_usos_ha) DESC, d.idCampana, d.refcatPoligono, d.idDeclaracion
        """,
        (database, tolerance),
    )
    return list(cur.fetchall())


def fetch_summary(cur: pymysql.cursors.DictCursor, database: str, tolerance: float) -> dict[str, Any]:
    pc = qname(database, "ge_poligonoscultivo")
    dec = qname(database, "aw_declaracionescultivos")
    usos = qname(database, "aw_declaracionescultivos_usos")
    cur.execute(
        f"""
        SELECT
            %s AS database_name,
            (SELECT COUNT(*) FROM {pc}) AS poligonos,
            (SELECT COUNT(*) FROM {dec}) AS declaraciones,
            (SELECT COUNT(*) FROM {usos}) AS usos,
            SUM(pc.dimension IS NULL) AS poligonos_sin_dimension,
            MIN(pc.dimension) AS min_dimension_ha,
            MAX(pc.dimension) AS max_dimension_ha
        FROM {pc} pc
        """,
        (database,),
    )
    summary = cur.fetchone() or {"database_name": database}
    summary["declaraciones_mayores_que_poligono"] = len(
        fetch_declaration_overflows(cur, database, tolerance)
    )
    summary["poligonos_campana_mayores_que_base"] = len(
        fetch_polygon_campaign_overflows(cur, database, tolerance)
    )
    summary["declaraciones_area_distinta_a_usos"] = len(fetch_area_mismatches(cur, database, tolerance))
    return summary


def format_float(value: Any) -> str:
    if value is None:
        return ""
    try:
        return f"{float(value):.6f}".rstrip("0").rstrip(".")
    except (TypeError, ValueError):
        return str(value)


def default_output_base() -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return project_root() / f"auditoria_areas_declaraciones_{stamp}"


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    if rows:
        fieldnames = list(rows[0].keys())
    else:
        fieldnames = ["sin_resultados"]
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        if rows:
            writer.writerows(rows)


def build_report(
    summaries: list[dict[str, Any]],
    declaration_overflows: list[dict[str, Any]],
    polygon_campaign_overflows: list[dict[str, Any]],
    area_mismatches: list[dict[str, Any]],
    schema_errors: list[str],
    env_path: Path,
    tolerance: float,
) -> str:
    lines = [
        "AUDITORIA DE AREAS DE DECLARACIONES DE CULTIVO",
        "=" * 78,
        f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"Env usado: {env_path}",
        f"Tolerancia: {tolerance} ha",
        "Criterio principal: aw_declaracionescultivos.areaDeclarada > ge_poligonoscultivo.dimension.",
        "Comprobacion adicional: areaDeclarada frente a SUM(aw_declaracionescultivos_usos.area).",
        "",
    ]

    if schema_errors:
        lines.extend(["ERRORES DE ESQUEMA", "-" * 78])
        lines.extend(schema_errors)
        lines.append("")

    lines.extend(["RESUMEN", "-" * 78])
    for row in summaries:
        lines.append(
            "{database_name}: poligonos={poligonos}, declaraciones={declaraciones}, usos={usos}, "
            "poligonos_sin_dimension={poligonos_sin_dimension}, "
            "declaraciones_mayores_que_poligono={declaraciones_mayores_que_poligono}, "
            "poligonos_campana_mayores_que_base={poligonos_campana_mayores_que_base}, "
            "declaraciones_area_distinta_a_usos={declaraciones_area_distinta_a_usos}".format(**row)
        )

    lines.extend(
        [
            "",
            f"Total declaraciones individuales mayores que su poligono: {len(declaration_overflows)}",
            f"Total poligonos por campana con suma de declaraciones mayor que base: {len(polygon_campaign_overflows)}",
            f"Total declaraciones donde areaDeclarada != suma de usos: {len(area_mismatches)}",
            "",
            "TOP DECLARACIONES MAYORES QUE POLIGONO",
            "-" * 78,
        ]
    )
    if not declaration_overflows:
        lines.append("Sin casos.")
    for row in declaration_overflows[:100]:
        lines.append(
            "{database_name} | campana={idCampana} | idDeclaracion={idDeclaracion} | "
            "refcatPoligono={refcatPoligono} | idCliente={idCliente} | "
            "poligono={area_poligono_ha} ha | declarada={area_declarada_ha} ha | "
            "usos={area_usos_ha} ha | exceso={exceso_declaracion_ha} ha | "
            "dif_decl_usos={diferencia_decl_vs_usos_ha} ha".format(
                **{key: format_float(value) for key, value in row.items()}
            )
        )

    lines.extend(["", "TOP POLIGONOS/CAMPANA CON SUMA DECLARADA MAYOR QUE BASE", "-" * 78])
    if not polygon_campaign_overflows:
        lines.append("Sin casos.")
    for row in polygon_campaign_overflows[:100]:
        lines.append(
            "{database_name} | campana={idCampana} | refcatPoligono={refcatPoligono} | "
            "poligono={area_poligono_ha} ha | declarada_total={area_declarada_total_ha} ha | "
            "usos_total={area_usos_total_ha} ha | declaraciones={declaraciones} | "
            "clientes={clientes} | exceso={exceso_declaraciones_ha} ha".format(
                **{key: format_float(value) for key, value in row.items()}
            )
        )

    lines.extend(["", "TOP DIFERENCIAS areaDeclarada VS SUM(usos.area)", "-" * 78])
    if not area_mismatches:
        lines.append("Sin casos.")
    for row in area_mismatches[:100]:
        lines.append(
            "{database_name} | campana={idCampana} | idDeclaracion={idDeclaracion} | "
            "refcatPoligono={refcatPoligono} | idCliente={idCliente} | "
            "declarada={area_declarada_ha} ha | usos={area_usos_ha} ha | "
            "diferencia={diferencia_decl_vs_usos_ha} ha".format(
                **{key: format_float(value) for key, value in row.items()}
            )
        )
    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Audita areas de declaraciones mayores que ge_poligonoscultivo.dimension."
    )
    parser.add_argument("--env", help="Ruta al .env. Por defecto busca en el proyecto.")
    parser.add_argument(
        "--databases",
        default="all",
        help="Bases a auditar: all, b1,b2,b3,b4,b5 o hidrasmart_is_b1,...",
    )
    parser.add_argument(
        "--tolerance",
        type=float,
        default=0.0001,
        help="Margen en hectareas para evitar falsos positivos por redondeo.",
    )
    parser.add_argument("--output-base", help="Ruta base sin extension para TXT y CSV.")
    args = parser.parse_args()

    env_path = find_env_path(args.env)
    env = load_env(env_path)
    databases = parse_databases(args.databases)
    output_base = Path(args.output_base).expanduser() if args.output_base else default_output_base()

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env)
        with connection.cursor() as cur:
            schema_errors: list[str] = []
            summaries: list[dict[str, Any]] = []
            declaration_overflows: list[dict[str, Any]] = []
            polygon_campaign_overflows: list[dict[str, Any]] = []
            area_mismatches: list[dict[str, Any]] = []

            for database in databases:
                errors = validate_schema(cur, database)
                schema_errors.extend(errors)
                if errors:
                    continue
                summaries.append(fetch_summary(cur, database, args.tolerance))
                declaration_overflows.extend(fetch_declaration_overflows(cur, database, args.tolerance))
                polygon_campaign_overflows.extend(
                    fetch_polygon_campaign_overflows(cur, database, args.tolerance)
                )
                area_mismatches.extend(fetch_area_mismatches(cur, database, args.tolerance))

        txt_path = output_base.with_suffix(".txt")
        declaration_csv_path = output_base.with_name(output_base.name + "_declaraciones_mayores.csv")
        polygon_csv_path = output_base.with_name(output_base.name + "_poligonos_campana_mayores.csv")
        mismatches_csv_path = output_base.with_name(output_base.name + "_diferencias_usos.csv")

        txt_path.write_text(
            build_report(
                summaries,
                declaration_overflows,
                polygon_campaign_overflows,
                area_mismatches,
                schema_errors,
                env_path,
                args.tolerance,
            ),
            encoding="utf-8",
        )
        write_csv(declaration_csv_path, declaration_overflows)
        write_csv(polygon_csv_path, polygon_campaign_overflows)
        write_csv(mismatches_csv_path, area_mismatches)

        print(f"Informe TXT: {txt_path}")
        print(f"CSV declaraciones individuales: {declaration_csv_path}")
        print(f"CSV poligonos/campana agregados: {polygon_csv_path}")
        print(f"CSV diferencias declaracion/usos: {mismatches_csv_path}")
        print(f"Declaraciones individuales mayores que poligono: {len(declaration_overflows)}")
        print(f"Poligonos/campana con suma mayor que base: {len(polygon_campaign_overflows)}")
        print(f"Diferencias areaDeclarada vs usos: {len(area_mismatches)}")
        if schema_errors:
            print(f"Errores de esquema: {len(schema_errors)}")
            return 2
        return 1 if declaration_overflows or polygon_campaign_overflows or area_mismatches else 0
    finally:
        close_connection(connection, temp_pem)


if __name__ == "__main__":
    raise SystemExit(main())
