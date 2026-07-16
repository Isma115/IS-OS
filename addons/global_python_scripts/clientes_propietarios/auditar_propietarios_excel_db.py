from __future__ import annotations

import argparse
import collections
import csv
import json
import os
import re
import tempfile
from pathlib import Path
from typing import Any

import openpyxl
import pymysql

try:
    from dotenv import dotenv_values
except Exception:  # pragma: no cover - fallback for local environments
    dotenv_values = None


ROOT = Path(__file__).resolve().parents[3]
DEFAULT_EXCEL = ROOT / "Importar declaraciones" / "2usuariosParcelasUsos 1_con_refcat.xlsx"
CENTRAL_DB = "hidrasmart_is"
BASE_DBS = [f"hidrasmart_is_b{i}" for i in range(1, 6)]
TRUTHY = {"1", "true", "yes", "y", "on", "si", "sí"}

SECTOR_TO_DB = {
    "1": "hidrasmart_is_b1",
    "2": "hidrasmart_is_b2",
    "6": "hidrasmart_is_b2",
    "3": "hidrasmart_is_b3",
    "4": "hidrasmart_is_b4",
    "5": "hidrasmart_is_b5",
}


def clean(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return re.sub(r"\s+", " ", text)


def normalize_refcat(value: Any) -> str:
    return clean(value).upper().replace(" ", "")


def parent_refcat(refcat: str) -> str:
    refcat = normalize_refcat(refcat)
    if len(refcat) >= 15 and refcat[-1].isalpha() and refcat[-2].isdigit():
        return refcat[:-1]
    return refcat


def sector_number(value: Any) -> str:
    text = clean(value).upper()
    match = re.search(r"\d+", text)
    return match.group(0) if match else ""


def sector_db(value: Any) -> str:
    number = sector_number(value)
    return SECTOR_TO_DB.get(number, "")


def owner_key(row: tuple[Any, ...], idx: dict[str, int]) -> tuple[str, str]:
    nif = clean(row[idx["nif"]]).upper().replace(" ", "")
    user_number = clean(row[idx["nº usuario"]])
    name = clean(row[idx["propietario"]]).upper()
    if nif:
        return "nif", nif
    if user_number:
        return "n_usuario", user_number
    return "nombre", name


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


def qname(schema: str, table: str) -> str:
    return f"`{schema.replace('`', '``')}`.`{table.replace('`', '``')}`"


def fetch_columns(cur: pymysql.cursors.DictCursor, schema: str, table: str) -> list[str]:
    cur.execute(
        """
        SELECT COLUMN_NAME
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
        ORDER BY ORDINAL_POSITION
        """,
        (schema, table),
    )
    return [str(row["COLUMN_NAME"]) for row in cur.fetchall()]


def require_column(columns: list[str], candidates: list[str], table: str) -> str:
    lowered = {col.lower(): col for col in columns}
    for candidate in candidates:
        if candidate.lower() in lowered:
            return lowered[candidate.lower()]
    raise ValueError(f"No encuentro ninguna columna {candidates!r} en {table}: {columns}")


def fetch_client_ids(cur: pymysql.cursors.DictCursor) -> dict[tuple[str, str], int]:
    columns = fetch_columns(cur, CENTRAL_DB, "aw_clientes")
    id_col = require_column(columns, ["idCliente", "id"], "aw_clientes")
    nif_col = require_column(columns, ["nif", "NIF", "dni", "DNI"], "aw_clientes")
    name_col = require_column(columns, ["nombre", "nombreCliente", "cliente", "propietario"], "aw_clientes")
    surname_col = "apellidos" if "apellidos" in columns else ""

    cur.execute(
        f"""
        SELECT `{id_col}` AS idCliente, `{nif_col}` AS nif, `{name_col}` AS name
               {f", `{surname_col}` AS surname" if surname_col else ""}
        FROM {qname(CENTRAL_DB, "aw_clientes")}
        """
    )

    result: dict[tuple[str, str], int] = {}
    for row in cur.fetchall():
        client_id = int(row["idCliente"])
        nif = clean(row.get("nif")).upper().replace(" ", "")
        user_number = str(client_id)
        name = clean(f"{clean(row.get('surname'))} {clean(row.get('name'))}").upper()
        if nif:
            result.setdefault(("nif", nif), client_id)
        if user_number:
            result.setdefault(("n_usuario", user_number), client_id)
            result.setdefault(("n_usuario", user_number.zfill(5)), client_id)
        if name:
            result.setdefault(("nombre", name), client_id)
    return result


def fetch_relation_map(
    cur: pymysql.cursors.DictCursor,
    schema: str,
    table: str,
    ref_col_candidates: list[str],
    normalize_to_parent: bool = False,
) -> dict[str, set[int]]:
    columns = fetch_columns(cur, schema, table)
    ref_col = require_column(columns, ref_col_candidates, f"{schema}.{table}")
    client_col = require_column(columns, ["idCliente", "id_cliente", "cliente_id"], f"{schema}.{table}")
    cur.execute(
        f"""
        SELECT `{ref_col}` AS refcat, `{client_col}` AS idCliente
        FROM {qname(schema, table)}
        WHERE `{ref_col}` IS NOT NULL AND `{client_col}` IS NOT NULL
        """
    )
    result: dict[str, set[int]] = collections.defaultdict(set)
    for row in cur.fetchall():
        refcat = normalize_refcat(row["refcat"])
        if normalize_to_parent:
            refcat = parent_refcat(refcat)
        if refcat:
            result[refcat].add(int(row["idCliente"]))
    return result


def load_expected_from_excel(excel_path: Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb["listadoSuperficiesUsos"]
    rows = ws.iter_rows(values_only=True)
    headers = [clean(value) for value in next(rows)]
    idx = {header: index for index, header in enumerate(headers)}

    grouped: dict[tuple[str, str], dict[str, Any]] = collections.defaultdict(
        lambda: {"owners": {}, "rows": [], "sectors": set()}
    )
    sector_counts: collections.Counter[str] = collections.Counter()
    blank_refcat_rows = 0
    unknown_sector_rows = 0

    for excel_row, row in enumerate(rows, start=2):
        refcat = normalize_refcat(row[idx["refcat"]])
        if not refcat:
            blank_refcat_rows += 1
            continue
        db = sector_db(row[idx["sector"]])
        if not db:
            unknown_sector_rows += 1
            continue
        sector_counts[clean(row[idx["sector"]])] += 1
        parent = parent_refcat(refcat)
        key = owner_key(row, idx)
        owner_payload = {
            "key": key,
            "propietario": clean(row[idx["propietario"]]),
            "nif": clean(row[idx["nif"]]).upper().replace(" ", ""),
            "n_usuario": clean(row[idx["nº usuario"]]),
        }
        group = grouped[(db, parent)]
        group["owners"][key] = owner_payload
        group["rows"].append(excel_row)
        group["sectors"].add(clean(row[idx["sector"]]))

    single_owner = {
        key: value
        for key, value in grouped.items()
        if len(value["owners"]) == 1
    }
    multi_owner = {
        key: value
        for key, value in grouped.items()
        if len(value["owners"]) > 1
    }
    return {
        "grouped": grouped,
        "single_owner": single_owner,
        "multi_owner": multi_owner,
        "sector_counts": dict(sorted(sector_counts.items())),
        "blank_refcat_rows": blank_refcat_rows,
        "unknown_sector_rows": unknown_sector_rows,
    }


def compare() -> dict[str, Any]:
    expected = load_expected_from_excel(DEFAULT_EXCEL)
    env = load_env(ROOT / ".env")
    conn: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cur:
            client_ids = fetch_client_ids(cur)
            parcela_maps = {
                db: fetch_relation_map(cur, db, "parcela_cliente", ["refCat", "refcat", "refcatParcela"])
                for db in BASE_DBS
            }
            poligono_maps = {
                db: fetch_relation_map(
                    cur,
                    db,
                    "poligono_cliente",
                    ["refcatPoligono", "refCatPoligono", "refcat", "refCat"],
                    normalize_to_parent=True,
                )
                for db in BASE_DBS
            }

            summary: dict[str, Any] = {
                "excel": {
                    "single_owner_parent_parcels": len(expected["single_owner"]),
                    "multi_owner_parent_parcels": len(expected["multi_owner"]),
                    "blank_refcat_rows": expected["blank_refcat_rows"],
                    "unknown_sector_rows": expected["unknown_sector_rows"],
                    "sector_counts": expected["sector_counts"],
                },
                "by_database": {},
                "examples": {
                    "missing_client_in_aw_clientes": [],
                    "parcela_cliente_mismatch": [],
                    "poligono_cliente_mismatch": [],
                    "tables_disagree": [],
                },
                "details": {
                    "missing_client_in_aw_clientes": [],
                    "parcela_cliente_mismatch": [],
                    "poligono_cliente_mismatch": [],
                    "tables_disagree": [],
                },
            }

            for db in BASE_DBS:
                db_items = {
                    key: value
                    for key, value in expected["single_owner"].items()
                    if key[0] == db
                }
                db_summary = {
                    "expected_single_owner": len(db_items),
                    "client_resolved": 0,
                    "client_missing": 0,
                    "parcela_cliente_ok": 0,
                    "parcela_cliente_bad": 0,
                    "poligono_cliente_ok": 0,
                    "poligono_cliente_bad": 0,
                    "both_tables_ok": 0,
                    "tables_disagree": 0,
                }
                for (item_db, parent), group in sorted(db_items.items()):
                    owner = next(iter(group["owners"].values()))
                    client_id = client_ids.get(tuple(owner["key"]))
                    if client_id is None:
                        db_summary["client_missing"] += 1
                        detail = {
                            "db": item_db,
                            "refcat": parent,
                            "owner": owner,
                            "rows": group["rows"],
                        }
                        summary["details"]["missing_client_in_aw_clientes"].append(detail)
                        if len(summary["examples"]["missing_client_in_aw_clientes"]) < 20:
                            summary["examples"]["missing_client_in_aw_clientes"].append(detail)
                        continue
                    db_summary["client_resolved"] += 1
                    expected_ids = {client_id}
                    parcela_ids = parcela_maps[item_db].get(parent, set())
                    poligono_ids = poligono_maps[item_db].get(parent, set())
                    parcela_ok = parcela_ids == expected_ids
                    poligono_ok = poligono_ids == expected_ids
                    if parcela_ok:
                        db_summary["parcela_cliente_ok"] += 1
                    else:
                        db_summary["parcela_cliente_bad"] += 1
                        detail = {
                            "db": item_db,
                            "refcat": parent,
                            "expected_idCliente": sorted(expected_ids),
                            "actual_idCliente": sorted(parcela_ids),
                            "owner": owner,
                            "rows": group["rows"],
                        }
                        summary["details"]["parcela_cliente_mismatch"].append(detail)
                        if len(summary["examples"]["parcela_cliente_mismatch"]) < 20:
                            summary["examples"]["parcela_cliente_mismatch"].append(detail)
                    if poligono_ok:
                        db_summary["poligono_cliente_ok"] += 1
                    else:
                        db_summary["poligono_cliente_bad"] += 1
                        detail = {
                            "db": item_db,
                            "refcat": parent,
                            "expected_idCliente": sorted(expected_ids),
                            "actual_idCliente": sorted(poligono_ids),
                            "owner": owner,
                            "rows": group["rows"],
                        }
                        summary["details"]["poligono_cliente_mismatch"].append(detail)
                        if len(summary["examples"]["poligono_cliente_mismatch"]) < 20:
                            summary["examples"]["poligono_cliente_mismatch"].append(detail)
                    if parcela_ok and poligono_ok:
                        db_summary["both_tables_ok"] += 1
                    if parcela_ids != poligono_ids:
                        db_summary["tables_disagree"] += 1
                        detail = {
                            "db": item_db,
                            "refcat": parent,
                            "parcela_cliente": sorted(parcela_ids),
                            "poligono_cliente": sorted(poligono_ids),
                            "owner": owner,
                            "rows": group["rows"],
                        }
                        summary["details"]["tables_disagree"].append(detail)
                        if len(summary["examples"]["tables_disagree"]) < 20:
                            summary["examples"]["tables_disagree"].append(detail)
                summary["by_database"][db] = db_summary
            return summary
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()


def write_csv_reports(summary: dict[str, Any], output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []

    summary_path = output_dir / "resumen_propietarios_excel_db.csv"
    with summary_path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "db",
                "expected_single_owner",
                "client_resolved",
                "client_missing",
                "parcela_cliente_ok",
                "parcela_cliente_bad",
                "poligono_cliente_ok",
                "poligono_cliente_bad",
                "both_tables_ok",
                "tables_disagree",
            ],
        )
        writer.writeheader()
        for db, row in summary["by_database"].items():
            writer.writerow({"db": db, **row})
    written.append(summary_path)

    def flatten(row: dict[str, Any], category: str) -> dict[str, Any]:
        owner = row.get("owner") or {}
        return {
            "categoria": category,
            "db": row.get("db", ""),
            "refcat": row.get("refcat", ""),
            "expected_idCliente": ",".join(map(str, row.get("expected_idCliente", []))),
            "actual_idCliente": ",".join(map(str, row.get("actual_idCliente", []))),
            "parcela_cliente": ",".join(map(str, row.get("parcela_cliente", []))),
            "poligono_cliente": ",".join(map(str, row.get("poligono_cliente", []))),
            "propietario": owner.get("propietario", ""),
            "nif": owner.get("nif", ""),
            "n_usuario": owner.get("n_usuario", ""),
            "filas_excel": ",".join(map(str, row.get("rows", []))),
        }

    for category, rows in summary["details"].items():
        path = output_dir / f"{category}.csv"
        with path.open("w", encoding="utf-8", newline="") as handle:
            writer = csv.DictWriter(
                handle,
                fieldnames=[
                    "categoria",
                    "db",
                    "refcat",
                    "expected_idCliente",
                    "actual_idCliente",
                    "parcela_cliente",
                    "poligono_cliente",
                    "propietario",
                    "nif",
                    "n_usuario",
                    "filas_excel",
                ],
            )
            writer.writeheader()
            for row in rows:
                writer.writerow(flatten(row, category))
        written.append(path)
    return written


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--schema-only", action="store_true")
    parser.add_argument("--reports-dir", type=Path)
    args = parser.parse_args()

    if args.schema_only:
        env = load_env(ROOT / ".env")
        conn, temp_pem = connect_mysql(env)
        try:
            with conn.cursor() as cur:
                out = {f"{CENTRAL_DB}.aw_clientes": fetch_columns(cur, CENTRAL_DB, "aw_clientes")}
                for db in BASE_DBS:
                    out[f"{db}.parcela_cliente"] = fetch_columns(cur, db, "parcela_cliente")
                    out[f"{db}.poligono_cliente"] = fetch_columns(cur, db, "poligono_cliente")
                print(json.dumps(out, ensure_ascii=False, indent=2))
        finally:
            conn.close()
            if temp_pem and Path(temp_pem).exists():
                Path(temp_pem).unlink()
        return

    summary = compare()
    if args.reports_dir:
        written = write_csv_reports(summary, args.reports_dir)
        summary["_written_reports"] = [str(path) for path in written]
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
