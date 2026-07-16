from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
from pathlib import Path
from typing import Any

import pymysql

import auditar_propietarios_excel_db as audit


ROOT = Path(__file__).resolve().parents[3]
DEFAULT_REPORTS_DIR = ROOT / "Importar declaraciones" / "auditoria_propietarios_excel_db"
DEFAULT_OUTPUT_DIR = ROOT / "Importar declaraciones" / "auditoria_propietarios_excel_db"


def sql_string(value: Any) -> str:
    text = str(value)
    return "'" + text.replace("\\", "\\\\").replace("'", "''") + "'"


def qname(schema: str, table: str) -> str:
    return f"`{schema.replace('`', '``')}`.`{table.replace('`', '``')}`"


def parse_ids(value: str) -> list[int]:
    ids: list[int] = []
    for piece in str(value or "").split(","):
        piece = piece.strip()
        if piece:
            ids.append(int(piece))
    return ids


def load_csv(path: Path) -> list[dict[str, str]]:
    if not path.exists():
        return []
    with path.open(encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle))


def fetch_poligonos_by_parent(
    cur: pymysql.cursors.DictCursor,
    schema: str,
    parents: list[str],
) -> dict[str, list[str]]:
    result: dict[str, list[str]] = {}
    chunk = 300
    for start in range(0, len(parents), chunk):
        part = parents[start : start + chunk]
        where = " OR ".join(["refcatPoligono = %s OR refcatPoligono LIKE %s" for _ in part])
        params: list[str] = []
        for refcat in part:
            params.extend([refcat, refcat + "_"])
        cur.execute(
            f"""
            SELECT refcatPoligono
            FROM {qname(schema, "ge_poligonoscultivo")}
            WHERE {where}
            ORDER BY refcatPoligono
            """,
            params,
        )
        for row in cur.fetchall():
            child = audit.normalize_refcat(row["refcatPoligono"])
            parent = audit.parent_refcat(child)
            result.setdefault(parent, []).append(child)
    return result


def fetch_relation_ids(
    cur: pymysql.cursors.DictCursor,
    schema: str,
    table: str,
    ref_column: str,
    refcats: list[str],
) -> dict[str, set[int]]:
    result: dict[str, set[int]] = {}
    chunk = 500
    for start in range(0, len(refcats), chunk):
        part = refcats[start : start + chunk]
        placeholders = ",".join(["%s"] * len(part))
        cur.execute(
            f"""
            SELECT `{ref_column}` AS refcat, idCliente
            FROM {qname(schema, table)}
            WHERE `{ref_column}` IN ({placeholders})
            """,
            part,
        )
        for row in cur.fetchall():
            refcat = audit.normalize_refcat(row["refcat"])
            result.setdefault(refcat, set()).add(int(row["idCliente"]))
    return result


def build_values_insert(table: str, columns: list[str], rows: list[tuple[Any, ...]]) -> str:
    if not rows:
        return ""
    column_sql = ", ".join(f"`{column}`" for column in columns)
    values = []
    for row in rows:
        values.append(
            "("
            + ", ".join(str(value) if isinstance(value, int) else sql_string(value) for value in row)
            + ")"
        )
    return f"INSERT IGNORE INTO {table} ({column_sql}) VALUES\n  " + ",\n  ".join(values) + ";"


def generate_sql(reports_dir: Path, output_dir: Path) -> dict[str, Any]:
    parcela_rows = load_csv(reports_dir / "parcela_cliente_mismatch.csv")
    poligono_rows = load_csv(reports_dir / "poligono_cliente_mismatch.csv")
    missing_clients = load_csv(reports_dir / "missing_client_in_aw_clientes.csv")

    env = audit.load_env(ROOT / ".env")
    conn, temp_pem = audit.connect_mysql(env)
    try:
        with conn.cursor() as cur:
            by_db_parcela: dict[str, list[dict[str, str]]] = {}
            by_db_poligono: dict[str, list[dict[str, str]]] = {}
            for row in parcela_rows:
                by_db_parcela.setdefault(row["db"], []).append(row)
            for row in poligono_rows:
                by_db_poligono.setdefault(row["db"], []).append(row)

            inserts_parcela: dict[str, list[tuple[str, int, int]]] = {}
            updates_parcela: dict[str, list[tuple[str, int, int]]] = {}
            skipped: list[dict[str, Any]] = []

            for db, rows in by_db_parcela.items():
                refcats = [row["refcat"] for row in rows]
                actual_map = fetch_relation_ids(cur, db, "parcela_cliente", "refCat", refcats)
                for row in rows:
                    expected_ids = parse_ids(row["expected_idCliente"])
                    if len(expected_ids) != 1:
                        skipped.append({**row, "motivo": "expected_idCliente no es unico"})
                        continue
                    expected = expected_ids[0]
                    actual = actual_map.get(row["refcat"], set())
                    if actual == {expected}:
                        continue
                    if not actual:
                        inserts_parcela.setdefault(db, []).append((row["refcat"], expected, 100))
                    elif len(actual) == 1:
                        updates_parcela.setdefault(db, []).append((row["refcat"], next(iter(actual)), expected))
                    else:
                        skipped.append({**row, "motivo": f"relacion parcela ambigua: {sorted(actual)}"})

            inserts_poligono: dict[str, list[tuple[str, int, int]]] = {}
            updates_poligono: dict[str, list[tuple[str, int, int]]] = {}

            for db, rows in by_db_poligono.items():
                parents = sorted({row["refcat"] for row in rows})
                children_by_parent = fetch_poligonos_by_parent(cur, db, parents)
                all_children = sorted({child for children in children_by_parent.values() for child in children})
                actual_map = fetch_relation_ids(cur, db, "poligono_cliente", "refcatPoligono", all_children)

                row_by_parent = {row["refcat"]: row for row in rows}
                for parent in parents:
                    row = row_by_parent[parent]
                    expected_ids = parse_ids(row["expected_idCliente"])
                    if len(expected_ids) != 1:
                        skipped.append({**row, "motivo": "expected_idCliente no es unico"})
                        continue
                    expected = expected_ids[0]
                    children = children_by_parent.get(parent, [])
                    if not children:
                        skipped.append({**row, "motivo": "sin ge_poligonoscultivo para ese refcat padre"})
                        continue
                    for child in children:
                        actual = actual_map.get(child, set())
                        if actual == {expected}:
                            continue
                        if not actual:
                            inserts_poligono.setdefault(db, []).append((child, expected, 100))
                        elif len(actual) == 1:
                            updates_poligono.setdefault(db, []).append((child, next(iter(actual)), expected))
                        else:
                            skipped.append(
                                {**row, "refcatPoligono": child, "motivo": f"relacion poligono ambigua: {sorted(actual)}"}
                            )

            output_dir.mkdir(parents=True, exist_ok=True)
            sql_path = output_dir / "reparar_propietarios_parcela_poligono.sql"
            skipped_path = output_dir / "reparar_propietarios_no_automaticos.csv"
            summary_path = output_dir / "reparar_propietarios_resumen.json"

            lines: list[str] = [
                "-- Reparacion conservadora de propietarios desde 2usuariosParcelasUsos 1_con_refcat.xlsx",
                f"-- Generado: {dt.datetime.now().isoformat(timespec='seconds')}",
                "-- No modifica relaciones ya correctas.",
                "-- INSERT IGNORE evita duplicar relaciones existentes.",
                "-- UPDATE solo aparece cuando existe exactamente una relacion con otro idCliente.",
                "",
                "START TRANSACTION;",
                "",
            ]

            for db in audit.BASE_DBS:
                rows = inserts_parcela.get(db, [])
                if rows:
                    lines.append(f"-- {db}.parcela_cliente: relaciones faltantes")
                    lines.append(build_values_insert(qname(db, "parcela_cliente"), ["refCat", "idCliente", "porcentajePropiedad"], rows))
                    lines.append("")

                updates = updates_parcela.get(db, [])
                if updates:
                    lines.append(f"-- {db}.parcela_cliente: relaciones existentes con cliente incorrecto")
                    for refcat, actual, expected in updates:
                        lines.append(
                            f"UPDATE {qname(db, 'parcela_cliente')} "
                            f"SET `idCliente` = {expected}, `porcentajePropiedad` = 100 "
                            f"WHERE `refCat` = {sql_string(refcat)} AND `idCliente` = {actual};"
                        )
                    lines.append("")

                rows = inserts_poligono.get(db, [])
                if rows:
                    lines.append(f"-- {db}.poligono_cliente: relaciones faltantes")
                    lines.append(
                        build_values_insert(
                            qname(db, "poligono_cliente"),
                            ["refcatPoligono", "idCliente", "porcentajePropiedad"],
                            rows,
                        )
                    )
                    lines.append("")

                updates = updates_poligono.get(db, [])
                if updates:
                    lines.append(f"-- {db}.poligono_cliente: relaciones existentes con cliente incorrecto")
                    for refcat, actual, expected in updates:
                        lines.append(
                            f"UPDATE {qname(db, 'poligono_cliente')} "
                            f"SET `idCliente` = {expected}, `porcentajePropiedad` = 100 "
                            f"WHERE `refcatPoligono` = {sql_string(refcat)} AND `idCliente` = {actual};"
                        )
                    lines.append("")

            lines.extend(
                [
                    "-- Revisa el resultado antes de confirmar.",
                    "-- COMMIT;",
                    "ROLLBACK;",
                    "",
                ]
            )
            sql_path.write_text("\n".join(lines), encoding="utf-8")

            with skipped_path.open("w", encoding="utf-8", newline="") as handle:
                fieldnames = [
                    "motivo",
                    "db",
                    "refcat",
                    "refcatPoligono",
                    "expected_idCliente",
                    "actual_idCliente",
                    "propietario",
                    "nif",
                    "n_usuario",
                    "filas_excel",
                ]
                writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
                writer.writeheader()
                for row in missing_clients:
                    writer.writerow({**row, "motivo": "cliente no encontrado en aw_clientes"})
                for row in skipped:
                    writer.writerow(row)

            summary = {
                "sql_path": str(sql_path),
                "skipped_path": str(skipped_path),
                "summary_path": str(summary_path),
                "parcela_insert_count": sum(len(rows) for rows in inserts_parcela.values()),
                "parcela_update_count": sum(len(rows) for rows in updates_parcela.values()),
                "poligono_insert_count": sum(len(rows) for rows in inserts_poligono.values()),
                "poligono_update_count": sum(len(rows) for rows in updates_poligono.values()),
                "non_automatic_count": len(missing_clients) + len(skipped),
                "by_database": {
                    db: {
                        "parcela_inserts": len(inserts_parcela.get(db, [])),
                        "parcela_updates": len(updates_parcela.get(db, [])),
                        "poligono_inserts": len(inserts_poligono.get(db, [])),
                        "poligono_updates": len(updates_poligono.get(db, [])),
                    }
                    for db in audit.BASE_DBS
                },
            }
            summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
            return summary
    finally:
        conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--reports-dir", type=Path, default=DEFAULT_REPORTS_DIR)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    args = parser.parse_args()
    print(json.dumps(generate_sql(args.reports_dir, args.output_dir), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
