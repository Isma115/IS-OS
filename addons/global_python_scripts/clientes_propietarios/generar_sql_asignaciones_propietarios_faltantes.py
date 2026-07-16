from __future__ import annotations

import argparse
import collections
import csv
import datetime as dt
import json
import re
import unicodedata
from pathlib import Path
from typing import Any, Iterable

import openpyxl
import pymysql
import xlrd

import auditar_propietarios_excel_db as audit


ROOT = Path(__file__).resolve().parents[3]
DEFAULT_EXCEL_FILES = [
    ROOT / "Importar declaraciones" / "usuariosParcelasUsos 1.xls",
    ROOT / "ficheros" / "usuariosParcelasUsos.xlsx",
]
DEFAULT_OUTPUT_DIR = ROOT / "Importar declaraciones" / "asignaciones_propietarios_faltantes"


def header_key(value: Any) -> str:
    text = audit.clean(value).lower().replace("nº", "n").replace("n°", "n").replace("º", "o")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "_", text).strip("_")


def norm_num(value: Any) -> str:
    text = audit.clean(value)
    if re.fullmatch(r"\d+", text):
        return str(int(text))
    return text.upper()


def parse_client_id(value: Any) -> int | None:
    text = audit.clean(value)
    if not text:
        return None
    if re.fullmatch(r"\d+", text):
        return int(text)
    return None


def sql_string(value: Any) -> str:
    text = str(value)
    return "'" + text.replace("\\", "\\\\").replace("'", "''") + "'"


def sql_value(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, int):
        return str(value)
    return sql_string(value)


def row_get(row: list[Any], idx: dict[str, int], names: Iterable[str]) -> Any:
    for name in names:
        pos = idx.get(name)
        if pos is not None and pos < len(row):
            return row[pos]
    return None


def iter_excel_rows(path: Path) -> Iterable[tuple[str, int, list[Any], dict[str, int]]]:
    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path))
        for sheet_name in book.sheet_names():
            sheet = book.sheet_by_name(sheet_name)
            if sheet.nrows == 0:
                continue
            headers = [header_key(value) for value in sheet.row_values(0)]
            idx = {header: index for index, header in enumerate(headers) if header}
            for row_number in range(1, sheet.nrows):
                yield sheet_name, row_number + 1, sheet.row_values(row_number), idx
        return

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            rows = sheet.iter_rows(values_only=True)
            try:
                headers_raw = next(rows)
            except StopIteration:
                continue
            headers = [header_key(value) for value in headers_raw]
            idx = {header: index for index, header in enumerate(headers) if header}
            for row_number, row in enumerate(rows, start=2):
                yield sheet_name, row_number, list(row), idx
    finally:
        workbook.close()


def fetch_aw_client_ids(cur: pymysql.cursors.DictCursor) -> set[int]:
    cur.execute(f"SELECT idCliente FROM {audit.qname(audit.CENTRAL_DB, 'aw_clientes')}")
    return {int(row["idCliente"]) for row in cur.fetchall()}


def fetch_ge_parcelas(cur: pymysql.cursors.DictCursor, schema: str) -> dict[str, Any]:
    cur.execute(
        f"""
        SELECT refCat, poligono, parcela, sector
        FROM {audit.qname(schema, 'ge_parcelas')}
        WHERE refCat IS NOT NULL
        """
    )
    by_refcat: dict[str, dict[str, Any]] = {}
    by_pol_par: dict[tuple[str, str], set[str]] = collections.defaultdict(set)
    for row in cur.fetchall():
        refcat = audit.normalize_refcat(row["refCat"])
        if not refcat:
            continue
        by_refcat[refcat] = row
        by_pol_par[(norm_num(row["poligono"]), norm_num(row["parcela"]))].add(refcat)
    return {"by_refcat": by_refcat, "by_pol_par": by_pol_par}


def fetch_ge_poligonos(cur: pymysql.cursors.DictCursor, schema: str) -> dict[str, list[str]]:
    cur.execute(
        f"""
        SELECT refcatPoligono
        FROM {audit.qname(schema, 'ge_poligonoscultivo')}
        WHERE refcatPoligono IS NOT NULL
        ORDER BY refcatPoligono
        """
    )
    by_parent: dict[str, list[str]] = collections.defaultdict(list)
    for row in cur.fetchall():
        refcat = audit.normalize_refcat(row["refcatPoligono"])
        if refcat:
            by_parent[audit.parent_refcat(refcat)].append(refcat)
    return dict(by_parent)


def fetch_relation_map(
    cur: pymysql.cursors.DictCursor,
    schema: str,
    table: str,
    ref_col: str,
) -> dict[str, set[int]]:
    cur.execute(
        f"""
        SELECT `{ref_col}` AS refcat, idCliente
        FROM {audit.qname(schema, table)}
        WHERE `{ref_col}` IS NOT NULL AND idCliente IS NOT NULL
        """
    )
    result: dict[str, set[int]] = collections.defaultdict(set)
    for row in cur.fetchall():
        refcat = audit.normalize_refcat(row["refcat"])
        if refcat:
            result[refcat].add(int(row["idCliente"]))
    return dict(result)


def load_database(cur: pymysql.cursors.DictCursor) -> dict[str, Any]:
    data: dict[str, Any] = {"aw_client_ids": fetch_aw_client_ids(cur), "bases": {}}
    for db in audit.BASE_DBS:
        data["bases"][db] = {
            "ge_parcelas": fetch_ge_parcelas(cur, db),
            "ge_poligonos_by_parent": fetch_ge_poligonos(cur, db),
            "parcela_cliente": fetch_relation_map(cur, db, "parcela_cliente", "refCat"),
            "poligono_cliente": fetch_relation_map(cur, db, "poligono_cliente", "refcatPoligono"),
        }
    return data


def resolve_excel_refcat(
    row: list[Any],
    idx: dict[str, int],
    db: str,
    db_data: dict[str, Any],
) -> tuple[str, str]:
    refcat_raw = row_get(row, idx, ["refcat", "ref_cat"])
    if audit.clean(refcat_raw):
        return audit.parent_refcat(audit.normalize_refcat(refcat_raw)), "refcat_excel"

    poligono = norm_num(row_get(row, idx, ["poligono"]))
    parcela = norm_num(row_get(row, idx, ["parcela"]))
    if not poligono or not parcela:
        return "", "sin_refcat_ni_poligono_parcela"

    matches = sorted(db_data["bases"][db]["ge_parcelas"]["by_pol_par"].get((poligono, parcela), set()))
    if len(matches) == 1:
        return matches[0], "ge_parcelas_por_poligono_parcela"
    if len(matches) > 1:
        return "", "poligono_parcela_ambiguo_en_ge_parcelas:" + ",".join(matches)
    return "", "poligono_parcela_no_en_ge_parcelas"


def load_expected_from_excels(paths: list[Path], db_data: dict[str, Any]) -> tuple[dict[tuple[str, str], Any], list[dict[str, Any]]]:
    grouped: dict[tuple[str, str], dict[str, Any]] = collections.defaultdict(
        lambda: {"owners": set(), "sources": [], "owner_rows": collections.defaultdict(list)}
    )
    issues: list[dict[str, Any]] = []

    for path in paths:
        for sheet, row_number, row, idx in iter_excel_rows(path):
            required = {"n_usuario", "sector"}
            missing_headers = sorted(required - set(idx))
            if missing_headers:
                issues.append(
                    {
                        "categoria": "cabeceras_excel_incompletas",
                        "archivo": str(path),
                        "hoja": sheet,
                        "fila": row_number,
                        "detalle": ",".join(missing_headers),
                    }
                )
                break

            client_id = parse_client_id(row_get(row, idx, ["n_usuario"]))
            if client_id is None:
                issues.append(
                    {
                        "categoria": "sin_n_usuario_valido",
                        "archivo": str(path),
                        "hoja": sheet,
                        "fila": row_number,
                        "detalle": audit.clean(row_get(row, idx, ["n_usuario"])),
                    }
                )
                continue

            db = audit.sector_db(row_get(row, idx, ["sector"]))
            if not db:
                issues.append(
                    {
                        "categoria": "sector_sin_base_datos",
                        "archivo": str(path),
                        "hoja": sheet,
                        "fila": row_number,
                        "n_usuario": client_id,
                        "detalle": audit.clean(row_get(row, idx, ["sector"])),
                    }
                )
                continue

            refcat, source = resolve_excel_refcat(row, idx, db, db_data)
            if not refcat:
                issues.append(
                    {
                        "categoria": source.split(":", 1)[0],
                        "archivo": str(path),
                        "hoja": sheet,
                        "fila": row_number,
                        "db": db,
                        "n_usuario": client_id,
                        "poligono": audit.clean(row_get(row, idx, ["poligono"])),
                        "parcela": audit.clean(row_get(row, idx, ["parcela"])),
                        "detalle": source,
                    }
                )
                continue

            owner_name = audit.clean(row_get(row, idx, ["propietario"]))
            nif = audit.clean(row_get(row, idx, ["nif", "dni"])).upper().replace(" ", "")
            key = (db, refcat)
            grouped[key]["owners"].add(client_id)
            grouped[key]["owner_rows"][client_id].append(
                {
                    "archivo": str(path),
                    "hoja": sheet,
                    "fila": row_number,
                    "propietario": owner_name,
                    "nif": nif,
                    "refcat_origen": source,
                }
            )
            grouped[key]["sources"].append(
                {
                    "archivo": str(path),
                    "hoja": sheet,
                    "fila": row_number,
                    "n_usuario": client_id,
                    "propietario": owner_name,
                    "nif": nif,
                    "refcat_origen": source,
                }
            )

    return grouped, issues


def build_insert_sql(table: str, columns: list[str], rows: list[tuple[Any, ...]]) -> str:
    if not rows:
        return ""
    column_sql = ", ".join(f"`{column}`" for column in columns)
    values_sql = []
    for row in rows:
        values_sql.append(
            "("
            + ", ".join(sql_value(value) for value in row)
            + ")"
        )
    return f"INSERT IGNORE INTO {table} ({column_sql}) VALUES\n  " + ",\n  ".join(values_sql) + ";"


def first_source(group: dict[str, Any], owner_id: int) -> dict[str, Any]:
    rows = group["owner_rows"].get(owner_id) or group["sources"]
    return rows[0] if rows else {}


def add_issue(
    issues: list[dict[str, Any]],
    categoria: str,
    db: str,
    refcat: str,
    group: dict[str, Any],
    detalle: str,
    owner_id: int | None = None,
    refcat_poligono: str = "",
) -> None:
    source = first_source(group, owner_id) if owner_id is not None else (group["sources"][0] if group["sources"] else {})
    issues.append(
        {
            "categoria": categoria,
            "db": db,
            "refcat": refcat,
            "refcatPoligono": refcat_poligono,
            "n_usuario": owner_id if owner_id is not None else "",
            "propietario": source.get("propietario", ""),
            "nif": source.get("nif", ""),
            "archivo": source.get("archivo", ""),
            "hoja": source.get("hoja", ""),
            "fila": source.get("fila", ""),
            "detalle": detalle,
        }
    )


def generate_assignments(
    grouped: dict[tuple[str, str], Any],
    db_data: dict[str, Any],
    only_empty_relations: bool = False,
    include_coowners: bool = False,
) -> tuple[dict[str, Any], list[dict[str, Any]], list[dict[str, Any]]]:
    parcela_inserts: dict[str, list[tuple[str, int, int]]] = collections.defaultdict(list)
    poligono_inserts: dict[str, list[tuple[str, int, int]]] = collections.defaultdict(list)
    generated_rows: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []

    for (db, refcat), group in sorted(grouped.items()):
        owners = sorted(group["owners"])
        if len(owners) > 1:
            if not include_coowners:
                add_issue(
                    issues,
                    "excel_varios_propietarios_para_misma_parcela",
                    db,
                    refcat,
                    group,
                    "El Excel aporta mas de un n_usuario para la misma parcela; no se puede elegir propietario unico: "
                    + ",".join(map(str, owners)),
                )
                continue

            missing_clients = [owner for owner in owners if owner not in db_data["aw_client_ids"]]
            if missing_clients:
                add_issue(
                    issues,
                    "copropietarios_con_clientes_no_existentes_en_aw_clientes",
                    db,
                    refcat,
                    group,
                    "No se generan copropietarios porque estos n_usuario no existen en aw_clientes: "
                    + ",".join(map(str, missing_clients)),
                )
                continue

        owner_id = owners[0]
        if len(owners) == 1 and owner_id not in db_data["aw_client_ids"]:
            add_issue(
                issues,
                "cliente_no_existe_en_aw_clientes",
                db,
                refcat,
                group,
                "El n_usuario del Excel no existe como idCliente en hidrasmart_is.aw_clientes",
                owner_id,
            )
            continue

        base = db_data["bases"][db]
        if refcat not in base["ge_parcelas"]["by_refcat"]:
            add_issue(
                issues,
                "parcela_no_existe_en_ge_parcelas",
                db,
                refcat,
                group,
                "La parcela esperada no existe en ge_parcelas; el INSERT violaria la FK",
                owner_id,
            )
            continue

        parcela_actual = base["parcela_cliente"].get(refcat, set())
        porcentaje_propiedad = 100 if len(owners) == 1 else None

        if len(owners) > 1 and parcela_actual - set(owners):
            add_issue(
                issues,
                "parcela_con_propietarios_bbdd_fuera_del_excel",
                db,
                refcat,
                group,
                "No se generan copropietarios para parcela_cliente porque BBDD tiene idCliente fuera del Excel: "
                + ",".join(map(str, sorted(parcela_actual - set(owners)))),
            )
        else:
            for current_owner_id in owners:
                if current_owner_id in parcela_actual:
                    continue
                if only_empty_relations and parcela_actual:
                    add_issue(
                        issues,
                        "parcela_con_otros_propietarios_en_bbdd",
                        db,
                        refcat,
                        group,
                        "Ya existen otros idCliente en parcela_cliente: " + ",".join(map(str, sorted(parcela_actual))),
                        current_owner_id,
                    )
                    continue
                parcela_inserts[db].append((refcat, current_owner_id, porcentaje_propiedad))
                generated_rows.append(
                    {
                        "db": db,
                        "tabla": "parcela_cliente",
                        "refcat": refcat,
                        "refcatPoligono": "",
                        "idCliente": current_owner_id,
                        "porcentajePropiedad": porcentaje_propiedad if porcentaje_propiedad is not None else "NULL",
                        "propietarios_actuales": ",".join(map(str, sorted(parcela_actual))),
                    }
                )

        poligonos = base["ge_poligonos_by_parent"].get(refcat, [])
        if not poligonos:
            add_issue(
                issues,
                "parcela_sin_poligonos_en_ge_poligonoscultivo",
                db,
                refcat,
                group,
                "No hay ge_poligonoscultivo cuyo refcatPoligono pertenezca a esta parcela",
                owner_id,
            )
            continue

        for refcat_poligono in poligonos:
            poligono_actual = base["poligono_cliente"].get(refcat_poligono, set())
            if len(owners) > 1 and poligono_actual - set(owners):
                add_issue(
                    issues,
                    "poligono_con_propietarios_bbdd_fuera_del_excel",
                    db,
                    refcat,
                    group,
                    "No se generan copropietarios para poligono_cliente porque BBDD tiene idCliente fuera del Excel: "
                    + ",".join(map(str, sorted(poligono_actual - set(owners)))),
                    refcat_poligono=refcat_poligono,
                )
                continue

            for current_owner_id in owners:
                if current_owner_id in poligono_actual:
                    continue
                if only_empty_relations and poligono_actual:
                    add_issue(
                        issues,
                        "poligono_con_otros_propietarios_en_bbdd",
                        db,
                        refcat,
                        group,
                        "Ya existen otros idCliente en poligono_cliente: " + ",".join(map(str, sorted(poligono_actual))),
                        current_owner_id,
                        refcat_poligono,
                    )
                    continue
                poligono_inserts[db].append((refcat_poligono, current_owner_id, porcentaje_propiedad))
                generated_rows.append(
                    {
                        "db": db,
                        "tabla": "poligono_cliente",
                        "refcat": refcat,
                        "refcatPoligono": refcat_poligono,
                        "idCliente": current_owner_id,
                        "porcentajePropiedad": porcentaje_propiedad if porcentaje_propiedad is not None else "NULL",
                        "propietarios_actuales": ",".join(map(str, sorted(poligono_actual))),
                    }
                )

    sql_groups = {"parcela_cliente": dict(parcela_inserts), "poligono_cliente": dict(poligono_inserts)}
    return sql_groups, generated_rows, issues


def write_csv(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def write_outputs(
    output_dir: Path,
    excel_paths: list[Path],
    sql_groups: dict[str, Any],
    generated_rows: list[dict[str, Any]],
    issues: list[dict[str, Any]],
    excel_issues: list[dict[str, Any]],
    only_empty_relations: bool,
    include_coowners: bool,
) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)

    sql_path = output_dir / (
        "asignaciones_propietarios_faltantes_seguras.txt"
        if include_coowners
        else "asignaciones_propietarios_faltantes.sql"
    )
    generated_path = output_dir / "relaciones_generadas.csv"
    issues_path = output_dir / "incidencias_no_automaticas.csv"
    summary_path = output_dir / "resumen.json"

    lines = [
        "-- Asignaciones faltantes de propietarios desde Excel",
        f"-- Generado: {dt.datetime.now().isoformat(timespec='seconds')}",
        "-- Fuentes:",
        *[f"--   {path}" for path in excel_paths],
        "-- Solo genera INSERT IGNORE de relaciones (refcat/idCliente) ausentes; no hace UPDATE ni DELETE.",
        "-- En copropietarios usa porcentajePropiedad=NULL porque el Excel no especifica porcentaje.",
        f"-- only_empty_relations={only_empty_relations}",
        f"-- include_coowners={include_coowners}",
        "",
        "START TRANSACTION;",
        "",
    ]

    for db in audit.BASE_DBS:
        parcela_rows = sql_groups["parcela_cliente"].get(db, [])
        if parcela_rows:
            lines.append(f"-- {db}.parcela_cliente")
            lines.append(
                build_insert_sql(
                    audit.qname(db, "parcela_cliente"),
                    ["refCat", "idCliente", "porcentajePropiedad"],
                    parcela_rows,
                )
            )
            lines.append("")

        poligono_rows = sql_groups["poligono_cliente"].get(db, [])
        if poligono_rows:
            lines.append(f"-- {db}.poligono_cliente")
            lines.append(
                build_insert_sql(
                    audit.qname(db, "poligono_cliente"),
                    ["refcatPoligono", "idCliente", "porcentajePropiedad"],
                    poligono_rows,
                )
            )
            lines.append("")

    lines.extend(["-- Revisa las incidencias antes de confirmar.", "-- COMMIT;", "ROLLBACK;", ""])
    sql_path.write_text("\n".join(lines), encoding="utf-8")

    write_csv(
        generated_path,
        generated_rows,
        ["db", "tabla", "refcat", "refcatPoligono", "idCliente", "porcentajePropiedad", "propietarios_actuales"],
    )
    all_issues = excel_issues + issues
    write_csv(
        issues_path,
        all_issues,
        [
            "categoria",
            "db",
            "refcat",
            "refcatPoligono",
            "n_usuario",
            "propietario",
            "nif",
            "archivo",
            "hoja",
            "fila",
            "poligono",
            "parcela",
            "detalle",
        ],
    )

    by_db = {}
    for db in audit.BASE_DBS:
        by_db[db] = {
            "parcela_cliente_inserts": len(sql_groups["parcela_cliente"].get(db, [])),
            "poligono_cliente_inserts": len(sql_groups["poligono_cliente"].get(db, [])),
        }
    issue_counts = collections.Counter(row.get("categoria", "") for row in all_issues)
    summary = {
        "sql_path": str(sql_path),
        "generated_csv": str(generated_path),
        "issues_csv": str(issues_path),
        "summary_path": str(summary_path),
        "excel_files": [str(path) for path in excel_paths],
        "only_empty_relations": only_empty_relations,
        "include_coowners": include_coowners,
        "total_inserts": len(generated_rows),
        "parcela_cliente_inserts": sum(row["parcela_cliente_inserts"] for row in by_db.values()),
        "poligono_cliente_inserts": sum(row["poligono_cliente_inserts"] for row in by_db.values()),
        "issue_counts": dict(sorted(issue_counts.items())),
        "by_database": by_db,
    }
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def run(excel_paths: list[Path], output_dir: Path, only_empty_relations: bool, include_coowners: bool) -> dict[str, Any]:
    env = audit.load_env(ROOT / ".env")
    conn: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        conn, temp_pem = audit.connect_mysql(env)
        with conn.cursor() as cur:
            db_data = load_database(cur)
            grouped, excel_issues = load_expected_from_excels(excel_paths, db_data)
            sql_groups, generated_rows, issues = generate_assignments(
                grouped,
                db_data,
                only_empty_relations,
                include_coowners,
            )
            return write_outputs(
                output_dir,
                excel_paths,
                sql_groups,
                generated_rows,
                issues,
                excel_issues,
                only_empty_relations,
                include_coowners,
            )
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera SQL con asignaciones faltantes de propietarios desde usuariosParcelasUsos."
    )
    parser.add_argument(
        "--excel",
        action="append",
        type=Path,
        help="Ruta a Excel de entrada. Puede repetirse. Por defecto usa los dos ficheros solicitados.",
    )
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    parser.add_argument(
        "--only-empty-relations",
        action="store_true",
        help="Genera INSERT solo si la parcela/poligono no tiene ningun propietario en BBDD.",
    )
    parser.add_argument(
        "--include-coowners",
        action="store_true",
        help="Incluye copropietarios seguros del Excel usando porcentajePropiedad=NULL.",
    )
    args = parser.parse_args()

    excel_paths = args.excel or DEFAULT_EXCEL_FILES
    missing = [path for path in excel_paths if not path.exists()]
    if missing:
        raise FileNotFoundError("No existen estos Excel: " + ", ".join(map(str, missing)))

    summary = run(excel_paths, args.output_dir, args.only_empty_relations, args.include_coowners)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
