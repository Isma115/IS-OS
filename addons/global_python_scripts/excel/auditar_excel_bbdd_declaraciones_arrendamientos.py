#!/usr/bin/env python3
"""Audita Excel de declaraciones contra BBDD sin modificar datos.

Compara lo que el importador actual generaria desde el Excel con las
declaraciones y arrendamientos que ya existen en MySQL.
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

import pymysql

PROJECT_ROOT = Path(__file__).resolve().parents[3]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
from addons.global_python_scripts.declaraciones import importar_declaraciones as decl  # noqa: E402


AREA_TOLERANCE = 0.0001


@dataclass
class ExpectedLeaseAudit:
    id_arrendamiento: str
    refcat_poligono: str
    id_propietario: int
    id_arrendatario: int
    fecha_inicio: Any
    fecha_fin: Any
    area: float = 0.0
    id_nodo: str | None = None
    source_rows: list[int] = field(default_factory=list)
    source_declarations: list[int] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    _propietarios: set[int] = field(default_factory=set, repr=False)
    _arrendatarios: set[int] = field(default_factory=set, repr=False)
    _nodos: set[str] = field(default_factory=set, repr=False)


def default_output_dir() -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return decl.script_dir() / f"auditoria_excel_bbdd_declaraciones_arrendamientos_{stamp}"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Audita declaraciones y arrendamientos ya cargados contra el Excel."
    )
    parser.add_argument("--excel", default=str(decl.default_excel_path()))
    parser.add_argument("--env", default=None)
    parser.add_argument("--ignore-file", default=str(decl.default_ignore_path()))
    parser.add_argument("--databases", default="all")
    parser.add_argument("--campana", type=int, default=None)
    parser.add_argument("--output-dir", default=str(default_output_dir()))
    parser.add_argument("--estado-presentado", default=decl.DEFAULT_ESTADO_PRESENTADO)
    parser.add_argument("--estado-no-presentado", default=decl.DEFAULT_ESTADO_NO_PRESENTADO)
    parser.add_argument("--columna-usuario", default=decl.DEFAULT_CLIENT_COLUMN)
    parser.add_argument("--solo-1-poli", action="store_true")
    return parser.parse_args()


def write_csv(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def normalize_decimal(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, Decimal):
        return float(value)
    return float(value)


def area_matches(left: Any, right: Any) -> bool:
    return abs(normalize_decimal(left) - normalize_decimal(right)) <= AREA_TOLERANCE


def short_rows(rows: Iterable[int]) -> str:
    return decl._short_row_list(rows, limit=40)


def chunks(items: list[Any], size: int) -> Iterable[list[Any]]:
    for start in range(0, len(items), size):
        yield items[start : start + size]


def declaration_key(
    id_campana: int,
    refcat_poligono: str,
    id_cliente: int,
    id_nodo: str | None,
) -> tuple[int, str, int, str]:
    return (
        int(id_campana),
        decl.normalize_refcat(refcat_poligono),
        int(id_cliente),
        decl.normalize_counter_key(id_nodo),
    )


def expected_declaration_key(item: decl.DeclarationImport) -> tuple[int, str, int, str]:
    return declaration_key(item.id_campana, item.refcat_poligono, item.id_cliente, item.id_nodo)


def fetch_actual_declarations(
    env: dict[str, Any],
    database: str,
    keys: set[tuple[int, str, int, str]],
) -> dict[tuple[int, str, int, str], list[dict[str, Any]]]:
    result: dict[tuple[int, str, int, str], list[dict[str, Any]]] = defaultdict(list)
    if not keys:
        return result

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, database)
        with connection.cursor() as cursor:
            for chunk in chunks(sorted(keys), 250):
                conditions = " OR ".join(
                    ["(idCampana=%s AND refcatPoligono=%s AND idCliente=%s AND COALESCE(LOWER(TRIM(idNodo)), '')=%s)"]
                    * len(chunk)
                )
                params: list[Any] = []
                for id_campana, refcat, id_cliente, id_nodo_key in chunk:
                    params.extend([id_campana, refcat, id_cliente, id_nodo_key])
                cursor.execute(
                    f"""
                    SELECT idDeclaracion, refcatPoligono, idCampana, idCliente, estado,
                           areaDeclarada, fechaDeclaracion, idNodo, observaciones, numRegistro
                    FROM {decl.DECLARACIONES_TABLE}
                    WHERE {conditions}
                    """,
                    params,
                )
                for row in cursor.fetchall():
                    key = declaration_key(
                        row["idCampana"],
                        row["refcatPoligono"],
                        row["idCliente"],
                        row.get("idNodo"),
                    )
                    result[key].append(dict(row))
        return result
    finally:
        decl.close_connection(connection, temp_pem)


def fetch_actual_use_summaries(
    env: dict[str, Any],
    database: str,
    declaration_ids: set[int],
) -> dict[int, dict[tuple[int, int], float]]:
    result: dict[int, dict[tuple[int, int], float]] = defaultdict(dict)
    if not declaration_ids:
        return result

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, database)
        with connection.cursor() as cursor:
            for chunk in chunks(sorted(declaration_ids), 800):
                placeholders = ", ".join(["%s"] * len(chunk))
                cursor.execute(
                    f"""
                    SELECT idDeclaracion, idCultivo, idRiego, SUM(area) AS area
                    FROM {decl.USOS_TABLE}
                    WHERE idDeclaracion IN ({placeholders})
                    GROUP BY idDeclaracion, idCultivo, idRiego
                    """,
                    chunk,
                )
                for row in cursor.fetchall():
                    result[int(row["idDeclaracion"])][
                        (int(row["idCultivo"]), int(row["idRiego"]))
                    ] = normalize_decimal(row["area"])
        return result
    finally:
        decl.close_connection(connection, temp_pem)


def summarize_expected_uses(declaration: decl.DeclarationImport) -> dict[tuple[int, int], float]:
    grouped: dict[tuple[int, int], float] = defaultdict(float)
    for use in declaration.usos:
        grouped[(int(use.id_cultivo), int(use.id_riego))] = round(
            grouped[(int(use.id_cultivo), int(use.id_riego))] + float(use.area),
            4,
        )
    return dict(grouped)


def format_use_map(values: dict[tuple[int, int], float]) -> str:
    return " | ".join(
        f"cultivo={id_cultivo},riego={id_riego},area={area:.4f}"
        for (id_cultivo, id_riego), area in sorted(values.items())
    )


def compare_use_maps(
    expected: dict[tuple[int, int], float],
    actual: dict[tuple[int, int], float],
) -> tuple[bool, str]:
    mismatches: list[str] = []
    for key in sorted(set(expected) | set(actual)):
        exp = expected.get(key, 0.0)
        act = actual.get(key, 0.0)
        if not area_matches(exp, act):
            mismatches.append(
                f"cultivo={key[0]},riego={key[1]} esperado={exp:.4f} actual={act:.4f}"
            )
    return not mismatches, " | ".join(mismatches)


def audit_declarations(
    env: dict[str, Any],
    plans: list[decl.DatabasePlan],
) -> tuple[list[dict[str, Any]], dict[str, dict[tuple[int, str, int, str], dict[str, Any]]]]:
    rows: list[dict[str, Any]] = []
    actual_by_database_key: dict[str, dict[tuple[int, str, int, str], dict[str, Any]]] = defaultdict(dict)

    for plan in plans:
        expected_by_key = {expected_declaration_key(item): item for item in plan.declarations}
        actual_lists = fetch_actual_declarations(env, plan.database, set(expected_by_key))
        actual_ids = {
            int(item["idDeclaracion"])
            for actual_rows in actual_lists.values()
            for item in actual_rows
        }
        actual_uses = fetch_actual_use_summaries(env, plan.database, actual_ids)

        for key, expected in sorted(expected_by_key.items()):
            actual_matches = actual_lists.get(key, [])
            expected_uses = summarize_expected_uses(expected)
            base_row: dict[str, Any] = {
                "database": plan.database,
                "expected_idDeclaracion": expected.id_declaracion,
                "refcatPoligono": expected.refcat_poligono,
                "idCampana": expected.id_campana,
                "idCliente": expected.id_cliente,
                "idNodo_key": key[3],
                "source_rows": short_rows(expected.source_rows),
                "expected_estado": expected.estado,
                "expected_areaDeclarada": f"{expected.area_declarada:.4f}",
                "expected_numRegistro": expected.num_registro or "",
                "expected_usos": format_use_map(expected_uses),
            }

            if not actual_matches:
                rows.append(
                    {
                        **base_row,
                        "status": "FALTA_EN_BBDD",
                        "issue": "No existe declaracion con idCampana/refcat/idCliente/idNodo esperados.",
                    }
                )
                continue

            if len(actual_matches) > 1:
                rows.append(
                    {
                        **base_row,
                        "status": "DUPLICADA_EN_BBDD",
                        "actual_idDeclaracion": ",".join(str(item["idDeclaracion"]) for item in actual_matches),
                        "issue": "Hay mas de una declaracion para la misma clave logica.",
                    }
                )
                continue

            actual = actual_matches[0]
            actual_by_database_key[plan.database][key] = actual
            actual_use_map = actual_uses.get(int(actual["idDeclaracion"]), {})
            uses_ok, uses_issue = compare_use_maps(expected_uses, actual_use_map)
            issues: list[str] = []
            if str(actual.get("estado") or "") != str(expected.estado):
                issues.append(f"estado esperado={expected.estado} actual={actual.get('estado')}")
            if not area_matches(expected.area_declarada, actual.get("areaDeclarada")):
                issues.append(
                    f"areaDeclarada esperada={expected.area_declarada:.4f} "
                    f"actual={normalize_decimal(actual.get('areaDeclarada')):.4f}"
                )
            if not uses_ok:
                issues.append("usos: " + uses_issue)

            rows.append(
                {
                    **base_row,
                    "status": "OK" if not issues else "DESCUADRE",
                    "actual_idDeclaracion": actual["idDeclaracion"],
                    "actual_estado": actual.get("estado") or "",
                    "actual_areaDeclarada": f"{normalize_decimal(actual.get('areaDeclarada')):.4f}",
                    "actual_numRegistro": actual.get("numRegistro") or "",
                    "actual_usos": format_use_map(actual_use_map),
                    "issue": " || ".join(issues),
                }
            )

    return rows, actual_by_database_key


def build_expected_leases_from_actual_declarations(
    plans: list[decl.DatabasePlan],
    actual_by_database_key: dict[str, dict[tuple[int, str, int, str], dict[str, Any]]],
    fecha_inicio: Any,
    fecha_fin: Any,
) -> tuple[dict[tuple[str, str], ExpectedLeaseAudit], list[str]]:
    leases: dict[tuple[str, str], ExpectedLeaseAudit] = {}
    warnings: list[str] = []

    for plan in plans:
        for declaration in plan.declarations:
            key = expected_declaration_key(declaration)
            actual = actual_by_database_key.get(plan.database, {}).get(key)
            if not actual:
                continue
            id_arrendamiento = decl.normalize_text(actual.get("numRegistro"))
            if not id_arrendamiento:
                lease_rows = [
                    use.source.row_number
                    for use in declaration.usos
                    if use.source.id_propietario is not None and use.source.id_propietario != use.id_cliente
                ]
                if lease_rows:
                    warnings.append(
                        f"{plan.database} idDeclaracion {actual.get('idDeclaracion')}: "
                        "sin numRegistro; no se puede asociar arrendamiento."
                    )
                continue

            lease_uses = [
                use
                for use in declaration.usos
                if use.source.id_propietario is not None and use.source.id_propietario != use.id_cliente
            ]
            if not lease_uses:
                continue

            first = lease_uses[0]
            lease_key = (id_arrendamiento, declaration.refcat_poligono)
            lease = leases.get(lease_key)
            if lease is None:
                lease = ExpectedLeaseAudit(
                    id_arrendamiento=id_arrendamiento,
                    refcat_poligono=declaration.refcat_poligono,
                    id_propietario=int(first.source.id_propietario),
                    id_arrendatario=int(first.id_cliente),
                    fecha_inicio=fecha_inicio,
                    fecha_fin=fecha_fin,
                    id_nodo=actual.get("idNodo") or declaration.id_nodo or first.source.id_nodo,
                )
                leases[lease_key] = lease

            for use in lease_uses:
                lease.area = round(lease.area + float(use.area), 4)
                lease.source_rows.append(use.source.row_number)
                lease._propietarios.add(int(use.source.id_propietario))
                lease._arrendatarios.add(int(use.id_cliente))
                lease._nodos.add(decl.normalize_counter_key(use.source.id_nodo))
            lease.source_declarations.append(int(actual["idDeclaracion"]))

    for lease in leases.values():
        if len(lease._propietarios) > 1:
            lease.warnings.append("varios propietarios esperados: " + ",".join(map(str, sorted(lease._propietarios))))
        if len(lease._arrendatarios) > 1:
            lease.warnings.append("varios arrendatarios esperados: " + ",".join(map(str, sorted(lease._arrendatarios))))
        if len(lease._nodos) > 1:
            lease.warnings.append("varios nodos esperados")

    return leases, warnings


def fetch_actual_leases(
    env: dict[str, Any],
    keys: set[tuple[str, str]],
) -> dict[tuple[str, str], dict[str, Any]]:
    result: dict[tuple[str, str], dict[str, Any]] = {}
    if not keys:
        return result

    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        with connection.cursor() as cursor:
            for chunk in chunks(sorted(keys), 500):
                conditions = " OR ".join(["(idArrendamiento=%s AND refcatPoligono=%s)"] * len(chunk))
                params: list[Any] = []
                for id_arrendamiento, refcat in chunk:
                    params.extend([id_arrendamiento, refcat])
                cursor.execute(
                    f"""
                    SELECT idArrendamiento, refcatPoligono, idPropietario, idArrendatario,
                           fechaInicio, fechaFin, area, idNodo, createdAt
                    FROM {decl.q_ident(decl.ARRENDAMIENTOS_TABLE)}
                    WHERE {conditions}
                    """,
                    params,
                )
                for row in cursor.fetchall():
                    result[
                        (
                            decl.normalize_text(row.get("idArrendamiento")),
                            decl.normalize_refcat(row.get("refcatPoligono")),
                        )
                    ] = dict(row)
        return result
    finally:
        decl.close_connection(connection, temp_pem)


def audit_leases(
    env: dict[str, Any],
    expected_leases: dict[tuple[str, str], ExpectedLeaseAudit],
) -> list[dict[str, Any]]:
    actual_leases = fetch_actual_leases(env, set(expected_leases))
    rows: list[dict[str, Any]] = []
    for key, expected in sorted(expected_leases.items()):
        actual = actual_leases.get(key)
        base_row: dict[str, Any] = {
            "idArrendamiento": expected.id_arrendamiento,
            "refcatPoligono": expected.refcat_poligono,
            "expected_idPropietario": expected.id_propietario,
            "expected_idArrendatario": expected.id_arrendatario,
            "expected_fechaInicio": expected.fecha_inicio,
            "expected_fechaFin": expected.fecha_fin,
            "expected_area": f"{expected.area:.4f}",
            "expected_idNodo": expected.id_nodo or "",
            "source_declarations": short_rows(expected.source_declarations),
            "source_rows": short_rows(expected.source_rows),
            "warnings": " || ".join(expected.warnings),
        }
        if not actual:
            rows.append({**base_row, "status": "FALTA_EN_BBDD", "issue": "No existe aw_arrendamientos para DEC/refcat."})
            continue

        issues: list[str] = []
        if int(actual["idPropietario"]) != expected.id_propietario:
            issues.append(f"idPropietario esperado={expected.id_propietario} actual={actual['idPropietario']}")
        if int(actual["idArrendatario"]) != expected.id_arrendatario:
            issues.append(f"idArrendatario esperado={expected.id_arrendatario} actual={actual['idArrendatario']}")
        if str(actual.get("fechaInicio")) != str(expected.fecha_inicio):
            issues.append(f"fechaInicio esperada={expected.fecha_inicio} actual={actual.get('fechaInicio')}")
        if str(actual.get("fechaFin")) != str(expected.fecha_fin):
            issues.append(f"fechaFin esperada={expected.fecha_fin} actual={actual.get('fechaFin')}")
        if not area_matches(expected.area, actual.get("area")):
            issues.append(f"area esperada={expected.area:.4f} actual={normalize_decimal(actual.get('area')):.4f}")
        if decl.normalize_counter_key(actual.get("idNodo")) != decl.normalize_counter_key(expected.id_nodo):
            issues.append(f"idNodo esperado={expected.id_nodo or ''} actual={actual.get('idNodo') or ''}")

        rows.append(
            {
                **base_row,
                "status": "OK" if not issues else "DESCUADRE",
                "actual_idPropietario": actual.get("idPropietario"),
                "actual_idArrendatario": actual.get("idArrendatario"),
                "actual_fechaInicio": actual.get("fechaInicio"),
                "actual_fechaFin": actual.get("fechaFin"),
                "actual_area": f"{normalize_decimal(actual.get('area')):.4f}",
                "actual_idNodo": actual.get("idNodo") or "",
                "issue": " || ".join(issues),
            }
        )
    return rows


def fetch_lease_orphans(env: dict[str, Any], databases: list[str]) -> list[dict[str, Any]]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT idArrendamiento, refcatPoligono, idPropietario, idArrendatario, area, idNodo
                FROM {decl.q_ident(decl.ARRENDAMIENTOS_TABLE)}
                WHERE idArrendamiento LIKE 'DEC-%%'
                """
            )
            leases = [dict(row) for row in cursor.fetchall()]
    finally:
        decl.close_connection(connection, temp_pem)

    found: set[tuple[str, str]] = set()
    for database in databases:
        connection = None
        temp_pem = None
        try:
            connection, temp_pem = decl.connect_mysql(env, database)
            with connection.cursor() as cursor:
                for chunk in chunks(leases, 500):
                    conditions = " OR ".join(["(numRegistro=%s AND refcatPoligono=%s)"] * len(chunk))
                    params: list[Any] = []
                    for item in chunk:
                        params.extend([item["idArrendamiento"], item["refcatPoligono"]])
                    cursor.execute(
                        f"""
                        SELECT numRegistro, refcatPoligono
                        FROM {decl.DECLARACIONES_TABLE}
                        WHERE {conditions}
                        """,
                        params,
                    )
                    for row in cursor.fetchall():
                        found.add((decl.normalize_text(row.get("numRegistro")), decl.normalize_refcat(row.get("refcatPoligono"))))
        finally:
            decl.close_connection(connection, temp_pem)

    return [
        item
        for item in leases
        if (decl.normalize_text(item.get("idArrendamiento")), decl.normalize_refcat(item.get("refcatPoligono"))) not in found
    ]


def count_status(rows: list[dict[str, Any]]) -> dict[str, int]:
    return dict(Counter(str(row.get("status") or "") for row in rows))


def write_summary(
    output_dir: Path,
    args: argparse.Namespace,
    plans: list[decl.DatabasePlan],
    not_found_rows: list[decl.ExcelUseRow],
    excel_warnings: list[str],
    declaration_rows: list[dict[str, Any]],
    lease_rows: list[dict[str, Any]],
    lease_build_warnings: list[str],
    lease_orphans: list[dict[str, Any]],
) -> None:
    summary = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "excel": str(Path(args.excel).expanduser().resolve()),
        "databases": decl.parse_databases(args.databases),
        "campana": plans[0].id_campana if plans else args.campana,
        "plan_stats": {
            plan.database: plan.stats
            for plan in plans
        },
        "excel_global_warnings": len(excel_warnings),
        "plan_warnings": {plan.database: len(plan.warnings) for plan in plans},
        "not_found_rows": len(not_found_rows),
        "declarations_status": count_status(declaration_rows),
        "leases_status": count_status(lease_rows),
        "lease_build_warnings": len(lease_build_warnings),
        "lease_orphans_without_declaration": len(lease_orphans),
    }
    (output_dir / "resumen.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        "AUDITORIA EXCEL VS BBDD",
        f"Generado: {summary['generated_at']}",
        f"Excel: {summary['excel']}",
        f"Bases: {', '.join(summary['databases'])}",
        f"Campana: {summary['campana']}",
        "",
        "Resumen del plan reconstruido desde Excel:",
    ]
    for plan in plans:
        lines.append(
            f"- {plan.database}: filas={plan.stats.get('excel_rows', 0)}, "
            f"declaraciones_esperadas={plan.stats.get('declarations', 0)}, "
            f"usos_esperados={plan.stats.get('uses', 0)}, "
            f"reemplazos_detectados={plan.stats.get('existing_replaced', 0)}, "
            f"pendientes_segun_plan={plan.stats.get('new_declarations', 0)}, "
            f"ignoradas={plan.stats.get('ignored_rows', 0)}, "
            f"avisos={len(plan.warnings)}"
        )
    lines.extend(
        [
            "",
            f"Avisos globales Excel: {len(excel_warnings)}",
            f"Filas sin parcela de cultivo localizada en ninguna base: {len(not_found_rows)}",
            f"Estados declaraciones: {summary['declarations_status']}",
            f"Estados arrendamientos esperados: {summary['leases_status']}",
            f"Avisos al construir arrendamientos: {len(lease_build_warnings)}",
            f"Arrendamientos DEC-* en BBDD sin declaracion asociada: {len(lease_orphans)}",
            "",
            "Archivos:",
            "- declaraciones_comparacion.csv",
            "- arrendamientos_comparacion.csv",
            "- arrendamientos_sin_declaracion.csv",
            "- avisos_plan.txt",
            "- resumen.json",
        ]
    )
    (output_dir / "resumen.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_warnings(
    output_dir: Path,
    excel_warnings: list[str],
    plans: list[decl.DatabasePlan],
    lease_build_warnings: list[str],
) -> None:
    lines: list[str] = ["AVISOS DEL PLAN", ""]
    if excel_warnings:
        lines.append(f"GLOBAL EXCEL ({len(excel_warnings)})")
        lines.extend(f"- {warning}" for warning in excel_warnings)
        lines.append("")
    for plan in plans:
        lines.append(f"{plan.database} ({len(plan.warnings)})")
        lines.extend(f"- {warning}" for warning in plan.warnings)
        lines.append("")
    if lease_build_warnings:
        lines.append(f"ARRENDAMIENTOS ({len(lease_build_warnings)})")
        lines.extend(f"- {warning}" for warning in lease_build_warnings)
        lines.append("")
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "avisos_plan.txt").write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    args = parse_args()
    excel_path = Path(args.excel).expanduser().resolve()
    env = decl.load_env(decl.resolve_env_file(args.env))
    databases = decl.parse_databases(args.databases)
    ignore_path = Path(args.ignore_file).expanduser().resolve()
    ignored_refcats = decl.load_ignored_refcats(ignore_path)
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    print("Reconstruyendo plan esperado desde Excel...", flush=True)
    plans, not_found_rows, excel_warnings = decl.build_all_plans(
        env,
        excel_path,
        databases,
        args.campana,
        args.estado_presentado,
        args.estado_no_presentado,
        ignored_refcats,
        args.columna_usuario,
        True,
        False,
        args.solo_1_poli,
        lambda message: print(f"  {message}", flush=True),
    )

    print("Comparando declaraciones existentes...", flush=True)
    declaration_rows, actual_by_database_key = audit_declarations(env, plans)
    declaration_fields = [
        "database",
        "status",
        "issue",
        "expected_idDeclaracion",
        "actual_idDeclaracion",
        "refcatPoligono",
        "idCampana",
        "idCliente",
        "idNodo_key",
        "expected_estado",
        "actual_estado",
        "expected_areaDeclarada",
        "actual_areaDeclarada",
        "expected_numRegistro",
        "actual_numRegistro",
        "expected_usos",
        "actual_usos",
        "source_rows",
    ]
    write_csv(output_dir / "declaraciones_comparacion.csv", declaration_rows, declaration_fields)

    print("Comparando arrendamientos existentes...", flush=True)
    fecha_inicio, fecha_fin = decl.fetch_campaign_dates(env, plans[0].id_campana)
    expected_leases, lease_build_warnings = build_expected_leases_from_actual_declarations(
        plans,
        actual_by_database_key,
        fecha_inicio,
        fecha_fin,
    )
    lease_rows = audit_leases(env, expected_leases)
    lease_fields = [
        "status",
        "issue",
        "idArrendamiento",
        "refcatPoligono",
        "expected_idPropietario",
        "actual_idPropietario",
        "expected_idArrendatario",
        "actual_idArrendatario",
        "expected_fechaInicio",
        "actual_fechaInicio",
        "expected_fechaFin",
        "actual_fechaFin",
        "expected_area",
        "actual_area",
        "expected_idNodo",
        "actual_idNodo",
        "source_declarations",
        "source_rows",
        "warnings",
    ]
    write_csv(output_dir / "arrendamientos_comparacion.csv", lease_rows, lease_fields)

    print("Buscando arrendamientos DEC-* sin declaracion asociada...", flush=True)
    lease_orphans = fetch_lease_orphans(env, databases)
    orphan_fields = ["idArrendamiento", "refcatPoligono", "idPropietario", "idArrendatario", "area", "idNodo"]
    write_csv(output_dir / "arrendamientos_sin_declaracion.csv", lease_orphans, orphan_fields)

    write_warnings(output_dir, excel_warnings, plans, lease_build_warnings)
    write_summary(
        output_dir,
        args,
        plans,
        not_found_rows,
        excel_warnings,
        declaration_rows,
        lease_rows,
        lease_build_warnings,
        lease_orphans,
    )
    print(f"Auditoria escrita en: {output_dir}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
