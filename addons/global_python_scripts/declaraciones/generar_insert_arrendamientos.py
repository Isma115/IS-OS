#!/usr/bin/env python3
"""Genera INSERTs o UPDATEs de aw_arrendamientos siguiendo importar_declaraciones.py."""

from __future__ import annotations

import argparse
import math
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable

import pandas as pd

import importar_declaraciones as decl


ARRENDAMIENTOS_TABLE = "aw_arrendamientos"
DEFAULT_OUTPUT_DIR_NAME = "sql_arrendamientos"
UPDATABLE_COLUMNS = {"area"}
LeaseKey = tuple[str, int, int, str]


@dataclass(frozen=True)
class LeaseExcelRow:
    row_number: int
    parent_refcat: str
    expected_database: str | None
    id_propietario: int
    propietario: str
    id_arrendatario: int
    arrendatario: str
    id_nodo: str
    area: float
    parcela_label: str


@dataclass(frozen=True)
class ValidatedLeaseRow:
    source: LeaseExcelRow
    database: str


@dataclass
class LeaseImport:
    refcat_poligono: str
    id_propietario: int
    propietario: str
    id_arrendatario: int
    arrendatario: str
    id_nodo: str
    area: float = 0.0
    source_rows: list[int] = field(default_factory=list)


def script_dir() -> Path:
    return Path(__file__).resolve().parents[3] / "Importar declaraciones"


def default_excel_path() -> Path:
    candidates = [
        script_dir() / "2usuariosParcelasUsos 1_con_refcat.xlsx",
        script_dir() / "usuariosParcelasUsos 1_con_refcat.xlsx",
        script_dir() / "usuariosParcelasUsos 1.xls",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


def default_output_dir() -> Path:
    return script_dir() / "reportes" / DEFAULT_OUTPUT_DIR_NAME


def parse_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = decl.normalize_text(value)
    try:
        return datetime.strptime(text, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"Fecha invalida {text!r}. Usa formato YYYY-MM-DD.") from exc


def fetch_campaign_dates(env: dict[str, Any], id_campana: int | None) -> tuple[int, date, date]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        with connection.cursor() as cursor:
            if id_campana is None:
                cursor.execute(
                    """
                    SELECT idCampana, fechaInicio, fechaFin
                    FROM aw_campanas
                    WHERE CURDATE() BETWEEN fechaInicio AND fechaFin
                    ORDER BY fechaInicio DESC, idCampana DESC
                    LIMIT 1
                    """
                )
            else:
                cursor.execute(
                    """
                    SELECT idCampana, fechaInicio, fechaFin
                    FROM aw_campanas
                    WHERE idCampana = %s
                    LIMIT 1
                    """,
                    (id_campana,),
                )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No se encontro campana. Indica --campana o --fecha-inicio/--fecha-fin.")
            return int(row["idCampana"]), parse_date(row["fechaInicio"]), parse_date(row["fechaFin"])
    finally:
        decl.close_connection(connection, temp_pem)


def fetch_next_arrendamiento_id(env: dict[str, Any]) -> int:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        with connection.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT COALESCE(MAX(CAST(idArrendamiento AS UNSIGNED)), 0) + 1 AS next_id
                FROM {decl.q_ident(ARRENDAMIENTOS_TABLE)}
                WHERE idArrendamiento REGEXP '^[0-9]+$'
                """
            )
            row = cursor.fetchone() or {}
            return int(row.get("next_id") or 1)
    finally:
        decl.close_connection(connection, temp_pem)


def fetch_existing_client_ids(env: dict[str, Any], ids: set[int]) -> set[int]:
    if not ids:
        return set()
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        existing: set[int] = set()
        with connection.cursor() as cursor:
            id_list = sorted(ids)
            for start in range(0, len(id_list), 800):
                chunk = id_list[start : start + 800]
                placeholders = ", ".join(["%s"] * len(chunk))
                cursor.execute(f"SELECT idCliente FROM aw_clientes WHERE idCliente IN ({placeholders})", chunk)
                existing.update(int(row["idCliente"]) for row in cursor.fetchall())
        return existing
    finally:
        decl.close_connection(connection, temp_pem)


def lease_key(lease: "LeaseImport") -> LeaseKey:
    return (
        lease.refcat_poligono,
        lease.id_propietario,
        lease.id_arrendatario,
        decl.normalize_counter_key(lease.id_nodo),
    )


def fetch_existing_lease_ids(env: dict[str, Any], warnings: list[str]) -> dict[LeaseKey, str]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = decl.connect_mysql(env, decl.CENTRAL_DB)
        ids_by_key: dict[LeaseKey, list[str]] = defaultdict(list)
        with connection.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT idArrendamiento, refcatPoligono, idPropietario, idArrendatario, idNodo
                FROM {decl.q_ident(ARRENDAMIENTOS_TABLE)}
                """
            )
            for row in cursor.fetchall():
                key = (
                    decl.normalize_refcat(row.get("refcatPoligono")),
                    int(row["idPropietario"]),
                    int(row["idArrendatario"]),
                    decl.normalize_counter_key(row.get("idNodo")),
                )
                ids_by_key[key].append(str(row["idArrendamiento"]))

        existing: dict[LeaseKey, str] = {}
        duplicate_count = 0
        for key, ids in ids_by_key.items():
            if len(ids) == 1:
                existing[key] = ids[0]
            else:
                duplicate_count += 1
        if duplicate_count:
            warnings.append(
                f"Arrendamientos existentes con clave duplicada no actualizables: {duplicate_count}. "
                "Clave: refcatPoligono + propietario + arrendatario + idNodo."
            )
        return existing
    finally:
        decl.close_connection(connection, temp_pem)


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, float):
        if math.isnan(value):
            return "NULL"
        return f"{value:.4f}"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, date):
        return "'" + value.isoformat() + "'"
    return "'" + str(value).replace("'", "''") + "'"


def sql_values_insert(table: str, columns: list[str], rows: list[list[Any]]) -> str:
    if not rows:
        return ""
    column_sql = ", ".join(decl.q_ident(column) for column in columns)
    values = ",\n".join("(" + ", ".join(sql_literal(value) for value in row) + ")" for row in rows)
    return f"INSERT INTO {table} ({column_sql})\nVALUES\n{values};"


def read_excel_rows(
    excel_path: Path,
    ignored_refcats: set[str],
) -> tuple[list[LeaseExcelRow], list[str], int]:
    frame = pd.read_excel(excel_path, sheet_name=0)
    columns = {
        "sector": decl.find_excel_column(frame, ["sector"]),
        "poligono": decl.find_excel_column(frame, ["poligono"]),
        "parcela": decl.find_excel_column(frame, ["parcela"]),
        "refcat": decl.find_excel_column(frame, ["refcat"]),
        "tipo_uso": decl.find_excel_column(frame, ["tipo Uso"]),
        "id_propietario": decl.find_excel_column(frame, ["nº usuario"]),
        "propietario": decl.find_excel_column(frame, ["propietario"]),
        "id_arrendatario": decl.find_excel_column(frame, ["nº usuario Arrendatario"]),
        "arrendatario": decl.find_excel_column(frame, ["arrendatario"]),
        "area": decl.find_excel_column(frame, ["superficie Uso(ha)"]),
        "contador": decl.find_excel_column(frame, ["nombre Contador"]),
        "hidrante": decl.find_excel_column(frame, ["nombre Hidrante"]),
        "parcela_label": decl.find_excel_column(frame, ["PARCELA"]),
    }
    missing = [
        key
        for key in ("sector", "poligono", "parcela", "refcat", "tipo_uso", "id_propietario", "id_arrendatario", "area")
        if columns[key] is None
    ]
    if missing:
        raise ValueError("Faltan columnas obligatorias en el Excel: " + ", ".join(missing))

    rows: list[LeaseExcelRow] = []
    warnings: list[str] = []
    skipped_same_client = 0
    skipped_non_agrarian = 0
    skipped_ignored = 0
    skipped_without_node = 0
    skipped_without_counter_label = 0

    for index, excel_row in frame.iterrows():
        row_number = int(index) + 2
        tipo_uso = decl.normalize_text(excel_row.get(columns["tipo_uso"]))
        if decl.normalize_key(tipo_uso) != "agricola":
            skipped_non_agrarian += 1
            continue

        id_propietario = decl.normalize_int(excel_row.get(columns["id_propietario"]))
        id_arrendatario = decl.normalize_int(excel_row.get(columns["id_arrendatario"]))
        if id_propietario is None or id_arrendatario is None:
            warnings.append(f"Fila {row_number}: falta propietario o arrendatario, ignorada.")
            continue
        if id_propietario == id_arrendatario:
            skipped_same_client += 1
            continue

        area = decl.normalize_float(excel_row.get(columns["area"]))
        if area is None or area <= 0:
            warnings.append(f"Fila {row_number}: superficie Uso(ha) invalida, ignorada.")
            continue

        hidrante = decl.clean_optional_text(excel_row.get(columns["hidrante"])) if columns["hidrante"] else None
        contador = decl.clean_optional_text(excel_row.get(columns["contador"])) if columns["contador"] else None
        id_nodo = hidrante or contador
        if not id_nodo:
            skipped_without_node += 1
            continue
        if decl.normalize_key(id_nodo) == "sincontador":
            skipped_without_counter_label += 1
            continue

        sector = decl.parse_excel_sector(excel_row.get(columns["sector"]))
        expected_database = decl.sector_database(sector) if sector is not None else None
        refcat = decl.normalize_refcat(excel_row.get(columns["refcat"]))
        parent_refcat = decl.parent_refcat_from_poligono(refcat)
        if not parent_refcat:
            poligono = decl.normalize_int(excel_row.get(columns["poligono"]))
            parcela = decl.normalize_int(excel_row.get(columns["parcela"]))
            parent_refcat = decl.build_excel_parent_refcat_values(poligono, parcela)
        if not parent_refcat:
            warnings.append(f"Fila {row_number}: no se pudo derivar parcela padre, ignorada.")
            continue

        if ignored_refcats and (parent_refcat in ignored_refcats or refcat in ignored_refcats):
            skipped_ignored += 1
            continue

        rows.append(
            LeaseExcelRow(
                row_number=row_number,
                parent_refcat=parent_refcat,
                expected_database=expected_database,
                id_propietario=id_propietario,
                propietario=decl.normalize_text(excel_row.get(columns["propietario"])) if columns["propietario"] else "",
                id_arrendatario=id_arrendatario,
                arrendatario=decl.normalize_text(excel_row.get(columns["arrendatario"])) if columns["arrendatario"] else "",
                id_nodo=id_nodo,
                area=round(float(area), 4),
                parcela_label=decl.normalize_text(excel_row.get(columns["parcela_label"])) if columns["parcela_label"] else "",
            )
        )

    warnings.insert(0, f"Filas no arrendadas ignoradas: {skipped_same_client}")
    warnings.insert(1, f"Filas ignoradas por tipo Uso no agricola: {skipped_non_agrarian}")
    if skipped_ignored:
        warnings.insert(2, f"Filas ignoradas por fichero de ignorados: {skipped_ignored}")
    if skipped_without_node:
        warnings.insert(3, f"Filas ignoradas por no tener nombre Hidrante ni nombre Contador: {skipped_without_node}")
    if skipped_without_counter_label:
        warnings.insert(4, f"Filas ignoradas por idNodo SIN CONTADOR: {skipped_without_counter_label}")
    return rows, warnings, len(frame)


def route_rows_by_database(
    env: dict[str, Any],
    rows: list[LeaseExcelRow],
    databases: list[str],
) -> tuple[dict[str, list[LeaseExcelRow]], list[str]]:
    rows_by_database: dict[str, list[LeaseExcelRow]] = defaultdict(list)
    warnings: list[str] = []
    selected = set(databases)
    candidate_databases: dict[int, list[str]] = defaultdict(list)

    for database in decl.DATABASE_SECTORS:
        poligono_refcats = decl.fetch_poligono_refcats(env, database)
        parent_refcats = {decl.parent_refcat_from_poligono(refcat) for refcat in poligono_refcats}
        for index, row in enumerate(rows):
            if row.parent_refcat in parent_refcats:
                candidate_databases[index].append(database)

    skipped_other = 0
    for index, row in enumerate(rows):
        matches = candidate_databases.get(index, [])
        selected_matches = [database for database in matches if database in selected]
        if not selected_matches:
            if matches:
                skipped_other += 1
            else:
                warnings.append(
                    f"Fila {row.row_number}: parcela padre {row.parent_refcat} no encontrada en ge_poligonoscultivo."
                )
            continue
        if row.expected_database in selected_matches:
            database = row.expected_database
        elif len(selected_matches) == 1:
            database = selected_matches[0]
        else:
            warnings.append(
                f"Fila {row.row_number}: parcela padre {row.parent_refcat} encontrada en varias bases: "
                f"{', '.join(selected_matches)}."
            )
            continue
        rows_by_database[database].append(row)
    if skipped_other:
        warnings.append(f"Filas saltadas por estar en otra base no seleccionada: {skipped_other}.")
    return dict(rows_by_database), warnings


def rounded_distribution(total: float, weights: list[float]) -> list[float]:
    if not weights:
        return []
    weight_total = sum(weights)
    if weight_total <= 0:
        weights = [1.0] * len(weights)
        weight_total = float(len(weights))
    values: list[float] = []
    accumulated = 0.0
    for weight in weights[:-1]:
        value = round(total * weight / weight_total, 4)
        values.append(value)
        accumulated = round(accumulated + value, 4)
    values.append(round(total - accumulated, 4))
    return values


def build_leases_for_database(
    env: dict[str, Any],
    database: str,
    source_rows: list[LeaseExcelRow],
    warnings: list[str],
) -> list[LeaseImport]:
    client_ids = {row.id_propietario for row in source_rows} | {row.id_arrendatario for row in source_rows}
    existing_clients = fetch_existing_client_ids(env, client_ids)
    valid_rows: list[ValidatedLeaseRow] = []
    missing_clients: set[int] = set()
    for row in source_rows:
        if row.id_propietario not in existing_clients:
            missing_clients.add(row.id_propietario)
            continue
        if row.id_arrendatario not in existing_clients:
            missing_clients.add(row.id_arrendatario)
            continue
        valid_rows.append(ValidatedLeaseRow(source=row, database=database))
    if missing_clients:
        warnings.append("Clientes no encontrados en aw_clientes: " + ", ".join(str(item) for item in sorted(missing_clients)))

    parent_refcats = {row.source.parent_refcat for row in valid_rows}
    poligonos_by_parent = decl.fetch_poligonos_by_parent(env, database, parent_refcats)
    grouped: dict[tuple[str, int, int, str], list[ValidatedLeaseRow]] = defaultdict(list)
    for row in valid_rows:
        source = row.source
        grouped[(source.parent_refcat, source.id_propietario, source.id_arrendatario, decl.normalize_counter_key(source.id_nodo))].append(row)

    leases_by_key: dict[tuple[str, int, int, str], LeaseImport] = {}
    for (parent_refcat, id_propietario, id_arrendatario, _id_nodo_key), rows in sorted(grouped.items()):
        poligonos = poligonos_by_parent.get(parent_refcat, [])
        if not poligonos:
            row_numbers = decl._short_row_list(row.source.row_number for row in rows)
            warnings.append(f"Filas {row_numbers}: parcela padre {parent_refcat} sin poligonos de cultivo.")
            continue

        total_excel_area = round(sum(row.source.area for row in rows), 4)
        dimensions = [max(poligono.dimension, 0.0) for poligono in poligonos]
        total_poligono_area = round(sum(dimensions), 4)
        if total_excel_area <= 0:
            continue
        if total_poligono_area <= 0:
            dimensions = [1.0] * len(poligonos)
            total_poligono_area = float(len(poligonos))
            warnings.append(f"{parent_refcat}: poligonos sin dimension; reparto equivalente.")

        target_total = total_poligono_area if decl.areas_match_practically(total_excel_area, total_poligono_area) else total_excel_area
        child_totals = rounded_distribution(target_total, dimensions)
        if len(poligonos) > 1:
            mode = "dimension oficial" if target_total == total_poligono_area else "area Excel"
            warnings.append(
                f"{parent_refcat} propietario {id_propietario} arrendatario {id_arrendatario}: "
                f"repartido en {len(poligonos)} poligonos ({mode}); Excel={total_excel_area:.4f}, "
                f"poligonos={total_poligono_area:.4f}."
            )

        for poligono, area in zip(poligonos, child_totals, strict=False):
            if area <= 0:
                continue
            source = rows[0].source
            key = (poligono.refcat_poligono, source.id_propietario, source.id_arrendatario, source.id_nodo)
            lease = leases_by_key.get(key)
            if lease is None:
                lease = LeaseImport(
                    refcat_poligono=poligono.refcat_poligono,
                    id_propietario=source.id_propietario,
                    propietario=source.propietario,
                    id_arrendatario=source.id_arrendatario,
                    arrendatario=source.arrendatario,
                    id_nodo=source.id_nodo,
                )
                leases_by_key[key] = lease
            lease.area = round(lease.area + area, 4)
            lease.source_rows.extend(row.source.row_number for row in rows)

    return sorted(
        leases_by_key.values(),
        key=lambda item: (item.refcat_poligono, item.id_propietario, item.id_arrendatario, item.id_nodo),
    )


def build_sql(
    leases: list[LeaseImport],
    first_id: int,
    fecha_inicio: date,
    fecha_fin: date,
) -> str:
    columns = [
        "idArrendamiento",
        "refcatPoligono",
        "idPropietario",
        "idArrendatario",
        "fechaInicio",
        "fechaFin",
        "area",
        "idNodo",
    ]
    rows: list[list[Any]] = []
    for offset, lease in enumerate(leases):
        rows.append(
            [
                str(first_id + offset),
                lease.refcat_poligono,
                lease.id_propietario,
                lease.id_arrendatario,
                fecha_inicio,
                fecha_fin,
                lease.area,
                lease.id_nodo,
            ]
        )
    return sql_values_insert(decl.q_table(decl.CENTRAL_DB, ARRENDAMIENTOS_TABLE), columns, rows)


def validate_update_column(column: str) -> str:
    normalized = decl.normalize_key(column)
    for allowed in UPDATABLE_COLUMNS:
        if normalized == decl.normalize_key(allowed):
            return allowed
    raise ValueError(
        "Columna no permitida para UPDATE: "
        f"{column!r}. Columnas permitidas: {', '.join(sorted(UPDATABLE_COLUMNS))}."
    )


def lease_update_value(lease: LeaseImport, column: str) -> Any:
    if column == "area":
        return lease.area
    raise ValueError(f"Columna no soportada para UPDATE: {column!r}.")


def build_update_sql(
    leases: list[LeaseImport],
    existing_ids: dict[LeaseKey, str],
    update_column: str,
    warnings: list[str],
) -> tuple[str, int]:
    statements: list[str] = []
    missing_count = 0
    table = decl.q_table(decl.CENTRAL_DB, ARRENDAMIENTOS_TABLE)
    for lease in leases:
        id_arrendamiento = existing_ids.get(lease_key(lease))
        if not id_arrendamiento:
            missing_count += 1
            continue
        value = lease_update_value(lease, update_column)
        statements.append(
            f"UPDATE {table}\n"
            f"SET {decl.q_ident(update_column)} = {sql_literal(value)}\n"
            f"WHERE {decl.q_ident('idArrendamiento')} = {sql_literal(id_arrendamiento)};"
        )
    if missing_count:
        warnings.append(f"Arrendamientos generados sin fila existente para UPDATE: {missing_count}.")
    return "\n\n".join(statements), len(statements)


def build_output_text(
    leases_by_database: dict[str, list[LeaseImport]],
    warnings: list[str],
    excel_path: Path,
    raw_rows: int,
    id_campana: int,
    fecha_inicio: date,
    fecha_fin: date,
    first_id: int | None,
    mode: str,
    update_column: str | None = None,
    existing_ids: dict[LeaseKey, str] | None = None,
) -> str:
    leases = [lease for database in decl.DATABASE_SECTORS for lease in leases_by_database.get(database, [])]
    total_area = round(sum(lease.area for lease in leases), 4)
    if mode == "update":
        if existing_ids is None or update_column is None:
            raise ValueError("Faltan datos para generar UPDATE.")
        sql_body, sql_row_count = build_update_sql(leases, existing_ids, update_column, warnings)
        title = "-- UPDATEs generados para hidrasmart_is.aw_arrendamientos"
        operation_lines = [
            "-- Modo: UPDATE",
            f"-- Columna actualizada: {update_column}",
            "-- Coincidencia UPDATE: refcatPoligono + propietario + arrendatario + idNodo.",
            f"-- UPDATEs: {sql_row_count}",
        ]
    else:
        if first_id is None:
            raise ValueError("Falta first_id para generar INSERT.")
        sql_body = build_sql(leases, first_id, fecha_inicio, fecha_fin) if leases else ""
        title = "-- INSERTs generados para hidrasmart_is.aw_arrendamientos"
        operation_lines = [
            "-- Modo: INSERT",
            f"-- Arrendamientos: {len(leases)}",
            f"-- Primer idArrendamiento: {first_id}",
        ]
    lines = [
        title,
        f"-- Excel: {excel_path}",
        f"-- Filas Excel leidas: {raw_rows}",
        f"-- Campana: {id_campana}",
        f"-- Fechas: {fecha_inicio.isoformat()} a {fecha_fin.isoformat()}",
        "-- Criterio: filas Agricola donde nº usuario != nº usuario Arrendatario.",
        "-- Reparto: parcela padre Excel -> ge_poligonoscultivo oficiales, igual que importar_declaraciones.py.",
        "-- Nodo: se usa nombre Hidrante del Excel; si falta, nombre Contador. Se descarta SIN CONTADOR y no se valida contra ge_contadores.",
        "-- Agrupacion: refcatPoligono + propietario + arrendatario + idNodo.",
        "-- Aviso: aw_arrendamientos.area es decimal(10,0) en BBDD; el SQL muestra 4 decimales para revision.",
        f"-- Area total arrendada: {total_area:.4f}",
        *operation_lines,
        "",
    ]
    if warnings:
        lines.append("-- Avisos:")
        lines.extend(f"-- - {warning}" for warning in warnings)
        lines.append("")
    if sql_body:
        lines.append(sql_body)
    else:
        lines.append(f"-- No hay arrendamientos para {mode}.")
    return "\n".join(lines).strip() + "\n"


def write_output(text: str, output_path: Path | None, id_campana: int, mode: str) -> Path:
    if output_path is None:
        output_dir = default_output_dir()
        output_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = output_dir / f"{mode}_arrendamientos_{id_campana}_{stamp}.sql"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(text, encoding="utf-8")
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Genera INSERTs o UPDATEs para hidrasmart_is.aw_arrendamientos desde usuariosParcelasUsos."
    )
    parser.add_argument("--excel", default=str(default_excel_path()), help="Ruta del Excel.")
    parser.add_argument("--env", default=None, help="Ruta del .env con credenciales MySQL.")
    parser.add_argument("--ignore-file", default=str(decl.default_ignore_path()), help="TXT de refcats a ignorar.")
    parser.add_argument("--databases", default="all", help="Bases de poligonos a procesar: all, b1,b2,b3,b4,b5.")
    parser.add_argument("--campana", type=int, default=None, help="idCampana. Si se omite se usa la activa.")
    parser.add_argument("--fecha-inicio", default=None, help="Fecha manual YYYY-MM-DD.")
    parser.add_argument("--fecha-fin", default=None, help="Fecha manual YYYY-MM-DD.")
    parser.add_argument("--start-id", type=int, default=None, help="Primer idArrendamiento manual.")
    parser.add_argument("--update", action="store_true", help="Genera UPDATEs sobre filas existentes en vez de INSERTs.")
    parser.add_argument(
        "--update-column",
        default="area",
        help="Columna a actualizar cuando se usa --update. Actualmente permitida: area.",
    )
    parser.add_argument("--output", default=None, help="Ruta del .sql de salida.")
    parser.add_argument("--print", action="store_true", help="Imprime el SQL generado.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    excel_path = Path(args.excel).expanduser().resolve()
    if not excel_path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {excel_path}")

    env = decl.load_env(decl.resolve_env_file(args.env))
    if args.fecha_inicio and args.fecha_fin:
        id_campana = args.campana or datetime.now().year
        fecha_inicio = parse_date(args.fecha_inicio)
        fecha_fin = parse_date(args.fecha_fin)
    else:
        id_campana, fecha_inicio, fecha_fin = fetch_campaign_dates(env, args.campana)
    mode = "update" if args.update else "insert"
    update_column = validate_update_column(args.update_column) if args.update else None
    first_id = None if args.update else args.start_id if args.start_id is not None else fetch_next_arrendamiento_id(env)
    databases = decl.parse_databases(args.databases)

    ignored_refcats = decl.load_ignored_refcats(Path(args.ignore_file).expanduser().resolve() if args.ignore_file else None)
    excel_rows, warnings, raw_rows = read_excel_rows(excel_path, ignored_refcats)
    rows_by_database, route_warnings = route_rows_by_database(env, excel_rows, databases)
    warnings.extend(route_warnings)

    leases_by_database: dict[str, list[LeaseImport]] = {}
    for database in databases:
        leases_by_database[database] = build_leases_for_database(
            env,
            database,
            rows_by_database.get(database, []),
            warnings,
        )

    existing_ids = fetch_existing_lease_ids(env, warnings) if args.update else None
    output_text = build_output_text(
        leases_by_database,
        warnings,
        excel_path,
        raw_rows,
        id_campana,
        fecha_inicio,
        fecha_fin,
        first_id,
        mode,
        update_column,
        existing_ids,
    )
    output_path = write_output(output_text, Path(args.output).expanduser().resolve() if args.output else None, id_campana, mode)
    if args.print:
        print(output_text)
    total_leases = sum(len(items) for items in leases_by_database.values())
    total_area = sum(lease.area for leases in leases_by_database.values() for lease in leases)
    print(f"SQL generado: {output_path}")
    print(f"Arrendamientos: {total_leases} | area total: {total_area:.4f} ha | avisos: {len(warnings)}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise SystemExit(1)
