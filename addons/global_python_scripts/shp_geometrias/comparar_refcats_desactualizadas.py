#!/usr/bin/env python3
"""Compara REFCAT de parcelas desactualizadas contra parcelas actualizadas."""

from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
from typing import Any

try:
    import shapefile
except ImportError as exc:
    raise SystemExit(
        "Falta la dependencia 'pyshp'. Instalacion: python3 -m pip install pyshp"
    ) from exc


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
UPDATED_DEFAULT = SCRIPT_DIR / "parcelas_actualizadas"
OUTDATED_DEFAULT = SCRIPT_DIR / "input_parcelas" / "desactualizadas"
REFCAT_FIELD = "REFCAT"
SECTOR_FIELD = "SECTOR"
PRESENT_FIELD = "ESTA_EN"
MISSING_FIELD = "NO_ESTA_EN"
UPDATED_LABEL = "parcelas_actualizadas"
OUTDATED_LABEL = "input_parcelas/desactualizadas"


def detect_encoding(shp_path: Path) -> str:
    cpg_path = shp_path.with_suffix(".cpg")
    if cpg_path.exists():
        encoding = cpg_path.read_text(encoding="ascii", errors="ignore").strip()
        if encoding:
            return encoding
    return "latin1"


def find_single_shp(path: Path, label: str) -> Path:
    resolved = path.resolve()
    if resolved.is_file():
        return resolved
    if not resolved.is_dir():
        raise FileNotFoundError(f"No existe {label}: {resolved}")

    shp_files = sorted(
        {
            candidate
            for pattern in ("*.shp", "*.SHP")
            for candidate in resolved.glob(pattern)
            if candidate.is_file()
        }
    )
    if not shp_files:
        raise FileNotFoundError(f"No se ha encontrado ningun .shp en {label}: {resolved}")
    if len(shp_files) > 1:
        names = ", ".join(shp.name for shp in shp_files)
        raise ValueError(f"Hay mas de un .shp en {label}: {resolved}. Ficheros: {names}")
    return shp_files[0]


def clean_refcat(value: Any) -> str:
    return "" if value is None else str(value).strip()


def clean_value(value: Any) -> str:
    return "" if value is None else str(value).strip()


def read_records(shp_path: Path, required_fields: set[str]) -> list[dict[str, str]]:
    if not shp_path.exists():
        raise FileNotFoundError(f"No existe el fichero: {shp_path}")

    reader = shapefile.Reader(
        str(shp_path),
        encoding=detect_encoding(shp_path),
        encodingErrors="replace",
    )
    field_names = [field[0].upper() for field in reader.fields[1:]]
    missing_fields = sorted(required_fields - set(field_names))
    if missing_fields:
        reader.close()
        raise ValueError(f"El SHP no tiene campos {missing_fields}: {shp_path}")

    records = [
        {
            field_name: clean_value(value)
            for field_name, value in zip(field_names, record)
        }
        for record in reader.iterRecords()
    ]
    reader.close()
    return records


def format_table(rows: list[dict[str, str]], columns: list[str]) -> str:
    widths = {
        column: max(len(column), *(len(row.get(column, "")) for row in rows))
        for column in columns
    }
    header = "  ".join(column.ljust(widths[column]) for column in columns)
    separator = "  ".join("-" * widths[column] for column in columns)
    body = [
        "  ".join(row.get(column, "").ljust(widths[column]) for column in columns)
        for row in rows
    ]
    return "\n".join([header, separator, *body])


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Imprime los REFCAT que estan en input_parcelas/desactualizadas "
            "y no estan en parcelas_actualizadas."
        )
    )
    parser.add_argument(
        "--actualizado",
        type=Path,
        default=UPDATED_DEFAULT,
        help=f"SHP o carpeta de parcelas actualizadas. Por defecto: {UPDATED_DEFAULT}",
    )
    parser.add_argument(
        "--desactualizado",
        type=Path,
        default=OUTDATED_DEFAULT,
        help=f"SHP o carpeta de parcelas desactualizadas. Por defecto: {OUTDATED_DEFAULT}",
    )
    parser.add_argument(
        "--solo-refcat",
        action="store_true",
        help="Imprime solo los REFCAT, uno por linea.",
    )
    parser.add_argument(
        "--solo-conteo",
        action="store_true",
        help="Imprime solo el resumen numerico, sin listar los REFCAT.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    updated_shp = find_single_shp(args.actualizado, "parcelas actualizadas")
    outdated_shp = find_single_shp(args.desactualizado, "parcelas desactualizadas")

    updated_records = read_records(updated_shp, {REFCAT_FIELD})
    outdated_records = read_records(outdated_shp, {REFCAT_FIELD, SECTOR_FIELD})

    updated_refcats = [
        refcat
        for record in updated_records
        if (refcat := clean_refcat(record.get(REFCAT_FIELD)))
    ]
    outdated_refcats = [
        refcat
        for record in outdated_records
        if (refcat := clean_refcat(record.get(REFCAT_FIELD)))
    ]

    updated_unique = set(updated_refcats)
    outdated_unique = set(outdated_refcats)
    missing_in_updated = sorted(outdated_unique - updated_unique)
    missing_refcats = set(missing_in_updated)
    seen_rows = set()
    missing_rows = []

    for record in outdated_records:
        refcat = clean_refcat(record.get(REFCAT_FIELD))
        if refcat not in missing_refcats:
            continue

        sector = clean_value(record.get(SECTOR_FIELD))
        row_key = (refcat, sector)
        if row_key in seen_rows:
            continue
        seen_rows.add(row_key)
        missing_rows.append(
            {
                REFCAT_FIELD: refcat,
                SECTOR_FIELD: sector,
                PRESENT_FIELD: OUTDATED_LABEL,
                MISSING_FIELD: UPDATED_LABEL,
            }
        )

    missing_rows.sort(key=lambda row: (row[SECTOR_FIELD], row[REFCAT_FIELD]))

    if args.solo_refcat:
        for row in missing_rows:
            print(row[REFCAT_FIELD])
        return

    print(f"SHP actualizado: {updated_shp}")
    print(f"SHP desactualizado: {outdated_shp}")
    print(f"REFCAT en actualizado: {len(updated_unique)} unicos ({len(updated_refcats)} registros)")
    print(f"REFCAT en desactualizado: {len(outdated_unique)} unicos ({len(outdated_refcats)} registros)")
    print(
        "REFCAT en desactualizado que no estan en actualizado: "
        f"{len(missing_in_updated)}"
    )

    duplicated = [
        refcat
        for refcat, count in Counter(outdated_refcats).items()
        if count > 1
    ]
    if duplicated:
        print(f"REFCAT duplicados en desactualizado: {len(duplicated)}")

    if args.solo_conteo:
        return

    if missing_rows:
        print(
            "Listado: cada REFCAT impreso esta en "
            f"{OUTDATED_LABEL} y no esta en {UPDATED_LABEL}."
        )
        print(
            format_table(
                missing_rows,
                [REFCAT_FIELD, SECTOR_FIELD, PRESENT_FIELD, MISSING_FIELD],
            )
        )


if __name__ == "__main__":
    main()
