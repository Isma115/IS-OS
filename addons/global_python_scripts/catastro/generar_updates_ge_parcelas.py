#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass
from pathlib import Path


BALSA_CONFIG = {
    "balsa1": {
        "database": "hidrasmart_is_b1",
        "sectors": {"SECTOR 1"},
    },
    "balsa2": {
        "database": "hidrasmart_is_b2",
        "sectors": {"SECTOR 2", "SECTOR 6"},
    },
    "balsa3": {
        "database": "hidrasmart_is_b3",
        "sectors": {"SECTOR 3"},
    },
}
REQUIRED_COLUMNS = ("refcat", "poligono", "parcela", "sector", "paraje", "municipio")


@dataclass(frozen=True)
class ParcelUpdate:
    refcat: str
    poligono: str
    parcela: str
    sector: str
    paraje: str
    municipio: str


def clean(value: object) -> str:
    return " ".join(str(value or "").strip().split())


def sql_string(value: str) -> str:
    return "'" + value.replace("\\", "\\\\").replace("'", "''") + "'"


def normalize_sector(value: str) -> str:
    value = clean(value).upper()
    if value.startswith("SECTOR "):
        return value
    digits = "".join(ch for ch in value if ch.isdigit())
    return f"SECTOR {int(digits)}" if digits else value


def read_updates(csv_path: Path) -> tuple[dict[str, ParcelUpdate], list[str]]:
    updates: dict[str, ParcelUpdate] = {}
    skipped: list[str] = []

    with csv_path.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        missing = [column for column in REQUIRED_COLUMNS if column not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"Faltan columnas en {csv_path}: {', '.join(missing)}")

        for row in reader:
            refcat = clean(row.get("refcat", "")).upper()
            poligono = clean(row.get("poligono", ""))
            parcela = clean(row.get("parcela", ""))
            sector = normalize_sector(clean(row.get("sector", "")))
            paraje = clean(row.get("paraje", "")).upper()
            municipio = clean(row.get("municipio", "")).upper()

            if not refcat:
                continue
            if not all((poligono, parcela, sector, paraje, municipio)):
                skipped.append(refcat)
                continue
            updates.setdefault(
                refcat,
                ParcelUpdate(
                    refcat=refcat,
                    poligono=poligono,
                    parcela=parcela,
                    sector=sector,
                    paraje=paraje,
                    municipio=municipio,
                ),
            )

    return updates, sorted(set(skipped))


def build_update_statement(update: ParcelUpdate) -> str:
    assignments = [
        f"poligono = {sql_string(update.poligono)}",
        f"parcela = {sql_string(update.parcela)}",
        f"paraje = {sql_string(update.paraje)}",
        f"sector = {sql_string(update.sector)}",
        f"terminoMunicipal = {sql_string(update.municipio)}",
    ]
    return f"UPDATE ge_parcelas SET {', '.join(assignments)} WHERE refCat = {sql_string(update.refcat)};"


def write_sql_file(output_path: Path, database: str, updates: list[ParcelUpdate]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8") as file:
        file.write(f"USE `{database}`;\n")
        file.write("START TRANSACTION;\n\n")
        for update in updates:
            file.write(build_update_statement(update))
            file.write("\n")
        file.write("\n")
        file.write("COMMIT;\n")


def build_arg_parser() -> argparse.ArgumentParser:
    project_root = Path(__file__).resolve().parents[3]
    script_dir = project_root / "Obtener nuevos campos API"
    ficheros_dir = project_root / "ficheros"
    parser = argparse.ArgumentParser(
        description="Genera sentencias UPDATE para ge_parcelas por base de datos de balsa."
    )
    parser.add_argument("--input", type=Path, default=ficheros_dir / "parcelas_catastro.csv")
    parser.add_argument("--output-dir", type=Path, default=script_dir / "sql_updates_ge_parcelas")
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()
    updates_by_refcat, skipped_refcats = read_updates(args.input)

    all_sql_path = args.output_dir / "updates_ge_parcelas_todas_balsas.sql"
    all_sql_path.parent.mkdir(parents=True, exist_ok=True)

    with all_sql_path.open("w", encoding="utf-8") as combined_file:
        for balsa_name, config in BALSA_CONFIG.items():
            sectors = config["sectors"]
            database = config["database"]
            updates = sorted(
                (update for update in updates_by_refcat.values() if update.sector in sectors),
                key=lambda update: update.refcat,
            )
            output_path = args.output_dir / f"updates_ge_parcelas_{balsa_name}.sql"
            write_sql_file(output_path, database, updates)

            combined_file.write(f"-- {balsa_name}: {database}\n")
            combined_file.write(f"USE `{database}`;\n")
            combined_file.write("START TRANSACTION;\n\n")
            for update in updates:
                combined_file.write(build_update_statement(update))
                combined_file.write("\n")
            combined_file.write("\n")
            combined_file.write("COMMIT;\n\n")

            print(f"{output_path}: {len(updates)} UPDATEs")

    if skipped_refcats:
        error_hint = args.input.with_name(f"{args.input.stem}_errores.csv")
        print(f"{len(skipped_refcats)} refcats sin datos completos; revisa {error_hint}")
    print(f"{all_sql_path}: SQL conjunto")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
