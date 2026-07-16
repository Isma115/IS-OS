#!/usr/bin/env python3
"""Lista parcelas presentes en el SHP desactualizado y ausentes en el actualizado."""

from __future__ import annotations

import argparse
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import shapefile
except ImportError as exc:
    raise SystemExit(
        "Falta la dependencia 'pyshp'. Instalacion: python3 -m pip install pyshp"
    ) from exc


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
UPDATED_SHP = SCRIPT_DIR / "Parcelas_Argamasilla" / "PARCELA.SHP"
OUTDATED_SHP = (
    SCRIPT_DIR
    / "Parcelas_Argamasilla_Desactualizada"
    / "ParcelasZZRRPenarroya_Sector.shp"
)
REFCAT_FIELD = "REFCAT"
STALE_INDEX_SUFFIXES = {".sbn", ".sbx", ".qix", ".fbn", ".fbx", ".ain", ".aih"}


def detect_encoding(shp_path: Path) -> str:
    cpg_path = shp_path.with_suffix(".cpg")
    if cpg_path.exists():
        encoding = cpg_path.read_text(encoding="ascii", errors="ignore").strip()
        if encoding:
            return encoding
    return "latin1"


def read_records(shp_path: Path) -> list[dict[str, Any]]:
    if not shp_path.exists():
        raise FileNotFoundError(f"No existe el fichero: {shp_path}")

    reader = shapefile.Reader(
        str(shp_path),
        encoding=detect_encoding(shp_path),
        encodingErrors="replace",
    )
    fields = [field[0].upper() for field in reader.fields[1:]]
    records = [dict(zip(fields, record)) for record in reader.iterRecords()]
    reader.close()
    return records


def shapefile_components(shp_path: Path) -> list[Path]:
    return sorted(path for path in shp_path.parent.glob(f"{shp_path.stem}.*") if path.is_file())


def make_backup(shp_path: Path) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = shp_path.parent / f"{shp_path.stem}_backup_{timestamp}.zip"

    with zipfile.ZipFile(backup_path, "w", compression=zipfile.ZIP_DEFLATED) as backup:
        for component in shapefile_components(shp_path):
            backup.write(component, arcname=component.name)

    return backup_path


def copy_sidecar_files(source_shp: Path, target_shp: Path) -> None:
    for suffix in (".prj", ".cpg"):
        source = source_shp.with_suffix(suffix)
        if source.exists():
            shutil.copy2(source, target_shp.with_suffix(suffix))


def remove_stale_indexes(shp_path: Path) -> None:
    for component in shapefile_components(shp_path):
        if component.suffix.lower() in STALE_INDEX_SUFFIXES:
            component.unlink()


def delete_refcats_from_shp(shp_path: Path, refcats_to_delete: set[str]) -> int:
    encoding = detect_encoding(shp_path)
    reader = shapefile.Reader(str(shp_path), encoding=encoding, encodingErrors="replace")
    field_names = [field[0].upper() for field in reader.fields[1:]]

    with tempfile.TemporaryDirectory(prefix=f"{shp_path.stem}_") as tmp_dir:
        tmp_base = Path(tmp_dir) / shp_path.stem
        writer = shapefile.Writer(
            str(tmp_base),
            shapeType=reader.shapeType,
            encoding=encoding,
            encodingErrors="replace",
        )
        writer.autoBalance = 1

        for field in reader.fields[1:]:
            name, field_type, size, decimal = field
            writer.field(name, field_type, size=size, decimal=decimal)

        kept = 0
        deleted = 0
        for shape_record in reader.iterShapeRecords():
            record = dict(zip(field_names, shape_record.record))
            if clean_refcat(record.get(REFCAT_FIELD)) in refcats_to_delete:
                deleted += 1
                continue

            writer.shape(shape_record.shape)
            writer.record(*shape_record.record)
            kept += 1

        writer.close()
        reader.close()
        copy_sidecar_files(shp_path, tmp_base.with_suffix(".shp"))

        rewritten = shapefile.Reader(
            str(tmp_base.with_suffix(".shp")),
            encoding=encoding,
            encodingErrors="replace",
        )
        rewritten_count = len(rewritten)
        rewritten.close()
        if rewritten_count != kept:
            raise RuntimeError(
                f"Validacion fallida: se esperaban {kept} registros y se escribieron {rewritten_count}."
            )

        for suffix in (".shp", ".shx", ".dbf", ".prj", ".cpg"):
            source = tmp_base.with_suffix(suffix)
            if source.exists():
                shutil.move(str(source), shp_path.with_suffix(suffix))

    remove_stale_indexes(shp_path)
    return deleted


def ask_yes_no(question: str) -> bool:
    while True:
        answer = input(f"{question} [s/N]: ").strip().lower()
        if answer in {"s", "si", "sí", "y", "yes"}:
            return True
        if answer in {"", "n", "no"}:
            return False
        print("Respuesta no valida. Escribe 's' para si o 'n' para no.")


def clean_refcat(value: Any) -> str:
    return "" if value is None else str(value).strip()


def format_table(rows: list[dict[str, Any]], columns: list[str]) -> str:
    widths = {
        column: max(len(column), *(len(str(row.get(column, ""))) for row in rows))
        for column in columns
    }
    header = "  ".join(column.ljust(widths[column]) for column in columns)
    separator = "  ".join("-" * widths[column] for column in columns)
    body = [
        "  ".join(str(row.get(column, "")).ljust(widths[column]) for column in columns)
        for row in rows
    ]
    return "\n".join([header, separator, *body])


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Imprime las parcelas/refcats que estan en el SHP desactualizado "
            "pero ya no aparecen en el SHP actualizado."
        )
    )
    parser.add_argument(
        "--actualizado",
        type=Path,
        default=UPDATED_SHP,
        help=f"SHP actualizado. Por defecto: {UPDATED_SHP}",
    )
    parser.add_argument(
        "--desactualizado",
        type=Path,
        default=OUTDATED_SHP,
        help=f"SHP desactualizado. Por defecto: {OUTDATED_SHP}",
    )
    parser.add_argument(
        "--solo-refcat",
        action="store_true",
        help="Imprime solo una referencia catastral por linea.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    updated_records = read_records(args.actualizado)
    outdated_records = read_records(args.desactualizado)

    updated_refcats = {
        clean_refcat(record.get(REFCAT_FIELD))
        for record in updated_records
        if clean_refcat(record.get(REFCAT_FIELD))
    }

    removed_rows = [
        record
        for record in outdated_records
        if clean_refcat(record.get(REFCAT_FIELD))
        and clean_refcat(record.get(REFCAT_FIELD)) not in updated_refcats
    ]
    removed_rows.sort(
        key=lambda row: (
            str(row.get("HOJA", "")),
            str(row.get("MASA", "")),
            str(row.get("PARCELA", "")),
            clean_refcat(row.get(REFCAT_FIELD)),
        )
    )

    if args.solo_refcat:
        for row in removed_rows:
            print(clean_refcat(row.get(REFCAT_FIELD)))
        return

    print(f"Parcelas a eliminar de {args.desactualizado}: {len(removed_rows)}")

    if not removed_rows:
        return

    columns = ["REFCAT", "HOJA", "MASA", "PARCELA"]
    if any("SECTOR" in row for row in removed_rows):
        columns.append("SECTOR")
    print(format_table(removed_rows, columns))

    if not ask_yes_no(
        "Quieres eliminar estos registros directamente del SHP desactualizado?"
    ):
        print("No se ha modificado el SHP desactualizado.")
        return

    refcats_to_delete = {
        clean_refcat(row.get(REFCAT_FIELD))
        for row in removed_rows
        if clean_refcat(row.get(REFCAT_FIELD))
    }
    backup_path = make_backup(args.desactualizado)
    deleted = delete_refcats_from_shp(args.desactualizado, refcats_to_delete)
    print(f"Registros eliminados: {deleted}")
    print(f"Copia de seguridad: {backup_path}")


if __name__ == "__main__":
    main()
