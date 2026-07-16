#!/usr/bin/env python3
"""Genera SHP de salida eliminando sobrantes y sincronizando geometria/datos."""

from __future__ import annotations

import argparse
import shutil
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any

try:
    import shapefile
except ImportError as exc:
    raise SystemExit(
        "Falta la dependencia 'pyshp'. Instalacion: python3 -m pip install pyshp"
    ) from exc

try:
    from shapely.geometry import shape as shapely_shape
except ImportError:
    shapely_shape = None


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
INPUT_DIRS = {
    "parcela": SCRIPT_DIR / "input_parcelas",
    "subparcela": SCRIPT_DIR / "input_subparcelas",
}
OUTPUT_DIRS = {
    "parcela": SCRIPT_DIR / "output_parcelas",
    "subparcela": SCRIPT_DIR / "output_subparcelas",
}
REFCAT_FIELD = "REFCAT"
KEY_FIELDS = {
    "parcela": ["REFCAT"],
    "subparcela": ["REFCAT", "SUBPARCE"],
}


def detect_encoding(shp_path: Path) -> str:
    cpg_path = shp_path.with_suffix(".cpg")
    if cpg_path.exists():
        encoding = cpg_path.read_text(encoding="ascii", errors="ignore").strip()
        if encoding:
            return encoding
    return "latin1"


def clean_refcat(value: Any) -> str:
    return "" if value is None else str(value).strip()


def record_key(record: dict[str, Any], key_fields: list[str]) -> tuple[str, ...] | None:
    values = tuple(clean_refcat(record.get(field_name)) for field_name in key_fields)
    if any(not value for value in values):
        return None
    return values


def format_key(key: tuple[str, ...]) -> str:
    return "|".join(key)


def shapefile_components(shp_path: Path) -> list[Path]:
    return sorted(path for path in shp_path.parent.glob(f"{shp_path.stem}.*") if path.is_file())


def clear_shapefile_components(shp_path: Path) -> None:
    for component in shapefile_components(shp_path):
        component.unlink()


def recreate_output_dir(output_dir: Path, source_paths: list[Path]) -> None:
    output_resolved = output_dir.resolve()
    for source_path in source_paths:
        source_resolved = source_path.resolve()
        if output_resolved == source_resolved or output_resolved in source_resolved.parents:
            raise ValueError(
                f"La carpeta output no puede contener un fichero de origen: {output_dir}"
            )

    if output_dir.exists():
        shutil.rmtree(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)


def copy_shapefile(source_shp: Path, target_dir: Path) -> Path:
    if not source_shp.exists():
        raise FileNotFoundError(f"No existe el SHP a copiar: {source_shp}")
    if source_shp.parent.resolve() == target_dir.resolve():
        raise ValueError("La carpeta destino no puede ser la misma que la carpeta origen.")

    target_dir.mkdir(parents=True, exist_ok=True)
    target_shp = target_dir / source_shp.name
    clear_shapefile_components(target_shp)

    for component in shapefile_components(source_shp):
        shutil.copy2(component, target_dir / component.name)

    return target_shp


def copy_updated_shapefiles(source_shps: list[Path], source_root: Path, target_root: Path) -> list[Path]:
    copied: list[Path] = []
    target_root.mkdir(parents=True, exist_ok=True)

    for source_shp in source_shps:
        try:
            relative_path = source_shp.relative_to(source_root)
        except ValueError:
            relative_path = Path(source_shp.name)
        target_dir = target_root / relative_path.parent
        copied.append(copy_shapefile(source_shp, target_dir))

    return copied


def find_shps_recursive(folder: Path, label: str) -> list[Path]:
    if not folder.exists():
        raise FileNotFoundError(f"No existe la carpeta {label}: {folder}")

    shp_files = sorted(
        {
            path
            for pattern in ("*.shp", "*.SHP")
            for path in folder.rglob(pattern)
            if path.is_file()
        }
    )
    if not shp_files:
        raise FileNotFoundError(f"No se ha encontrado ningun .shp en {label}: {folder}")

    return shp_files


def find_single_shp(folder: Path, label: str) -> Path:
    if not folder.exists():
        raise FileNotFoundError(f"No existe la carpeta {label}: {folder}")

    shp_files = sorted(path for path in folder.glob("*.shp") if path.is_file())
    shp_files.extend(path for path in folder.glob("*.SHP") if path.is_file())
    unique_shp_files = sorted(set(shp_files))

    if not unique_shp_files:
        raise FileNotFoundError(f"No se ha encontrado ningun .shp en {label}: {folder}")
    if len(unique_shp_files) > 1:
        names = ", ".join(path.name for path in unique_shp_files)
        raise ValueError(f"Hay mas de un .shp en {label}: {folder}. Ficheros: {names}")

    return unique_shp_files[0]


def resolve_updated_inputs(
    tipo: str,
    actualizado_arg: Path | None,
) -> tuple[list[Path], Path]:
    default_root = INPUT_DIRS[tipo] / "actualizadas"

    if actualizado_arg is None:
        return find_shps_recursive(default_root, f"{tipo} actualizadas"), default_root.resolve()

    actualizado = actualizado_arg.resolve()
    if actualizado.is_dir():
        return find_shps_recursive(actualizado, f"{tipo} actualizadas"), actualizado
    if actualizado.is_file():
        return [actualizado], actualizado.parent

    raise FileNotFoundError(f"No existe el SHP/carpeta de actualizadas: {actualizado}")


def resolve_outdated_input(
    tipo: str,
    municipio: str,
    desactualizado_arg: Path | None,
) -> Path:
    if desactualizado_arg is None:
        return find_single_shp(
            INPUT_DIRS[tipo] / "desactualizadas",
            f"{tipo} desactualizadas",
        ).resolve()

    desactualizado = desactualizado_arg.resolve()
    if desactualizado.is_dir():
        return find_single_shp(desactualizado, f"{tipo} desactualizadas").resolve()
    if desactualizado.is_file():
        return desactualizado

    raise FileNotFoundError(f"No existe el SHP/carpeta de desactualizadas: {desactualizado}")


def resolve_paths(
    tipo: str,
    municipio: str,
    actualizado_arg: Path | None,
    desactualizado_arg: Path | None,
    output_arg: Path | None,
) -> tuple[list[Path], Path, Path, Path]:
    output_dir = output_arg or OUTPUT_DIRS[tipo]
    actualizados, actualizados_root = resolve_updated_inputs(tipo, actualizado_arg)
    desactualizado = resolve_outdated_input(tipo, municipio, desactualizado_arg)

    return actualizados, actualizados_root, desactualizado, output_dir.resolve()


def resolve_synced_parcels_shp(municipio: str, parcelas_sincronizadas_arg: Path | None) -> Path:
    if parcelas_sincronizadas_arg is None:
        return find_single_shp(
            OUTPUT_DIRS["parcela"] / "sincronizadas" / municipio,
            f"parcelas sincronizadas/{municipio}",
        ).resolve()

    parcelas_sincronizadas = parcelas_sincronizadas_arg.resolve()
    if parcelas_sincronizadas.is_dir():
        return find_single_shp(parcelas_sincronizadas, "parcelas sincronizadas").resolve()
    if parcelas_sincronizadas.is_file():
        return parcelas_sincronizadas

    raise FileNotFoundError(
        f"No existe el SHP/carpeta de parcelas sincronizadas: {parcelas_sincronizadas}"
    )


def read_updated_by_key(
    updated_shps: list[Path],
    key_fields: list[str],
) -> tuple[dict[tuple[str, ...], tuple[Any, list[Any]]], list[str], list[str]]:
    common_field_names: list[str] | None = None
    keys: list[tuple[str, ...]] = []
    records_by_key: dict[tuple[str, ...], tuple[Any, list[Any]]] = {}

    for updated_shp in updated_shps:
        if not updated_shp.exists():
            raise FileNotFoundError(f"No existe el fichero actualizado: {updated_shp}")

        reader = shapefile.Reader(
            str(updated_shp),
            encoding=detect_encoding(updated_shp),
            encodingErrors="replace",
        )
        field_names = [field[0].upper() for field in reader.fields[1:]]
        if REFCAT_FIELD not in field_names:
            raise ValueError(f"El fichero actualizado no tiene campo {REFCAT_FIELD}: {updated_shp}")
        missing_key_fields = [field_name for field_name in key_fields if field_name not in field_names]
        if missing_key_fields:
            raise ValueError(
                f"El fichero actualizado no tiene campos clave {missing_key_fields}: {updated_shp}"
            )
        if common_field_names is None:
            common_field_names = field_names
        elif field_names != common_field_names:
            raise ValueError(
                "Los SHP actualizados no tienen el mismo esquema de campos. "
                f"Primer esquema: {common_field_names}. Esquema distinto en {updated_shp}: {field_names}"
            )

        for shape_record in reader.iterShapeRecords():
            record_values = list(shape_record.record)
            record = dict(zip(field_names, record_values))
            key = record_key(record, key_fields)
            if key is None:
                continue
            keys.append(key)
            records_by_key.setdefault(key, (shape_record.shape, record_values))

        reader.close()

    duplicate_keys = sorted(format_key(key) for key, count in Counter(keys).items() if count > 1)
    return records_by_key, common_field_names or [], duplicate_keys


def read_refcats(shp_path: Path) -> set[str]:
    reader = shapefile.Reader(
        str(shp_path),
        encoding=detect_encoding(shp_path),
        encodingErrors="replace",
    )
    field_names = [field[0].upper() for field in reader.fields[1:]]
    if REFCAT_FIELD not in field_names:
        raise ValueError(f"El fichero no tiene campo {REFCAT_FIELD}: {shp_path}")

    refcat_index = field_names.index(REFCAT_FIELD)
    refcats = {
        clean_refcat(record[refcat_index])
        for record in reader.iterRecords()
        if clean_refcat(record[refcat_index])
    }
    reader.close()
    return refcats


def geometry_measurements(shape: Any) -> tuple[float | None, float | None]:
    if shapely_shape is None:
        return None, None
    geometry = shapely_shape(shape.__geo_interface__)
    return geometry.length, geometry.area


def build_updated_record(
    outdated_field_names: list[str],
    outdated_values: list[Any],
    updated_field_names: list[str],
    updated_values: list[Any],
    updated_shape: Any,
) -> list[Any]:
    outdated_record = dict(zip(outdated_field_names, outdated_values))
    updated_record = dict(zip(updated_field_names, updated_values))
    merged = dict(outdated_record)

    for field_name, value in updated_record.items():
        if field_name in merged:
            merged[field_name] = value

    length, area = geometry_measurements(updated_shape)
    if length is not None and "SHAPE_LENG" in merged:
        merged["SHAPE_LENG"] = length
    if area is not None and "SHAPE_AREA" in merged:
        merged["SHAPE_AREA"] = area

    return [merged.get(field_name) for field_name in outdated_field_names]


def copy_projection_from_updated(updated_shp: Path, target_shp: Path) -> None:
    source_prj = updated_shp.with_suffix(".PRJ")
    if not source_prj.exists():
        source_prj = updated_shp.with_suffix(".prj")
    if source_prj.exists():
        shutil.copy2(source_prj, target_shp.with_suffix(".prj"))


def copy_sidecar_files(source_shp: Path, target_shp: Path) -> None:
    for suffix in (".prj", ".cpg"):
        source = source_shp.with_suffix(suffix)
        if source.exists():
            shutil.copy2(source, target_shp.with_suffix(suffix))


def sync_outdated_with_updated(
    updated_shps: list[Path],
    outdated_shp: Path,
    target_shp: Path,
    key_fields: list[str],
    allowed_refcats: set[str] | None = None,
) -> dict[str, Any]:
    if not outdated_shp.exists():
        raise FileNotFoundError(f"No existe el fichero desactualizado: {outdated_shp}")
    if outdated_shp.resolve() == target_shp.resolve():
        raise ValueError("El SHP destino no puede ser el mismo fichero que el SHP de origen.")

    updated_by_key, updated_field_names, duplicate_keys = read_updated_by_key(updated_shps, key_fields)

    encoding = detect_encoding(outdated_shp)
    reader = shapefile.Reader(str(outdated_shp), encoding=encoding, encodingErrors="replace")
    outdated_field_names = [field[0].upper() for field in reader.fields[1:]]
    if REFCAT_FIELD not in outdated_field_names:
        raise ValueError(f"El fichero desactualizado no tiene campo {REFCAT_FIELD}.")
    missing_key_fields = [field_name for field_name in key_fields if field_name not in outdated_field_names]
    if missing_key_fields:
        raise ValueError(
            f"El fichero desactualizado no tiene campos clave {missing_key_fields}: {outdated_shp}"
        )

    target_shp.parent.mkdir(parents=True, exist_ok=True)
    clear_shapefile_components(target_shp)

    with tempfile.TemporaryDirectory(prefix=f"{outdated_shp.stem}_") as tmp_dir:
        tmp_base = Path(tmp_dir) / outdated_shp.stem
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

        total = 0
        updated_count = 0
        deleted_count = 0
        deleted_without_updated_count = 0
        deleted_outside_allowed_count = 0
        deleted_empty_refcat_count = 0

        for shape_record in reader.iterShapeRecords():
            total += 1
            outdated_values = list(shape_record.record)
            outdated_record = dict(zip(outdated_field_names, outdated_values))
            refcat = clean_refcat(outdated_record.get(REFCAT_FIELD))
            key = record_key(outdated_record, key_fields)
            updated_match = updated_by_key.get(key) if key is not None else None

            if allowed_refcats is not None and refcat not in allowed_refcats:
                deleted_count += 1
                deleted_outside_allowed_count += 1
                if not refcat:
                    deleted_empty_refcat_count += 1
                continue

            if updated_match is None:
                deleted_count += 1
                deleted_without_updated_count += 1
                if not refcat:
                    deleted_empty_refcat_count += 1
                continue

            updated_shape, updated_values = updated_match
            writer.shape(updated_shape)
            writer.record(
                *build_updated_record(
                    outdated_field_names,
                    outdated_values,
                    updated_field_names,
                    updated_values,
                    updated_shape,
                )
            )
            updated_count += 1

        writer.close()
        reader.close()
        copy_sidecar_files(outdated_shp, tmp_base.with_suffix(".shp"))
        copy_projection_from_updated(updated_shps[0], tmp_base.with_suffix(".shp"))

        rewritten = shapefile.Reader(str(tmp_base.with_suffix(".shp")), encoding=encoding)
        rewritten_count = len(rewritten)
        rewritten.close()
        if rewritten_count != updated_count:
            raise RuntimeError(
                f"Validacion fallida: se esperaban {updated_count} registros y se escribieron {rewritten_count}."
            )

        for suffix in (".shp", ".shx", ".dbf", ".prj", ".cpg"):
            source = tmp_base.with_suffix(suffix)
            if source.exists():
                shutil.move(str(source), target_shp.with_suffix(suffix))

    return {
        "total": total,
        "updated": updated_count,
        "deleted": deleted_count,
        "deleted_without_updated": deleted_without_updated_count,
        "deleted_outside_allowed": deleted_outside_allowed_count,
        "deleted_empty_refcat": deleted_empty_refcat_count,
        "duplicate_updated_keys": duplicate_keys,
    }


def ask_yes_no(question: str) -> bool:
    while True:
        answer = input(f"{question} [s/N]: ").strip().lower()
        if answer in {"s", "si", "sí", "y", "yes"}:
            return True
        if answer in {"", "n", "no"}:
            return False
        print("Respuesta no valida. Escribe 's' para si o 'n' para no.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Genera una carpeta de salida con una copia del SHP actualizado y otra del "
            "SHP desactualizado depurado: elimina REFCAT sobrantes y actualiza "
            "datos/geometria por REFCAT."
        )
    )
    parser.add_argument(
        "tipo",
        choices=sorted(INPUT_DIRS),
        help="Tipo de capa a procesar: parcela o subparcela.",
    )
    parser.add_argument(
        "--municipio",
        default="argamasilla",
        help=(
            "Nombre usado para la carpeta intermedia de sincronizadas. "
            "No filtra los SHP actualizados ni localiza desactualizadas. "
            "Por defecto: argamasilla."
        ),
    )
    parser.add_argument(
        "--actualizado",
        type=Path,
        help=(
            "SHP o carpeta de SHP actualizados. Si no se indica, se leen recursivamente "
            "todos los .shp de input_<tipo>/actualizadas/."
        ),
    )
    parser.add_argument(
        "--desactualizado",
        type=Path,
        help="SHP desactualizado de origen. Si no se indica, se autodetecta en input_<tipo>/desactualizadas/.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Carpeta donde se generaran los SHP resultantes. Por defecto: output_parcelas u output_subparcelas.",
    )
    parser.add_argument(
        "--parcelas-sincronizadas",
        type=Path,
        help=(
            "Solo para subparcela: SHP o carpeta de parcelas ya sincronizadas que limita "
            "las subparcelas resultantes. Por defecto: output_parcelas/sincronizadas/<municipio>/."
        ),
    )
    parser.add_argument(
        "--si",
        action="store_true",
        help="Genera la salida sin pedir confirmacion.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    try:
        actualizados, actualizados_root, desactualizado, output_dir = resolve_paths(
            args.tipo,
            args.municipio,
            args.actualizado,
            args.desactualizado,
            args.output,
        )
    except (FileNotFoundError, ValueError) as exc:
        raise SystemExit(str(exc)) from exc
    output_actualizado_dir = output_dir / "actualizadas"
    output_sincronizado_dir = output_dir / "sincronizadas" / args.municipio
    output_sincronizado_shp = output_sincronizado_dir / desactualizado.with_suffix(".shp").name
    key_fields = KEY_FIELDS[args.tipo]
    parcelas_sincronizadas: Path | None = None
    allowed_refcats: set[str] | None = None

    if args.tipo == "subparcela":
        try:
            parcelas_sincronizadas = resolve_synced_parcels_shp(
                args.municipio,
                args.parcelas_sincronizadas,
            )
            allowed_refcats = read_refcats(parcelas_sincronizadas)
        except (FileNotFoundError, ValueError) as exc:
            raise SystemExit(str(exc)) from exc

    updated_by_key, _, duplicate_keys = read_updated_by_key(actualizados, key_fields)
    outdated_reader = shapefile.Reader(
        str(desactualizado),
        encoding=detect_encoding(desactualizado),
        encodingErrors="replace",
    )
    outdated_fields = [field[0].upper() for field in outdated_reader.fields[1:]]
    if REFCAT_FIELD not in outdated_fields:
        raise ValueError(f"El fichero desactualizado no tiene campo {REFCAT_FIELD}.")
    missing_key_fields = [field_name for field_name in key_fields if field_name not in outdated_fields]
    if missing_key_fields:
        raise ValueError(
            f"El fichero desactualizado no tiene campos clave {missing_key_fields}: {desactualizado}"
        )
    refcat_index = outdated_fields.index(REFCAT_FIELD)
    outdated_records = [dict(zip(outdated_fields, record)) for record in outdated_reader.iterRecords()]
    outdated_refcats = [clean_refcat(record.get(REFCAT_FIELD)) for record in outdated_records]
    outdated_keys = [record_key(record, key_fields) for record in outdated_records]
    outdated_reader.close()

    matching_count = sum(1 for key in outdated_keys if key is not None and key in updated_by_key)
    unmatched_count = sum(1 for key in outdated_keys if key is None or key not in updated_by_key)
    outside_allowed_count = (
        sum(1 for refcat in outdated_refcats if refcat not in allowed_refcats)
        if allowed_refcats is not None
        else 0
    )

    print("SHP actualizados usados:")
    for actualizado in actualizados:
        print(f"  - {actualizado}")
    print(f"SHP desactualizado de origen: {desactualizado}")
    print(f"Tipo: {args.tipo}")
    print(f"Objetivo desactualizado: {args.municipio}")
    print(f"Campos clave usados: {', '.join(key_fields)}")
    print(f"Carpeta de salida: {output_dir}")
    print(f"Copias actualizadas: {output_actualizado_dir}")
    print(f"Desactualizado depurado y sincronizado: {output_sincronizado_shp}")
    if parcelas_sincronizadas is not None:
        print(f"Parcelas sincronizadas usadas como filtro: {parcelas_sincronizadas}")
        print(f"REFCAT de parcelas sincronizadas permitidos: {len(allowed_refcats or set())}")
    print(f"Registros desactualizados con clave coincidente: {matching_count}")
    print(f"Registros desactualizados sin clave en actualizadas: {unmatched_count}")
    if allowed_refcats is not None:
        print(f"Registros desactualizados fuera de parcelas sincronizadas: {outside_allowed_count}")
    if duplicate_keys:
        print(
            "Aviso: el SHP actualizado contiene "
            f"{len(duplicate_keys)} claves duplicadas; se usara el primer registro encontrado."
        )
    if shapely_shape is None:
        print("Aviso: no esta instalado shapely; no se recalcularan Shape_Leng ni Shape_Area.")

    if matching_count == 0:
        print("No hay registros que sincronizar.")
        return

    if not args.si and not ask_yes_no(
        "Quieres generar los SHP resultantes en la carpeta de salida?"
    ):
        print("No se ha generado ningun fichero.")
        return

    source_paths = [*actualizados, desactualizado]
    if parcelas_sincronizadas is not None:
        source_paths.append(parcelas_sincronizadas)
    recreate_output_dir(output_dir, source_paths)
    output_actualizado_shps = copy_updated_shapefiles(
        actualizados,
        actualizados_root,
        output_actualizado_dir,
    )
    result = sync_outdated_with_updated(
        actualizados,
        desactualizado,
        output_sincronizado_shp,
        key_fields,
        allowed_refcats,
    )

    print(f"Registros leidos en desactualizado: {result['total']}")
    print(f"Registros actualizados por clave: {result['updated']}")
    print(f"Registros eliminados totales: {result['deleted']}")
    print(f"Registros eliminados sin coincidencia en actualizadas: {result['deleted_without_updated']}")
    if result["deleted_outside_allowed"]:
        print(
            "Registros eliminados por estar fuera de parcelas sincronizadas: "
            f"{result['deleted_outside_allowed']}"
        )
    if result["deleted_empty_refcat"]:
        print("Registros eliminados con REFCAT vacio: 1")
    print(f"SHP actualizados copiados: {len(output_actualizado_shps)}")
    print(f"SHP depurado y sincronizado generado: {output_sincronizado_shp}")


if __name__ == "__main__":
    main()
