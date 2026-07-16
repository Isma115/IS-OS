#!/usr/bin/env python3
"""Genera la carpeta final de parcelas/subparcelas definitivas."""

from __future__ import annotations

import argparse
import shutil
from pathlib import Path

import geopandas as gpd
import pandas as pd

from addons.global_python_scripts.shp_geometrias import crear_poligono_area_completa as balsas_builder
from addons.global_python_scripts.shp_geometrias import sincronizar_parcelas_desactualizadas as sync_builder

try:
    from shapely import make_valid
except ImportError:  # Shapely < 2
    make_valid = None


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
BALSAS_DEFAULT = SCRIPT_DIR / "balsas" / "balsas.SHP"
INPUT_ROOTS = {
    "parcela": SCRIPT_DIR / "input_parcelas" / "actualizadas",
    "subparcela": SCRIPT_DIR / "input_subparcelas" / "actualizadas",
}
OUTPUT_ROOTS = {
    "parcela": SCRIPT_DIR / "output_parcelas",
    "subparcela": SCRIPT_DIR / "output_subparcelas",
}
OUTPUT_DEFAULT = SCRIPT_DIR / "parcelas_actualizadas" / "parcelas_actualizadas.SHP"
SUBPARCELAS_OUTPUT_DEFAULT = (
    SCRIPT_DIR / "subparcelas_actualizadas" / "subparcelas_actualizadas.SHP"
)
OLD_OUTPUT_DIRS = (
    SCRIPT_DIR / "parcelas_definitivo",
    SCRIPT_DIR / "subparcelas_definitivo",
)
STALE_INDEX_SUFFIXES = {".sbn", ".sbx", ".qix", ".fbn", ".fbx", ".ain", ".aih"}


def fix_geometry(geometry):
    if geometry is None or geometry.is_empty:
        return geometry
    if geometry.is_valid:
        return geometry
    if make_valid is not None:
        return make_valid(geometry)
    return geometry.buffer(0)


def find_shapefiles(path: Path) -> list[Path]:
    if path.is_file():
        return [path]
    if not path.is_dir():
        raise FileNotFoundError(f"No existe la ruta de entrada: {path}")

    shp_files = sorted({*path.rglob("*.shp"), *path.rglob("*.SHP")})
    if not shp_files:
        raise FileNotFoundError(f"No se ha encontrado ningun SHP en: {path}")
    return shp_files


def read_layers(source: Path, target_crs) -> gpd.GeoDataFrame:
    frames: list[gpd.GeoDataFrame] = []
    for shp_path in find_shapefiles(source):
        gdf = gpd.read_file(shp_path)
        if gdf.crs != target_crs:
            gdf = gdf.to_crs(target_crs)
        frames.append(gdf)

    return gpd.GeoDataFrame(pd.concat(frames, ignore_index=True), crs=target_crs)


def remove_existing_shapefile(output_shp: Path) -> None:
    for path in output_shp.parent.glob(f"{output_shp.stem}.*"):
        if path.is_file():
            path.unlink()


def remove_stale_indexes(output_shp: Path) -> None:
    for path in output_shp.parent.glob(f"{output_shp.stem}.*"):
        if path.suffix.lower() in STALE_INDEX_SUFFIXES:
            path.unlink()


def enforce_requested_shp_name(output_shp: Path) -> None:
    for path in output_shp.parent.iterdir():
        if path.name.lower() == output_shp.name.lower() and path.name != output_shp.name:
            tmp_path = output_shp.with_name(f".{output_shp.stem}_casefix_tmp{path.suffix}")
            path.rename(tmp_path)
            tmp_path.rename(output_shp)
            return


def remove_generated_folder(path: Path) -> None:
    if path.exists():
        shutil.rmtree(path)


def remove_intermediate_outputs(*paths: Path) -> None:
    for path in paths:
        resolved = path.resolve()
        if resolved.name.startswith("output_") and resolved.exists():
            shutil.rmtree(resolved)


def filter_cultivo(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    if "TIPO" not in gdf.columns:
        raise ValueError("El SHP de entrada no tiene campo TIPO para filtrar cultivo.")
    return gdf[gdf["TIPO"].astype(str).str.strip().str.upper() == "R"].copy()


def prepare_dbf_fields(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    prepared = gdf.copy()
    for column in ("NINTERNO",):
        if column in prepared.columns:
            prepared[column] = prepared[column].apply(
                lambda value: "" if pd.isna(value) else str(int(value))
            )
    return prepared


def add_sector_column(
    gdf: gpd.GeoDataFrame,
    sector_shp: Path,
    sector_field: str = "Sector",
) -> gpd.GeoDataFrame:
    if not sector_shp.exists():
        raise FileNotFoundError(f"No existe el SHP sectorial sincronizado: {sector_shp}")

    sectors = gpd.read_file(sector_shp)
    if sector_field not in sectors.columns:
        raise ValueError(f"El SHP sectorial no tiene campo {sector_field}: {sector_shp}")
    if sectors.crs != gdf.crs:
        sectors = sectors.to_crs(gdf.crs)

    sectors = sectors[[sector_field, "geometry"]].copy()
    sectors = sectors[sectors.geometry.notna() & ~sectors.geometry.is_empty]
    sectors["geometry"] = sectors.geometry.apply(fix_geometry)
    sector_areas = sectors.dissolve(by=sector_field, as_index=False)

    sector_values = []
    sector_geometries = [
        (row[sector_field], row.geometry)
        for _, row in sector_areas.iterrows()
    ]

    for geometry in gdf.geometry:
        overlaps = [
            (sector_value, geometry.intersection(sector_geometry).area)
            for sector_value, sector_geometry in sector_geometries
            if geometry.intersects(sector_geometry)
        ]
        overlaps = [(sector_value, area) for sector_value, area in overlaps if area > 0]
        if overlaps:
            sector_values.append(max(overlaps, key=lambda item: item[1])[0])
            continue

        point = geometry.representative_point()
        containing = [
            sector_value
            for sector_value, sector_geometry in sector_geometries
            if point.within(sector_geometry)
        ]
        if containing:
            sector_values.append(containing[0])
            continue

        nearest_sector = min(
            sector_geometries,
            key=lambda item: geometry.distance(item[1]),
        )[0]
        sector_values.append(nearest_sector)

    result = gdf.copy()
    result[sector_field] = sector_values
    return result


def select_inside(gdf: gpd.GeoDataFrame, polygon, criterio: str) -> gpd.GeoDataFrame:
    candidate_indexes = gdf.sindex.query(polygon, predicate="intersects")
    candidates = gdf.iloc[candidate_indexes].copy()

    if criterio == "intersecta":
        mask = candidates.geometry.intersection(polygon).area > 0
    elif criterio == "dentro":
        mask = candidates.geometry.within(polygon)
    elif criterio == "centroide":
        mask = candidates.geometry.representative_point().within(polygon)
    else:
        raise ValueError(f"Criterio no soportado: {criterio}")

    selected = candidates[mask].copy()
    if selected.empty:
        raise ValueError("No se ha seleccionado ninguna entidad dentro de balsas.SHP.")
    return selected


def create_definitive_layer(
    tipo: str,
    balsas_shp: Path,
    source: Path,
    output_shp: Path,
    criterio: str,
    sector_shp: Path | None = None,
) -> int:
    if not balsas_shp.exists():
        raise FileNotFoundError(f"No existe balsas.SHP: {balsas_shp}")

    balsas = gpd.read_file(balsas_shp)
    if len(balsas) != 1:
        raise ValueError(f"balsas.SHP debe tener una entidad; tiene {len(balsas)}.")
    polygon = fix_geometry(balsas.geometry.iloc[0])

    gdf = read_layers(source, balsas.crs)
    gdf = gdf[gdf.geometry.notna() & ~gdf.geometry.is_empty].copy()
    gdf["geometry"] = gdf.geometry.apply(fix_geometry)
    selected = select_inside(gdf, polygon, criterio)
    selected = filter_cultivo(selected)

    if selected.empty:
        raise ValueError(
            "No queda ninguna entidad despues de filtrar cultivo con TIPO = R."
        )
    if tipo == "parcela" and sector_shp is not None:
        selected = add_sector_column(selected, sector_shp)

    output_shp.parent.mkdir(parents=True, exist_ok=True)
    remove_existing_shapefile(output_shp)
    selected = prepare_dbf_fields(selected)
    selected.to_file(output_shp, driver="ESRI Shapefile", encoding="UTF-8")
    enforce_requested_shp_name(output_shp)
    remove_stale_indexes(output_shp)
    return len(selected)


def sync_layer(
    tipo: str,
    municipio: str,
    actualizado: Path | None,
    desactualizado: Path | None,
    output_dir: Path,
    parcelas_sincronizadas: Path | None = None,
) -> dict[str, Path | int]:
    actualizados, actualizados_root, outdated_shp, resolved_output_dir = (
        sync_builder.resolve_paths(
            tipo,
            municipio,
            actualizado,
            desactualizado,
            output_dir,
        )
    )
    synced_dir = resolved_output_dir / "sincronizadas" / municipio
    synced_shp = synced_dir / outdated_shp.with_suffix(".shp").name
    copied_updated_dir = resolved_output_dir / "actualizadas"
    allowed_refcats = None
    source_paths = [*actualizados, outdated_shp]

    if tipo == "subparcela":
        if parcelas_sincronizadas is None:
            parcelas_sincronizadas = sync_builder.resolve_synced_parcels_shp(
                municipio,
                None,
            )
        allowed_refcats = sync_builder.read_refcats(parcelas_sincronizadas)
        source_paths.append(parcelas_sincronizadas)

    sync_builder.recreate_output_dir(resolved_output_dir, source_paths)
    copied_updated = sync_builder.copy_updated_shapefiles(
        actualizados,
        actualizados_root,
        copied_updated_dir,
    )
    result = sync_builder.sync_outdated_with_updated(
        actualizados,
        outdated_shp,
        synced_shp,
        sync_builder.KEY_FIELDS[tipo],
        allowed_refcats,
    )

    print(f"Sincronizado {tipo}: {synced_shp}")
    print(f"  Registros actualizados: {result['updated']}")
    print(f"  Registros eliminados: {result['deleted']}")
    print(f"  SHP actualizados copiados: {len(copied_updated)}")

    return {
        "actualizadas_dir": copied_updated_dir,
        "sincronizado_shp": synced_shp,
        "updated": result["updated"],
        "deleted": result["deleted"],
    }


def build_balsas_from_synced_sector(
    synced_parcels_shp: Path,
    balsas_shp: Path,
    concavity: float,
) -> None:
    balsas_builder.create_full_area_layer(
        synced_parcels_shp,
        balsas_shp,
        "forma-rellena",
        concavity,
    )
    print(f"Poligono balsas creado: {balsas_shp}")


def run_pipeline(
    tipo: str,
    municipio: str,
    entrada: Path | None,
    desactualizado: Path | None,
    parcelas_actualizadas: Path | None,
    parcelas_desactualizadas: Path | None,
    output_parcelas: Path,
    output_subparcelas: Path,
    balsas_shp: Path,
    salida: Path,
    criterio: str,
    concavity: float,
) -> int:
    parcel_sync = sync_layer(
        "parcela",
        municipio,
        entrada if tipo == "parcela" else parcelas_actualizadas,
        desactualizado if tipo == "parcela" else parcelas_desactualizadas,
        output_parcelas,
    )
    synced_parcels_shp = Path(parcel_sync["sincronizado_shp"])
    build_balsas_from_synced_sector(synced_parcels_shp, balsas_shp, concavity)

    if tipo == "subparcela":
        subparcel_sync = sync_layer(
            "subparcela",
            municipio,
            entrada,
            desactualizado,
            output_subparcelas,
            synced_parcels_shp,
        )
        definitive_source = Path(subparcel_sync["actualizadas_dir"])
    else:
        definitive_source = Path(parcel_sync["actualizadas_dir"])

    count = create_definitive_layer(
        tipo,
        balsas_shp,
        definitive_source,
        salida,
        criterio,
        synced_parcels_shp if tipo == "parcela" else None,
    )
    return count


def run_both_pipelines(
    municipio: str,
    parcelas_actualizadas: Path,
    parcelas_desactualizadas: Path | None,
    subparcelas_actualizadas: Path,
    subparcelas_desactualizadas: Path | None,
    output_parcelas: Path,
    output_subparcelas: Path,
    balsas_shp: Path,
    salida_parcelas: Path,
    salida_subparcelas: Path,
    criterio: str,
    concavity: float,
) -> dict[str, int]:
    parcel_sync = sync_layer(
        "parcela",
        municipio,
        parcelas_actualizadas,
        parcelas_desactualizadas,
        output_parcelas,
    )
    synced_parcels_shp = Path(parcel_sync["sincronizado_shp"])
    build_balsas_from_synced_sector(synced_parcels_shp, balsas_shp, concavity)

    parcelas_count = create_definitive_layer(
        "parcela",
        balsas_shp,
        Path(parcel_sync["actualizadas_dir"]),
        salida_parcelas,
        criterio,
        synced_parcels_shp,
    )

    subparcel_sync = sync_layer(
        "subparcela",
        municipio,
        subparcelas_actualizadas,
        subparcelas_desactualizadas,
        output_subparcelas,
        synced_parcels_shp,
    )
    subparcelas_count = create_definitive_layer(
        "subparcela",
        balsas_shp,
        Path(subparcel_sync["actualizadas_dir"]),
        salida_subparcelas,
        criterio,
    )

    return {
        "parcela": parcelas_count,
        "subparcela": subparcelas_count,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Ejecuta todo el flujo: sincroniza el SHP desactualizado con las capas "
            "actualizadas, genera balsas.SHP y crea los SHP finales actualizados con las "
            "parcelas/subparcelas de cultivo dentro de ese poligono."
        )
    )
    parser.add_argument(
        "--tipo",
        choices=("ambos", "parcela", "subparcela"),
        default="ambos",
        help="Capa a procesar. Por defecto: ambos.",
    )
    parser.add_argument(
        "--municipio",
        default="argamasilla",
        help="Nombre usado para la carpeta intermedia de sincronizadas. Por defecto: argamasilla.",
    )
    parser.add_argument(
        "--entrada",
        type=Path,
        help=(
            "SHP o carpeta de actualizadas para el tipo elegido. Si --tipo parcela, "
            "son parcelas; si --tipo subparcela, son subparcelas. Por defecto usa "
            "input_parcelas/actualizadas o input_subparcelas/actualizadas."
        ),
    )
    parser.add_argument(
        "--desactualizado",
        type=Path,
        help="SHP/carpeta desactualizada para el tipo elegido. Por defecto usa input_<tipo>/desactualizadas/.",
    )
    parser.add_argument(
        "--parcelas-actualizadas",
        type=Path,
        help=(
            "SHP/carpeta de parcelas actualizadas usado para generar primero "
            "balsas.SHP. Por defecto: input_parcelas/actualizadas."
        ),
    )
    parser.add_argument(
        "--parcelas-desactualizadas",
        type=Path,
        help=(
            "SHP/carpeta de parcelas desactualizadas "
            "sectoriales. Por defecto: input_parcelas/desactualizadas/."
        ),
    )
    parser.add_argument(
        "--subparcelas-actualizadas",
        type=Path,
        help=(
            "SHP/carpeta de subparcelas actualizadas para --tipo ambos. "
            "Por defecto: input_subparcelas/actualizadas."
        ),
    )
    parser.add_argument(
        "--subparcelas-desactualizadas",
        type=Path,
        help=(
            "SHP/carpeta de subparcelas desactualizadas para --tipo ambos. "
            "Por defecto: input_subparcelas/desactualizadas/."
        ),
    )
    parser.add_argument(
        "--output-parcelas",
        type=Path,
        default=OUTPUT_ROOTS["parcela"],
        help=f"Carpeta intermedia de parcelas sincronizadas. Por defecto: {OUTPUT_ROOTS['parcela']}",
    )
    parser.add_argument(
        "--output-subparcelas",
        type=Path,
        default=OUTPUT_ROOTS["subparcela"],
        help=f"Carpeta intermedia de subparcelas sincronizadas. Por defecto: {OUTPUT_ROOTS['subparcela']}",
    )
    parser.add_argument(
        "--balsas",
        type=Path,
        default=BALSAS_DEFAULT,
        help=f"Salida intermedia del poligono grande. Por defecto: {BALSAS_DEFAULT}",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        help=(
            "SHP de salida para parcelas, o para el tipo elegido si se ejecuta "
            f"solo uno. Por defecto: {OUTPUT_DEFAULT} para parcelas y "
            f"{SUBPARCELAS_OUTPUT_DEFAULT} para subparcelas."
        ),
    )
    parser.add_argument(
        "--salida-subparcelas",
        type=Path,
        default=SUBPARCELAS_OUTPUT_DEFAULT,
        help=f"SHP de salida de subparcelas cuando --tipo ambos. Por defecto: {SUBPARCELAS_OUTPUT_DEFAULT}",
    )
    parser.add_argument(
        "--criterio",
        choices=("centroide", "intersecta", "dentro"),
        default="centroide",
        help=(
            "Como decidir si una entidad esta dentro de balsas. 'centroide' usa un "
            "punto interior representativo; 'intersecta' acepta cualquier solape; "
            "'dentro' exige geometria completa dentro. Por defecto: centroide."
        ),
    )
    parser.add_argument(
        "--concavidad",
        type=float,
        default=balsas_builder.DEFAULT_CONCAVE_RATIO,
        help=(
            "Ratio para dibujar balsas.SHP como poligono relleno. "
            f"Por defecto: {balsas_builder.DEFAULT_CONCAVE_RATIO}."
        ),
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    intermediate_outputs = (
        args.output_parcelas.resolve(),
        args.output_subparcelas.resolve(),
    )

    try:
        if args.tipo == "ambos":
            parcelas_actualizadas = (
                args.parcelas_actualizadas or args.entrada or INPUT_ROOTS["parcela"]
            )
            subparcelas_actualizadas = (
                args.subparcelas_actualizadas or INPUT_ROOTS["subparcela"]
            )
            salida_parcelas = args.salida or OUTPUT_DEFAULT
            counts = run_both_pipelines(
                args.municipio,
                parcelas_actualizadas.resolve(),
                (
                    args.parcelas_desactualizadas.resolve()
                    if args.parcelas_desactualizadas
                    else args.desactualizado.resolve()
                    if args.desactualizado
                    else None
                ),
                subparcelas_actualizadas.resolve(),
                (
                    args.subparcelas_desactualizadas.resolve()
                    if args.subparcelas_desactualizadas
                    else None
                ),
                intermediate_outputs[0],
                intermediate_outputs[1],
                args.balsas.resolve(),
                salida_parcelas.resolve(),
                args.salida_subparcelas.resolve(),
                args.criterio,
                args.concavidad,
            )
            print(f"Capa de parcelas creada: {salida_parcelas.resolve()}")
            print(f"Entidades exportadas (parcela, TIPO = R): {counts['parcela']}")
            print(f"Capa de subparcelas creada: {args.salida_subparcelas.resolve()}")
            print(f"Entidades exportadas (subparcela, TIPO = R): {counts['subparcela']}")
        else:
            entrada = args.entrada or INPUT_ROOTS[args.tipo]
            parcelas_actualizadas = args.parcelas_actualizadas or INPUT_ROOTS["parcela"]
            salida = args.salida or (
                OUTPUT_DEFAULT if args.tipo == "parcela" else SUBPARCELAS_OUTPUT_DEFAULT
            )
            count = run_pipeline(
                args.tipo,
                args.municipio,
                entrada.resolve(),
                args.desactualizado.resolve() if args.desactualizado else None,
                parcelas_actualizadas.resolve(),
                args.parcelas_desactualizadas.resolve() if args.parcelas_desactualizadas else None,
                intermediate_outputs[0],
                intermediate_outputs[1],
                args.balsas.resolve(),
                salida.resolve(),
                args.criterio,
                args.concavidad,
            )
            print(f"Capa creada: {salida.resolve()}")
            print(f"Entidades exportadas ({args.tipo}, TIPO = R): {count}")

        for old_output_dir in OLD_OUTPUT_DIRS:
            remove_generated_folder(old_output_dir)
    finally:
        remove_intermediate_outputs(*intermediate_outputs)


if __name__ == "__main__":
    main()
